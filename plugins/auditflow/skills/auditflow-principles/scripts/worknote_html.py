"""작업노트 화면(아티팩트용 HTML)을 만들고, 화면에서 받은 리뷰를 worknote.json에 반영한다.

사용:
  python3 worknote_html.py build "<안건 폴더>" [--auditflow ...] [--general "<일반조서 폴더>"]
                                 [--workpapers "<조서 폴더>"] [--out "<출력 폴더>"]
  python3 worknote_html.py apply "<안건 폴더>" --state "<화면 기록 json>" [--auditflow ...]

build는 <출력 폴더>(기본 auditflow/worknote_html)에 index.html과 v/<서식>.json을 만든다.
  index.html은 Claude가 아티팩트로 올린다. 안건마다 아티팩트 하나를 두고 같은 아티팩트를 고친다.
  v/*.json은 --workpapers 폴더 조서를 읽기 전용 격자로 바꾼 것이다. 화면의 Ref를 누르면 그 셀이 열린다.
apply는 화면 데이터베이스(reviews, memos, rows, notes, meetings)를 내려받은 json을 worknote.json에 반영하고,
  조서에 옮길 것(확정한 판단, 받은 답변, 의견)을 출력한다.

화면 메뉴: 오늘(역할별 첫 화면) / 회사 이해 / 판단 사항(회계처리 검토·감사절차 결정) / 감사절차(일반조서·계정조서) /
자료 요청 / 회사 질의(경영진 면담 포함). 상태 단어와 용어는 references/worknote-terms.md.
원천:
  worknote.json  todo(판단 확인 → 판단 요청, 나머지 → 할 일), requests(자료 요청), queries(문의),
                 profile(회사 이해), meta(pm·period_end·framework), targets(인터뷰 대상자)
  engagement.json  계정조서 절차 진행(threads.items)
  general_forms.json  일반조서 서식 판정(general_checklist.py와 같은 판정). 범위 요소의 포함 여부는 감사절차 결정 카드로 만든다

판단 확인 줄에 더 적을 수 있는 칸: id, judge_kind(회계 판단 → 회계처리 검토, 절차 범위·계획·범위 결정 → 감사절차 결정),
  options[], temp(잠정 적용안), basis, impact, impact_m(백만원), redo, refs[R·Q 번호], conflict(잠정안이 근거와
  어긋나는 이유), group(같은 거래 묶음 이름), memo[쟁점, 기준서 문단, 회사의 회계처리와 확인된 사실, 검토 결론과
  근거, 재무제표 영향과 수정 여부]. 할 일 줄: role(업무수행이사·인차지·참여자 등), imp, imp_why(우선순위 사유).
질의 줄의 target(대표이사 등)이 있으면 경영진 인터뷰 메모로 간다.
profile 형식은 수행원칙 references/company-profile.md를 따른다.
"""

import argparse
import datetime as dt
import json
import os
import re
import sys
import unicodedata
import warnings

for _s in (sys.stdout, sys.stderr):  # Windows 콘솔에서 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import general_checklist as gc  # noqa: E402
import worknote as wnm  # noqa: E402

TEMPLATE = os.path.join(HERE, "worknote_template.html")
REQ_TO_VIEW = {"Open": "수령 대기", "수령": "수령 완료", "종결": "요청 취소"}
Q_OLD = {"문의 전": "질의 전", "문의함": "회신 대기", "답변 받음": "회신 수령", "불필요": "종결"}
REQ_FROM_VIEW = {"요청 전": "Open", "수령 대기": "Open", "일부 수령": "Open", "수령 완료": "수령", "검토 완료": "수령", "요청 취소": "종결",
                 "요청함": "Open", "수령": "수령", "불필요": "종결"}
STATE_VIEW = {"진행중": "일부"}
PLAN = re.compile(r"^(1100|1101|1200|13|2100|2110|2120|23|25|27|3600$|7200)")


def nfc(s):
    return unicodedata.normalize("NFC", str(s or ""))


def wp_of(v):
    return nfc(v).split(" ")[0] if v else ""


def file_key(name):
    b = nfc(os.path.basename(name))
    if b.startswith("정산표"):
        return "jsp"
    return re.split(r"[_ ]", b, 1)[0]


def parse_loc(loc, file=""):
    """'시트'!E40 → (시트, E40)."""
    m = re.match(r"^'?(.+?)'?!\$?([A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$", nfc(loc).strip())
    return (m.group(1), m.group(2).replace("$", "")) if m else (None, None)


def fmt(v, nf):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)):
        if nf and "%" in nf:
            return f"{v * 100:.1f}%"
        if isinstance(v, float) and abs(v) < 1000 and v != int(v):
            return f"{v:,.4f}".rstrip("0").rstrip(".")
        return f"{v:,.0f}"
    return str(v)


def viewer(folder, out):
    """조서 폴더의 xlsx를 화면용 읽기 전용 격자로 바꾼다."""
    index = {}
    if not folder or not os.path.isdir(folder):
        return index
    os.makedirs(os.path.join(out, "v"), exist_ok=True)
    warnings.filterwarnings("ignore")
    for root, _, files in os.walk(folder):
        for f in sorted(files):
            if not f.lower().endswith((".xlsx", ".xlsm")) or f.startswith("~$") or "체크리스트" in nfc(f):
                continue
            k = file_key(f)
            if not re.match(r"^[0-9A-Za-z][0-9A-Za-z.\-]*$", k) or k in index:
                continue
            try:
                wb = load_workbook(os.path.join(root, f), data_only=True, read_only=False)
            except Exception:
                continue
            doc = {"file": nfc(f), "sheets": []}
            for ws in wb.worksheets:
                mr, mc = min(ws.max_row or 0, 400), min(ws.max_column or 0, 30)
                rows = [[fmt(c.value, c.number_format) for c in r] for r in ws.iter_rows(min_row=1, max_row=mr, max_col=mc)]
                while rows and not any(rows[-1]):
                    rows.pop()
                w = max([max([i + 1 for i, x in enumerate(r) if x] or [0]) for r in rows] or [0])
                doc["sheets"].append({"name": ws.title, "rows": [r[:w] for r in rows], "trunc": (ws.max_row or 0) > 400})
            with open(os.path.join(out, "v", k + ".json"), "w", encoding="utf-8") as fh:
                json.dump(doc, fh, ensure_ascii=False, separators=(",", ":"))
            index[k] = {"file": doc["file"], "sheets": [s["name"] for s in doc["sheets"]]}
    return index


def imp_of(x, cat, pm_m):
    if x.get("imp") in (1, 2, 3):
        return x["imp"], x.get("imp_why", "")
    wp = wp_of(x.get("wp") or (x.get("wps") or [""])[0])
    if wp.startswith("8"):
        return 3, "종결 단계에서 처리"
    if cat == "판단":
        k = x.get("judge_kind") or ""
        if k in ("계획·범위 결정", "절차 범위"):
            return 1, "후속 절차의 범위가 바뀜"
        m = x.get("impact_m") or 0
        if pm_m and m >= pm_m:
            return 1, "수행중요성 초과"
        if pm_m and m >= pm_m * 0.1:
            return 1, "보고기준 이상"
        return 2, ""
    if cat == "자료" and PLAN.match(wp):
        return 1, "계획 단계 자료"
    if cat == "할일" and re.search(r"조회서|입회", x.get("text", "")):
        return 1, "결론의 전제가 되는 외부 증거"
    return 2, ""


def ensure_ids(wn):
    n = 0
    for t in wn["todo"]:
        if not t.get("id"):
            n += 1
            pre = "J" if t.get("kind") == "판단 확인" else "T"
            used = {x.get("id") for x in wn["todo"]}
            i = 1
            while f"{pre}-{i:03d}" in used:
                i += 1
            t["id"] = f"{pre}-{i:03d}"
    return n


def items(wn, pm_m, case):
    out = []
    for t in wn["todo"]:
        sh, c = parse_loc(t.get("loc", ""))
        loc = {"f": file_key(t["file"]) if t.get("file") else wp_of(t.get("wp")), "s": sh, "c": c} if sh else None
        base = {"id": t["id"], "wp": t.get("wp") or "공통", "cell": t.get("loc", ""), "title": t.get("text", ""),
                "loc": loc, "refs": t.get("refs", [])}
        for k in ("conflict", "role", "group"):
            if t.get(k):
                base[k] = t[k]
        if t.get("kind") == "판단 확인":
            kind = t.get("judge_kind") or ("계획·범위 결정" if t.get("auto") == "checklist" else "회계 판단")
            it = {**base, "cat": "판단", "kind": kind, "options": t.get("options", []), "temp": t.get("temp", ""),
                  "basis": t.get("basis", ""), "impact": t.get("impact", ""), "impact_m": t.get("impact_m"),
                  "redo": t.get("redo", ""), "judge_kind": kind}
        else:
            it = {**base, "cat": "할일", "who": "사람" if t.get("kind") == "행동" else "Claude",
                  "hold": t.get("kind") == "회신 후", "text": t.get("text", "")}
        it["imp"], it["impWhy"] = imp_of({**t, **it}, it["cat"], pm_m)
        out.append(it)
    for r in wn["requests"]:
        it = {"id": r["no"], "cat": "자료", "title": r.get("text", ""), "wp": ", ".join(r.get("wps", [])),
              "requested": r.get("requested") or wn.get("requested_on", ""), "memo": r.get("reply", ""),
              "status": (r.get("view_status") or REQ_TO_VIEW.get(r.get("status"), "요청 전")) if r.get("status") != "Open" or wn.get("requested_on") or r.get("requested") else "요청 전",
              "loc": None}
        it["imp"], it["impWhy"] = imp_of({**r, "wp": it["wp"]}, "자료", pm_m)
        out.append(it)
    for q in wn["queries"]:
        st = q.get("status") or ("회신 수령" if wnm.s(q.get("answer")) else "질의 전")
        it = {"id": q["no"], "cat": "문의", "title": q.get("text", ""), "wp": ", ".join(q.get("wps", [])),
              "answer": q.get("answer", ""), "status": st, "loc": None}
        if q.get("target"):
            it["target"] = q["target"]
        it["imp"], it["impWhy"] = imp_of({**q, "wp": it["wp"]}, "문의", pm_m)
        out.append(it)
    return out


def scope_checks(general, af):
    """범위 요소 중 포함 여부를 사람이 정할 것. 엑셀 시트는 만들지 않는다."""
    try:
        from openpyxl import Workbook
        ref, data, rows = gc.rows_of(general, af)
        return gc.fill_sheet(Workbook().active, ref, data, rows, checks_to_todo=True) or []
    except Exception:
        return []


def checklist(general, af):
    try:
        _, _, rows = gc.rows_of(general, af)
    except Exception:
        return []
    st = {"작성": "작성", "검토완료": "검토완료", "시스템대체": "시스템대체", "작성전": "작성전", "해당없음": "해당없음"}
    out = []
    for x in rows:
        no = x["code"]
        out.append({"sec": f"{no[0]}000 {x.get('section', '')}".strip(), "no": no, "name": x.get("name", ""),
                    "kind": x.get("class", ""), "st": st.get(x["status"], "작성전"), "note": " ".join(x.get("notes", [])),
                    "base_imp": [1, "후속 절차의 전제"] if PLAN.match(no) else [3, "종결 단계"] if no.startswith("8") else [2, ""]})
    return out


def progress(eng):
    out, accts = [], []
    for t in eng.get("threads", []):
        for i in t.get("items", []):
            wp = wp_of(i.get("wp") or t.get("wp"))
            st = i.get("status", "")
            out.append({"wp": wp, "code": i.get("item_code", ""), "name": i.get("title") or i.get("item_code", ""),
                        "state": STATE_VIEW.get(st, st), "detail": i.get("reason", "")})
            if wp[:1] in "456" and wp and (wp, t.get("account", "")) not in accts and t.get("account"):
                if wp not in [a[0] for a in accts]:
                    accts.append((wp, t.get("account", "")))
    return out, [list(a) for a in sorted(accts)]


def fact(x):
    if isinstance(x, str):
        return x
    r = x.get("ref") or {}
    return [x.get("text", ""), r.get("wp", ""), r.get("sheet") or r.get("wp", ""), r.get("cell", "")]


def profile_view(p):
    """worknote.json profile → 화면 데이터. 형식은 references/company-profile.md."""
    if not p:
        return None
    own, flow, ext, perf = p.get("ownership", {}), p.get("flow", {}), p.get("external", {}), p.get("performance", {})
    acc_names = ext.get("accounts", [])
    return {
        "ov": [[k, v, not v] for k, v in p.get("overview", [])],
        "ovSrc": [fact(x) for x in p.get("overview_refs", [])],
        "own": {"name": own.get("name", ""), "nameSub": own.get("note", "지배기업"),
                "holders": [[h.get("name", ""), h.get("pct", ""), h.get("note", "")] for h in own.get("holders", [])],
                "subs": [[s.get("name", ""), s.get("pct", ""), s.get("note", ""), 1 if s.get("flag") else 0]
                         for s in own.get("subs", [])]},
        "govFacts": [fact(x) for x in p.get("governance", [])],
        "rp": p.get("related_parties", []),
        "flow": {"sup": [[x.get("name", ""), x.get("note", "")] for x in flow.get("suppliers", [])],
                 "me": [own.get("name", ""), flow.get("note", "")],
                 "cus": [[x.get("name", ""), x.get("note", "")] for x in flow.get("customers", [])]},
        "bizFacts": [fact(x) for x in p.get("business", [])],
        "mix": [[x.get("name", ""), x.get("amount_m", 0)] for x in p.get("revenue_mix", [])],
        "link": {"f": [[x.get("name", ""), x.get("note", "")] for x in ext.get("factors", [])], "a": acc_names,
                 "e": [[a, b] for a, b in ext.get("links", [])]},
        "extFacts": [fact(x) for x in ext.get("facts", [])],
        "pl": [[x.get("name", ""), x.get("prev", 0), x.get("cur", 0)] for x in perf.get("pl", [])],
        "big": [[x.get("name", ""), x.get("change", ""), x.get("note", "")] for x in perf.get("big", [])],
        "ratios": [[x.get("name", ""), x.get("prev", ""), x.get("cur", ""), x.get("change", "")] for x in perf.get("ratios", [])],
        "perfSrc": [fact(x) for x in perf.get("refs", [])],
        "perfNote": perf.get("note", ""),
        "tl": [[x.get("date", ""), x.get("label", ""), x.get("note", ""), 1 if x.get("major") else 0]
               for x in p.get("timeline", [])],
        "evFacts": [fact(x) for x in p.get("events", [])],
        "open": [[o.get("type", "확인"), o.get("text", "")] + (fact({"ref": o.get("ref", {})})[1:] if o.get("ref") else [])
                 for o in p.get("open", [])],
        "go": p.get("go", {}),
    }


def build(a):
    af = a.auditflow
    wn = wnm.load_json(os.path.join(af, "worknote.json"), None)
    if wn is None:
        sys.exit("auditflow/worknote.json이 없다")
    for k in ("todo", "requests", "queries"):
        wn.setdefault(k, [])
    reviews = wnm.scan_reviews(a.workpapers, a.case, wn) if a.workpapers else 0
    general = a.general or os.path.join(a.case, "일반조서")
    before = len(wn["todo"])
    wn["todo"] = [x for x in wn["todo"] if x.get("auto") != "checklist" or x.get("decision")]
    kept = {x.get("text") for x in wn["todo"]}
    for c in scope_checks(general, af):
        txt = f"감사 범위: {c}"
        if txt not in kept:
            wn["todo"].append({"who": wn.get("writer") or "", "wp": "공통", "kind": "판단 확인", "auto": "checklist",
                               "judge_kind": "계획·범위 결정", "text": txt, "loc": "", "options": ["포함", "포함 안 함"],
                               "imp": 1, "imp_why": "후속 절차의 범위가 바뀜"})
    added = ensure_ids(wn) + reviews + (len(wn["todo"]) != before)
    eng = wnm.load_json(os.path.join(af, "engagement.json"), {"threads": []})
    g = wnm.load_json(os.path.join(af, "general_forms.json"), {})
    meta = {"company": wn.get("company") or g.get("company", ""), "year": wn.get("year") or g.get("year", ""),
            "synced": wn.get("synced", ""),
            "period_end": wn.get("period_end", ""), "writer": wn.get("writer", ""),
            "framework": wn.get("framework") or {"KGAAP": "일반기업회계기준"}.get((g.get("standard") or "").upper(), "K-IFRS"),
            "pm": wn.get("pm") or 0, "built": dt.date.today().isoformat()}
    out = a.out or os.path.join(af, "worknote_html")
    os.makedirs(out, exist_ok=True)
    prog, accts = progress(eng)
    data = {"meta": meta, "items": items(wn, (meta["pm"] or 0) / 1e6, a.case), "progress": prog, "accounts": accts,
            "reflected": wn.get("reflected", [])[-30:],
            "checklist": checklist(general, af),
            "memos": {t["id"]: t["memo"] for t in wn["todo"] if t.get("memo")},
            "targets": wn.get("targets", []), "co": profile_view(wn.get("profile")),
            "viewer": viewer(a.workpapers, out)}
    with open(TEMPLATE, encoding="utf-8") as f:
        html = f.read()
    title = f"작업노트 — {meta['company']} {meta['year']}".strip(" —")
    html = html.replace("__TITLE__", title).replace("__DATA__", json.dumps(data, ensure_ascii=False).replace("</", "<\\/"))
    with open(os.path.join(out, "index.html"), "w", encoding="utf-8") as f:
        f.write(html)
    if added:
        wnm.save_json(os.path.join(af, "worknote.json"), wn)
    print(json.dumps({"folder": out, "title": title, "artifact": wn.get("artifact", ""),
                      "판단": sum(i["cat"] == "판단" for i in data["items"]),
                      "할 일": sum(i["cat"] == "할일" for i in data["items"]),
                      "자료": len(wn["requests"]), "문의": len(wn["queries"]), "조서 보기": len(data["viewer"]),
                      "회사 이해": bool(data["co"]), "조서 리뷰 메모": reviews, "확인": wnm.dup_warnings(wn)}, ensure_ascii=False))


def next_no(rows, pre):
    nums = [int(m.group(1)) for r in rows if (m := re.match(rf"^{pre}-(\d+)$", r.get("no", "")))]
    return f"{pre}-{(max(nums) if nums else 0) + 1:03d}"


def apply(a):
    af = a.auditflow
    p = os.path.join(af, "worknote.json")
    wn = wnm.load_json(p, None)
    if wn is None:
        sys.exit("auditflow/worknote.json이 없다")
    st = wnm.load_json(a.state, None)
    if st is None:
        sys.exit(f"화면 기록 파일이 없다: {a.state}")
    by_req = {r["no"]: r for r in wn.get("requests", [])}
    by_q = {q["no"]: q for q in wn.get("queries", [])}
    by_t = {t.get("id"): t for t in wn.get("todo", [])}
    out = {"판단 확정": [], "판단 보류": [], "Audit memo": [], "회신": [], "자료 상태": [], "새 요청": [], "새 질의": [],
           "삭제": [], "의견": [], "면담 기록": []}
    for rid, r in (st.get("rows") or {}).items():
        if rid in by_req:
            x = by_req[rid]
            if r.get("deleted"):
                x["status"] = "종결"
                x["reply"] = (x.get("reply", "") + " 화면에서 삭제").strip()
                out["삭제"].append(rid)
                continue
            new = REQ_FROM_VIEW.get(r.get("status"), x.get("status"))
            if r.get("status") in ("일부 수령", "검토 완료"):
                x["view_status"] = r["status"]
            else:
                x.pop("view_status", None)
            if new != x.get("status"):
                out["자료 상태"].append(f"{rid}: {x.get('status')} → {new}")
                x["status"] = new
            for k_view, k_wn in (("title", "text"), ("memo", "reply"), ("requested", "requested")):
                if r.get(k_view) is not None and r.get(k_view) != x.get(k_wn, ""):
                    x[k_wn] = r[k_view]
        elif rid in by_q:
            x = by_q[rid]
            if r.get("deleted"):
                x["status"] = "종결"
                out["삭제"].append(rid)
                continue
            if wnm.s(r.get("answer")) and r.get("answer") != x.get("answer"):
                if x.get("status") in (None, "", "질의 전", "회신 대기", "문의 전", "문의함"):
                    x["status"] = "회신 수령"
                x["answer"] = r["answer"]
                out["회신"].append({"no": rid, "질의": x.get("text", ""), "회신": r["answer"], "조서": x.get("wps", [])})
            if r.get("status"):
                x["status"] = Q_OLD.get(r["status"], r["status"])
            if r.get("title") and r["title"] != x.get("text"):
                x["text"] = r["title"]
        elif not r.get("deleted") and wnm.s(r.get("title")):
            if r.get("cat") == "자료":
                no = next_no(wn["requests"], "R")
                wn["requests"].append({"no": no, "to": "", "text": r["title"], "due": "", "status": "Open",
                                       "reply": r.get("memo", ""), "wps": [w for w in [r.get("wp")] if w]})
                out["새 요청"].append(no)
            elif r.get("cat") == "문의":
                no = next_no(wn["queries"], "Q")
                q = {"no": no, "to": r.get("target", ""), "text": r["title"], "answer": r.get("answer", ""),
                     "note": "", "wps": [w for w in [r.get("wp")] if w]}
                if r.get("target"):
                    q["target"] = r["target"]
                wn["queries"].append(q)
                out["새 질의"].append(no)
    gp = os.path.join(af, "general_forms.json")
    gdata = wnm.load_json(gp, None)
    for jid, r in (st.get("reviews") or {}).items():
        if jid.startswith("wp-") and gdata is not None:
            form = gdata.setdefault("forms", {}).setdefault(jid[3:], {})
            if r.get("action") == "검토 완료":
                form["reviewed"] = (r.get("at") or dt.date.today().isoformat())[:10]
                out.setdefault("서식 검토 완료", []).append(jid[3:])
            else:
                form.pop("reviewed", None)
            continue
        t = by_t.get(jid)
        if not t:
            continue
        if not r.get("action"):
            t.pop("decision", None)
            out.setdefault("판단 되돌림", []).append(jid)
            continue
        ch = r.get("choice")
        opt = t.get("options", [])[ch] if isinstance(ch, int) and ch < len(t.get("options", [])) else ""
        t["decision"] = {"action": r.get("action"), "choice": opt, "comment": r.get("comment", ""),
                         "by": r.get("by", ""), "at": r.get("at", "")}
        key = "판단 확정" if r.get("action") == "확정" else "판단 보류"
        out[key].append({"id": jid, "판단": t.get("text", ""), "선택": opt, "의견": r.get("comment", ""),
                         "위치": t.get("loc", ""), "결정자": r.get("by", "")})
    for jid, m in (st.get("memos") or {}).items():
        t = by_t.get(jid)
        if t and m.get("f"):
            t["memo"] = m["f"]
            t["memo_status"] = m.get("status", "")
            out["Audit memo"].append({"id": jid, "상태": m.get("status", ""), "위치": t.get("loc", "")})
    for nid, n in (st.get("notes") or {}).items():
        if not wnm.s(n.get("text")):
            continue
        wn.setdefault("notes", {})[nid] = {"text": n["text"], "by": n.get("by", ""), "at": n.get("at", "")}
        tgt = ("서식 " + nid[3:]) if nid.startswith("wp-") else ("계정 " + nid[4:]) if nid.startswith("acc-") else ("회사 이해 " + nid[3:]) if nid.startswith("co-") else nid
        out["의견"].append({"대상": tgt, "의견": n["text"], "작성": n.get("by", "")})
    for tg, m in (st.get("meetings") or {}).items():
        wn.setdefault("interviews", {})[tg] = m
        out["면담 기록"].append(tg)
    if gdata is not None:
        wnm.save_json(gp, gdata)
    ats = [x.get("at", "") for col in st.values() if isinstance(col, dict) for x in col.values() if isinstance(x, dict)]
    if ats:
        wn["synced"] = max(ats)
        done = [f"{k} {len(v)}건" for k, v in out.items() if v]
        if done:
            wn.setdefault("reflected", []).append({"what": ", ".join(done), "at": wn["synced"]})
            wn["reflected"] = wn["reflected"][-30:]
    wnm.save_json(p, wn)
    print(json.dumps({k: v for k, v in out.items() if v}, ensure_ascii=False, indent=1))


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("cmd", choices=["build", "apply"])
    ap.add_argument("case", nargs="?", default=".")
    ap.add_argument("--auditflow")
    ap.add_argument("--general")
    ap.add_argument("--workpapers")
    ap.add_argument("--out")
    ap.add_argument("--state")
    a = ap.parse_args()
    if not os.path.isdir(a.case):
        sys.exit(f"안건 폴더가 없다: {a.case}")
    a.auditflow = a.auditflow or os.path.join(a.case, "auditflow")
    if a.cmd == "build":
        build(a)
    else:
        if not a.state:
            sys.exit("apply는 --state <화면 기록 json>이 필요하다")
        apply(a)


if __name__ == "__main__":
    main()
