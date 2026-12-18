"""작업노트(안건당 한 파일)와 수행기록 보기를 만든다.

작업노트의 기본 화면은 worknote_html.py가 만드는 아티팩트다(결정 267). 이 스크립트의 엑셀 작업노트는
아티팩트 도구가 없는 환경에서만 쓴다. export(회사 발송본)와 trail(수행기록 보기)은 그대로 쓴다.

사용:
  python3 worknote.py build  "<안건 폴더>" [--auditflow "<auditflow 폴더>"] [--general "<일반조서 폴더>"]
                             [--workpapers "<조서 폴더>"]
  python3 worknote.py export "<안건 폴더>" --to <받는 사람> [--auditflow ...]
  python3 worknote.py trail  [--auditflow "<auditflow 폴더>"]

원천은 auditflow/worknote.json이다. 엑셀은 이 기록을 보여 주는 화면이라 매번 다시 만든다.
build는 다시 만들기 전에 기존 작업노트에서 사람이 고친 칸을 먼저 읽어 들인다.
  자료 요청: 상태·회신(No.로 맞춤). 사람이 더한 줄은 새 요청으로 받는다.
  질의: 답변·비고(No.로 맞춤). 사람이 더한 줄은 새 질의로 받는다.
  할 일: 리뷰 줄은 시트가 원천이다. 리뷰어가 더한 줄은 받고, 지운 줄은 닫힌 것으로 본다.
  일반조서 체크리스트: 상태 "검토완료"를 general_forms.json에 남긴다.
--workpapers를 주면 그 폴더 조서의 "리뷰:" 셀 메모(아직 "조치:"가 없는 것)를 할 일 리뷰 줄로 올린다.

auditflow/worknote.json:
  {"company": "", "year": "", "writer": "작성자", "reviewer": "검토자", "requested_on": "YYYY-MM-DD",
   "todo": [{"who": "담당자", "wp": "4100 | 공통", "wp_name": "현금및금융상품",
             "kind": "판단 확인 | 리뷰 | 회신 후 | 행동", "text": "할 일 한 줄",
             "loc": "시트!셀(범위 가능)", "file": "조서 파일(안건 폴더 기준 상대 경로)"}],
   "requests": [{"no": "R-001", "to": "받는 사람", "text": "요청 자료(기간·형식)", "due": "YYYY-MM-DD",
                 "status": "Open | 수령 | 종결", "reply": "", "wps": ["4100"]}],
   "queries": [{"no": "Q-001", "to": "받는 사람", "text": "질의 한 사항", "answer": "", "note": "R-번호",
                "wps": ["6300"]}]}
끝난 할 일은 json에서 지운다(상태 열이 없다). 요청·질의는 종결로 두고 지우지 않는다.
범위 요소의 포함 여부(general_checklist ask)는 build가 할 일 '공통' 판단 확인으로 만든다(auto: checklist).
답을 general_checklist.py confirm으로 남기면 다음 build에서 빠진다.

시트: 요약 / 할 일(담당자 → 조서 묶음, 구분·할 일·위치) / 자료 요청 / 질의 / 일반조서 체크리스트.
  할 일의 숨긴 D·E 열(담당자·조서)은 다시 읽을 때 쓴다. 지우지 않는다.
  자료 요청·질의의 마지막 열 "관련 조서(내부)"는 회사 발송본(export)에서 빠진다.
trail은 engagement.json과 decisions.jsonl로 auditflow/수행기록.xlsx(읽기 전용 보기)를 만든다.
"""

import argparse
import collections
import datetime as dt
import json
import os
import re
import sys

for _s in (sys.stdout, sys.stderr):  # Windows 콘솔에서 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import general_checklist as gc  # noqa: E402

KINDS = ("판단 확인", "리뷰", "회신 후", "행동")
REQ_STATUS = ("Open", "수령", "종결")
FONT = "맑은 고딕"
SIDE = Side(style="thin", color="BFBFBF")
BOX = Border(left=SIDE, right=SIDE, top=SIDE, bottom=SIDE)
FILL = {k: PatternFill("solid", fgColor=v) for k, v in {
    "head": "D9E1F2", "who": "BDD7EE", "wp": "F2F2F2", "int": "FFF2CC", "int_head": "FFE699",
    "진행중": "FFF2CC", "해당없음": "EDEDED", "범위 제외": "EDEDED"}.items()}
WRAP = Alignment(wrap_text=True, vertical="top")
REVIEW = re.compile(r"^\s*리뷰\s*:")


def load_json(path, default):
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return default


def save_json(path, data):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)


def note_path(case_dir, wn):
    return os.path.join(case_dir, f"작업노트_{wn.get('company') or '회사'}_{wn.get('year') or '연도'}.xlsx")


def cell(ws, r, c, v, bold=False, fill=None, color=None, size=10, wrap=True):
    x = ws.cell(r, c, v)
    x.font = Font(name=FONT, size=size, bold=bold, color=color)
    x.border = BOX
    x.alignment = WRAP if wrap else Alignment(vertical="top")
    if fill:
        x.fill = fill
    return x


def head(ws, title, sub, cols, widths, row=4):
    ws["A1"] = title
    ws["A1"].font = Font(name=FONT, size=12, bold=True)
    ws["A2"] = sub
    ws["A2"].font = Font(name=FONT, size=9, color="7F7F7F")
    for i, (c, w) in enumerate(zip(cols, widths), 1):
        cell(ws, row, i, c, bold=True, fill=FILL["head"])
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(row + 1, 1)
    ws.sheet_view.showGridLines = False


def page(ws):
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def table_rows(ws, key_head):
    """머리글에 key_head가 있는 줄 아래를 dict 목록으로 읽는다."""
    hdr, out = None, []
    for row in ws.iter_rows(values_only=True):
        if hdr is None:
            if key_head in [str(v).strip() if v is not None else "" for v in row]:
                hdr = [str(v).strip() if v is not None else "" for v in row]
            continue
        if any(v not in (None, "") for v in row):
            out.append(dict(zip(hdr, row)))
    return out


def s(v):
    return "" if v is None else str(v).strip()


def pull(path, wn, af_dir):
    """기존 작업노트에서 사람이 고친 칸을 읽어 들인다."""
    if not os.path.exists(path):
        return []
    wb = load_workbook(path)
    log = []
    if "자료 요청" in wb.sheetnames:
        reqs = {r["no"]: r for r in wn["requests"]}
        for row in table_rows(wb["자료 요청"], "No."):
            no = s(row.get("No."))
            if not no:
                continue
            if no in reqs:
                r = reqs[no]
                st, rep = s(row.get("상태")), s(row.get("회신"))
                if st in REQ_STATUS and st != r.get("status"):
                    log.append(f"{no} 상태 {r.get('status')} → {st}")
                    r["status"] = st
                if rep != s(r.get("reply")):
                    r["reply"] = rep
            else:
                wn["requests"].append({"no": no, "to": s(row.get("받는 사람")), "text": s(row.get("요청 자료")),
                                       "due": s(row.get("기한")), "status": s(row.get("상태")) or "Open",
                                       "reply": s(row.get("회신")), "wps": split_wps(row.get("관련 조서(내부)"))})
                log.append(f"{no} 사람이 더한 요청")
    if "질의" in wb.sheetnames:
        qs = {q["no"]: q for q in wn["queries"]}
        for row in table_rows(wb["질의"], "No."):
            no = s(row.get("No."))
            if not no:
                continue
            if no in qs:
                q = qs[no]
                ans = s(row.get("답변"))
                if ans and not s(q.get("answer")):
                    log.append(f"{no} 답변 받음")
                q["answer"], q["note"] = ans, s(row.get("비고"))
            else:
                wn["queries"].append({"no": no, "to": s(row.get("받는 사람")), "text": s(row.get("질의")),
                                      "answer": s(row.get("답변")), "note": s(row.get("비고")),
                                      "wps": split_wps(row.get("관련 조서(내부)"))})
                log.append(f"{no} 사람이 더한 질의")
    if "할 일" in wb.sheetnames:
        reviews, who, wp = [], wn.get("writer") or "", "공통"
        for row in wb["할 일"].iter_rows(min_row=5, values_only=True):
            row = list(row) + [None] * 5
            kind, text, loc, h_who, h_wp = (s(x) for x in row[:5])
            if h_who:
                who = h_who
            if h_wp:
                wp = h_wp
            if kind == "리뷰" and text:
                reviews.append({"who": who, "wp": wp, "kind": "리뷰", "text": text, "loc": loc})
        old = [t for t in wn["todo"] if t.get("kind") == "리뷰"]
        keep = {(t["wp"], t["text"]) for t in reviews}
        closed = [t for t in old if (t.get("wp"), t.get("text")) not in keep]
        if closed:
            log.append(f"리뷰 {len(closed)}줄 닫힘(리뷰어가 지움)")
        files = {(t.get("wp"), t.get("text")): t for t in old}
        for t in reviews:
            t.update({k: v for k, v in files.get((t["wp"], t["text"]), {}).items() if k in ("file", "wp_name")})
        added = len([t for t in reviews if (t["wp"], t["text"]) not in files])
        if added:
            log.append(f"리뷰 {added}줄 더해짐(리뷰어)")
        wn["todo"] = [t for t in wn["todo"] if t.get("kind") != "리뷰"] + reviews
    if "일반조서 체크리스트" in wb.sheetnames:
        gp = os.path.join(af_dir, "general_forms.json")
        gdata = load_json(gp, None)
        if gdata is not None:
            changed = False
            for row in table_rows(wb["일반조서 체크리스트"], "서식번호"):
                code, st = s(row.get("서식번호")), s(row.get("상태"))
                if not code:
                    continue
                form = gdata.setdefault("forms", {}).setdefault(code, {})
                if st == "검토완료" and not form.get("reviewed"):
                    form["reviewed"] = dt.date.today().isoformat()
                    changed = True
                    log.append(f"{code} 검토완료")
                elif st and st != "검토완료" and form.get("reviewed"):
                    form.pop("reviewed")
                    changed = True
            if changed:
                gc.save_json(gp, gdata)
    return log


def split_wps(v):
    return [x.strip() for x in re.split(r"[,\s]+", s(v)) if x.strip()]


def scan_reviews(folder, case_dir, wn):
    """조서 셀의 '리뷰:' 메모(조치 전)를 할 일 리뷰 줄로 올린다."""
    have = {(t.get("loc"), t.get("text")) for t in wn["todo"]}
    added = 0
    for root, _, names in os.walk(folder):
        for n in sorted(names):
            if not n.endswith(".xlsx") or n.startswith(("~$", "작업노트_", "발송본_")):
                continue
            p = os.path.join(root, n)
            try:
                wb = load_workbook(p)
            except Exception:
                continue
            wp = re.match(r"([0-9A-Z]+(?:-\d+)?)", n)
            for ws in wb.worksheets:
                for row in ws.iter_rows():
                    for c in row:
                        txt = c.comment.text if c.comment else ""
                        if not REVIEW.match(txt or "") or "조치:" in txt:
                            continue
                        loc = f"'{ws.title}'!{c.coordinate}"
                        body = REVIEW.sub("", txt).strip().splitlines()[0]
                        text = f"[조서 메모] {body}"
                        if (loc, text) in have:
                            continue
                        wn["todo"].append({"who": wn.get("writer") or "", "wp": wp.group(1) if wp else "공통",
                                           "kind": "리뷰", "text": text, "loc": loc,
                                           "file": os.path.relpath(p, case_dir)})
                        have.add((loc, text))
                        added += 1
    return added


def wp_key(w):
    return (0, "") if w == "공통" else (1, w)


def write(path, wn, af_dir, general_dir, case_dir):
    wb = Workbook()
    sub = (f"{wn.get('company', '')} · 작성 {wn.get('writer', '')} · 검토 {wn.get('reviewer', '')}"
           f" · 만든 시각 {dt.datetime.now():%Y-%m-%d %H:%M}")
    todo = collections.OrderedDict()
    for t in wn["todo"]:
        todo.setdefault(t.get("who") or "", collections.OrderedDict()).setdefault(t.get("wp") or "공통", []).append(t)

    # 할 일
    t = wb.active
    t.title = "할 일"
    head(t, "할 일", sub + " · 묶음 머리줄의 [+]/[-]로 펼치고 접는다", ["구분", "할 일", "위치", "담당자", "조서"],
         [11, 90, 24, 4, 4])
    t.column_dimensions["D"].hidden = t.column_dimensions["E"].hidden = True
    t.sheet_properties.outlinePr.summaryBelow = False
    r = 5
    for who, wps in todo.items():
        cell(t, r, 1, f"{who}  ({sum(len(v) for v in wps.values())})", bold=True, fill=FILL["who"], size=11)
        for c in (2, 3):
            cell(t, r, c, None, fill=FILL["who"])
        t.cell(r, 4, who)
        r += 1
        for wp in sorted(wps, key=wp_key):
            items = sorted(wps[wp], key=lambda x: KINDS.index(x["kind"]) if x.get("kind") in KINDS else 9)
            name = next((x.get("wp_name") for x in items if x.get("wp_name")), "")
            cell(t, r, 1, f"{wp} {name}".strip() + f"  ({len(items)})", bold=True, fill=FILL["wp"])
            for c in (2, 3):
                cell(t, r, c, None, fill=FILL["wp"])
            t.cell(r, 5, wp)
            t.row_dimensions[r].outlineLevel = 1
            r += 1
            for x in items:
                cell(t, r, 1, x.get("kind"), bold=x.get("kind") == "판단 확인",
                     color="C00000" if x.get("kind") == "판단 확인" else None)
                cell(t, r, 2, x.get("text"))
                c = cell(t, r, 3, x.get("loc"))
                if x.get("file") and x.get("loc") and "!" in x["loc"]:
                    sh, ad = x["loc"].rsplit("!", 1)
                    c.hyperlink = f"{x['file']}#{sh}!{ad.split(':')[0]}"
                    c.font = Font(name=FONT, size=10, color="0563C1", underline="single")
                t.row_dimensions[r].outlineLevel = 2
                r += 1
    t.cell(r + 1, 1, "구분 순서: 판단 확인 → 리뷰 → 회신 후 → 행동. 끝난 줄은 다음에 만들 때 빠진다. "
                     "리뷰 줄은 리뷰어가 지우면 닫힌다.").font = Font(name=FONT, size=9, color="7F7F7F")

    # 자료 요청
    q = wb.create_sheet("자료 요청")
    head(q, "자료 요청 (RFI)", f"{wn.get('company', '')} · 요청일 {wn.get('requested_on', '')} · 회신 칸에 파일명이나 내용을 적어 주세요",
         ["No.", "받는 사람", "요청 자료", "기한", "상태", "회신", "관련 조서(내부)"], [8, 14, 62, 11, 8, 34, 16])
    dv = DataValidation(type="list", formula1='"Open,수령,종결"', allow_blank=False)
    q.add_data_validation(dv)
    for i, v in enumerate(wn["requests"], 5):
        for j, val in enumerate([v["no"], v.get("to"), v.get("text"), v.get("due"), v.get("status") or "Open",
                                 v.get("reply"), ", ".join(v.get("wps", []))], 1):
            cell(q, i, j, val, fill=FILL["int"] if j == 7 else None)
        dv.add(q.cell(i, 5))
    q.cell(4, 7).fill = FILL["int_head"]
    if wn["requests"]:
        q.auto_filter.ref = f"A4:G{4 + len(wn['requests'])}"

    # 질의
    z = wb.create_sheet("질의")
    head(z, "질의", f"{wn.get('company', '')} · 요청일 {wn.get('requested_on', '')} · 질의 하나에 사항 하나. 증빙이 필요하면 비고의 R-번호로",
         ["No.", "받는 사람", "질의", "답변", "비고", "관련 조서(내부)"], [8, 12, 64, 40, 18, 16])
    for i, v in enumerate(wn["queries"], 5):
        for j, val in enumerate([v["no"], v.get("to"), v.get("text"), v.get("answer"), v.get("note"),
                                 ", ".join(v.get("wps", []))], 1):
            cell(z, i, j, val, fill=FILL["int"] if j == 6 else None)
    z.cell(4, 6).fill = FILL["int_head"]
    if wn["queries"]:
        z.auto_filter.ref = f"A4:F{4 + len(wn['queries'])}"

    # 일반조서 체크리스트
    open_forms, checks = [], []
    if os.path.exists(os.path.join(af_dir, "general_forms.json")) and os.path.isdir(general_dir):
        ref, data, rows = gc.rows_of(general_dir, af_dir)
        c = wb.create_sheet("일반조서 체크리스트")
        checks = gc.fill_sheet(c, ref, data, rows, checks_to_todo=True)
        open_forms = [x["code"] for x in rows if x["class"] == "필수" and x["open"]]

    # 요약(맨 앞)
    m = wb.create_sheet("요약", 0)
    m["A1"] = f"작업노트 — {wn.get('company', '')} {wn.get('year', '')}".strip()
    m["A1"].font = Font(name=FONT, size=12, bold=True)
    m["A2"] = sub
    m["A2"].font = Font(name=FONT, size=9, color="7F7F7F")
    m.sheet_view.showGridLines = False
    m.column_dimensions["A"].width = 22
    for col in "BCDEF":
        m.column_dimensions[col].width = 12
    r = 4
    m.cell(r, 1, "할 일").font = Font(name=FONT, size=10, bold=True)
    r += 1
    for j, h in enumerate(["담당자", *KINDS, "합계"], 1):
        cell(m, r, j, h, bold=True, fill=FILL["head"])
    r += 1
    for who, wps in todo.items():
        cnt = collections.Counter(x.get("kind") for v in wps.values() for x in v)
        for j, v in enumerate([who, *(cnt[k] for k in KINDS), sum(cnt.values())], 1):
            cell(m, r, j, v)
        r += 1
    r += 1
    m.cell(r, 1, "수신자별 자료 요청·질의 현황").font = Font(name=FONT, size=10, bold=True)
    r += 1
    for j, h in enumerate(["받는 사람", "미회신 자료 요청", "수령 완료", "질의 미답변", "가장 가까운 회신 기한"], 1):
        cell(m, r, j, h, bold=True, fill=FILL["head"])
    r += 1
    for to in dict.fromkeys([v.get("to") for v in wn["requests"]] + [x.get("to") for x in wn["queries"]]):
        due = min([v.get("due") or "" for v in wn["requests"] if v.get("to") == to and v.get("status") == "Open"] or [""])
        for j, v in enumerate([to, f"=COUNTIFS('자료 요청'!$B:$B,$A{r},'자료 요청'!$E:$E,\"Open\")",
                               f"=COUNTIFS('자료 요청'!$B:$B,$A{r},'자료 요청'!$E:$E,\"수령\")",
                               f"=COUNTIFS(질의!$B:$B,$A{r},질의!$D:$D,\"\")", due], 1):
            cell(m, r, j, v)
        r += 1
    if "일반조서 체크리스트" in wb.sheetnames:
        r += 1
        m.cell(r, 1, f"일반조서 체크리스트: 조치가 필요한 필수 서식 {len(open_forms)}개"
                     + (f" ({', '.join(open_forms)})" if open_forms else "")).font = Font(name=FONT, size=10, bold=True)
        r += 1
    m.cell(r + 1, 1, "계정담당자는 할 일·자료 요청·질의 세 시트만 본다. 일반조서 체크리스트는 일반조서 담당이 관리한다. "
                     "노란 열(관련 조서)은 내부용이라 회사 발송본에서 빠진다.").font = Font(name=FONT, size=9, color="7F7F7F")
    for ws in wb.worksheets:
        page(ws)
    wb.save(path)
    return checks


def _norm(x):
    return re.sub(r"[\s\W_]+", "", str(x or "")).lower()


WAIT = re.compile(r"(자료|회신|답변)\s*(수령|받은|받고|입수)\s*(후|뒤)|결론\s*보류|[RQ]-\d{3}")


def dup_warnings(wn):
    """한 사항은 한 곳에만 둔다(결정 267). 중복 의심과 자료 대기 할 일을 돌려준다. 고치지는 않는다."""
    rows = [("할 일", t.get("id") or t.get("text", "")[:12], t) for t in wn.get("todo", []) if t.get("kind") != "리뷰"]
    rows += [("자료 요청", r.get("no"), r) for r in wn.get("requests", []) if r.get("status") != "종결"]
    rows += [("질의", q.get("no"), q) for q in wn.get("queries", []) if q.get("status") != "불필요"]
    out = []
    for i, (ka, ia, a) in enumerate(rows):
        na = _norm(a.get("text"))
        if len(na) < 8:
            continue
        for kb, ib, b in rows[i + 1:]:
            nb = _norm(b.get("text"))
            if len(nb) < 8:
                continue
            # 대상자를 달리해 같은 질문을 하는 것은 대조용이라 중복이 아니다
            if ka == kb == "질의" and a.get("target") and b.get("target") and a["target"] != b["target"]:
                continue
            short, long_ = sorted((na, nb), key=len)
            if short == long_ or (len(short) >= 8 and short in long_):
                out.append(f"중복 의심: {ka} {ia} ↔ {kb} {ib}. 한 곳으로 합치고 관련 조서를 더한다")
    for t in wn.get("todo", []):
        if t.get("kind") in ("판단 확인", "행동", "리뷰"):
            continue
        if t.get("kind") != "회신 후" and WAIT.search(t.get("text", "")):
            out.append(f"자료 대기 할 일: {t.get('id') or t.get('text', '')[:20]}. 회신 전에는 자료 요청 관련 조서 칸에만 둔다")
    for t in wn.get("todo", []):
        if t.get("kind") == "판단 확인" and re.search(r"(입수|수령|받은)\s*(후|뒤)|자료", t.get("text", "")) \
                and not t.get("refs") and not re.search(r"[RQ]-\d{3}", t.get("text", "")):
            out.append(f"판단 확인 {t.get('id') or t.get('text', '')[:20]}: 필요한 자료·질의 번호(refs)를 적는다")
    return out


def build(a):
    af = a.auditflow
    wp_path = os.path.join(af, "worknote.json")
    wn = load_json(wp_path, None)
    if wn is None:
        g = load_json(os.path.join(af, "general_forms.json"), {})
        wn = {"company": g.get("company", ""), "year": g.get("year", ""), "writer": "", "reviewer": "",
              "requested_on": "", "todo": [], "requests": [], "queries": []}
    for k in ("todo", "requests", "queries"):
        wn.setdefault(k, [])
    path = note_path(a.case, wn)
    log = pull(path, wn, af)
    if a.workpapers:
        n = scan_reviews(a.workpapers, a.case, wn)
        if n:
            log.append(f"조서 리뷰 메모 {n}개를 할 일로 올림")
    bad = [x for x in wn["todo"] if x.get("kind") not in KINDS]
    if bad:
        sys.exit(f"할 일 구분은 {', '.join(KINDS)} 넷이다: {bad[0].get('kind')}")
    # 범위 요소처럼 사람이 정할 것은 할 일 '공통' 판단 확인으로 보낸다
    general = a.general or os.path.join(a.case, "일반조서")
    wn["todo"] = [x for x in wn["todo"] if x.get("auto") != "checklist"]
    checks = write(path, wn, af, general, a.case)
    if checks:
        for c in checks:
            wn["todo"].append({"who": wn.get("writer") or "", "wp": "공통", "kind": "판단 확인", "auto": "checklist",
                               "text": f"감사 범위: {c}", "loc": "'일반조서 체크리스트'"})
        write(path, wn, af, general, a.case)
    save_json(wp_path, wn)
    print(json.dumps({"file": path, "반영": log,
                      "열린 할 일": len(wn["todo"]),
                      "미회신 요청": sum(r.get("status") == "Open" for r in wn["requests"]),
                      "미답변 질의": sum(not s(q.get("answer")) for q in wn["queries"]),
                      "확인": dup_warnings(wn)}, ensure_ascii=False))


def export(a):
    wn = load_json(os.path.join(a.auditflow, "worknote.json"), None)
    if wn is None:
        sys.exit("auditflow/worknote.json이 없다. 먼저 build를 돌린다")
    mine = [v for v in wn["requests"] if v.get("to") == a.to and v.get("status") == "Open"]
    myq = [q for q in wn["queries"] if q.get("to") == a.to and not s(q.get("answer"))]
    if not mine and not myq:
        sys.exit(f"{a.to}에게 보낼 미회신 자료 요청이나 미답변 질의가 없습니다.")
    co, yr = wn.get("company") or "회사", wn.get("year") or ""
    wb = Workbook()
    x = wb.active
    x.title = "자료 요청"
    head(x, f"자료 요청 (RFI) — {a.to}", f"{co} · 요청일 {wn.get('requested_on', '')} · 제출한 자료의 파일명이나 회신 내용을 '회신' 칸에 적어 주세요",
         ["No.", "받는 사람", "요청 자료", "기한", "상태", "회신"], [8, 12, 64, 11, 8, 36])
    for i, v in enumerate(mine, 5):
        for j, val in enumerate([v["no"], v.get("to"), v.get("text"), v.get("due"), v.get("status"), v.get("reply")], 1):
            cell(x, i, j, val)
    y = wb.create_sheet("질의")
    head(y, f"질의 — {a.to}", f"{co} · 요청일 {wn.get('requested_on', '')}", ["No.", "받는 사람", "질의", "답변", "비고"],
         [8, 12, 66, 44, 18])
    for i, v in enumerate(myq, 5):
        for j, val in enumerate([v["no"], v.get("to"), v.get("text"), v.get("answer"), v.get("note")], 1):
            cell(y, i, j, val)
    for ws in wb.worksheets:
        page(ws)
    name = f"발송본_{a.to}_{co}_{yr}.xlsx"
    wb.save(os.path.join(a.case, name))
    dues = sorted(v.get("due") for v in mine if v.get("due"))
    lines = [f"제목: [{co} {yr} 감사] 자료 요청·질의 (요청 {len(mine)}건, 질의 {len(myq)}건)", "",
             f"{a.to}님, 안녕하세요.", f"{co} {yr} 회계감사에 필요한 자료와 확인 사항을 첨부했습니다.", ""]
    if mine:
        lines.append(f"- 자료 요청 {len(mine)}건: {mine[0]['no']}" + (" 외" if len(mine) > 1 else "")
                     + (f". 가장 가까운 회신 기한 {dues[0]}" if dues else ""))
    if myq:
        lines.append(f"- 질의 {len(myq)}건: {myq[0]['no']}" + (" 외" if len(myq) > 1 else ""))
    guide = []
    if mine:
        guide.append("자료를 보내실 때는 파일명 앞에 요청 번호(예: R-001)를 붙이고, 첨부 파일의 '회신' 칸에 파일명을 적어 주세요.")
    if myq:
        guide.append("질의에 대한 답변은 '답변' 칸에 적어 주세요.")
    lines += [""] + guide + ["",
              f"첨부: {name}", f"{wn.get('writer', '')} 드림"]
    mail = os.path.join(a.case, f"이메일초안_{a.to}.txt")
    with open(mail, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print(json.dumps({"발송본": name, "이메일 초안": os.path.basename(mail), "요청": len(mine), "질의": len(myq)},
                     ensure_ascii=False))


def trail(a):
    af = a.auditflow
    eng = load_json(os.path.join(af, "engagement.json"), {"threads": []})
    decs = []
    dp = os.path.join(af, "decisions.jsonl")
    if os.path.exists(dp):
        with open(dp, encoding="utf-8") as f:
            decs = [json.loads(line) for line in f if line.strip()]
    items = [i for t in eng.get("threads", []) for i in t.get("items", [])]
    cnt = collections.Counter(i.get("status") for i in items)
    wb = Workbook()
    w = wb.active
    w.title = "수행기록"
    head(w, f"수행기록 — {eng.get('company', '')}".rstrip(" —"),
         f"만든 시각 {dt.datetime.now():%Y-%m-%d %H:%M} · 카드 {len(eng.get('threads', []))}개 · 산출요소 {len(items)}개"
         f" (수행 {cnt['수행']} / 해당없음 {cnt['해당없음']} / 범위 제외 {cnt['범위 제외']} / 진행중 {cnt['진행중']}"
         f" / 미수행 {cnt['미수행']}) · 원천 engagement.json, 이 파일은 고치지 않는다",
         ["ID", "절차", "상태", "근거", "위치"], [12, 60, 10, 50, 24])
    w.sheet_properties.outlinePr.summaryBelow = False
    r = 5
    groups = collections.OrderedDict()
    for t in eng.get("threads", []):
        for i in t.get("items", []):
            wp = i.get("wp") or t.get("wp") or t.get("account") or t.get("card") or "?"
            groups.setdefault(wp, []).append((t, i))
    for wp, rows in groups.items():
        acc = rows[0][0].get("account", "")
        cell(w, r, 1, f"{wp} {acc}".strip() + f"  ({len(rows)})", bold=True, fill=FILL["wp"])
        for c in range(2, 6):
            cell(w, r, c, None, fill=FILL["wp"])
        r += 1
        for _, i in rows:
            st = i.get("status", "")
            module = bool(i.get("module")) or not re.match(r"^[A-Z]{2}-", i.get("item_code", ""))
            vals = [("  " if module else "") + i.get("item_code", ""), i.get("title", ""), st, i.get("reason", ""),
                    i.get("location", "")]
            for j, v in enumerate(vals, 1):
                cell(w, r, j, v, fill=FILL.get(st), color="808080" if st in ("해당없음", "범위 제외") else None)
            w.row_dimensions[r].outlineLevel = 2 if module else 1
            if st == "수행":
                w.row_dimensions[r].hidden = True
            r += 1
    d = wb.create_sheet("판단 기록")
    head(d, "판단 기록", "원천 decisions.jsonl", ["날짜", "조서", "종류", "내용", "결정자"], [12, 12, 10, 80, 14])
    for k, x in enumerate(decs, 5):
        for j, v in enumerate([x.get("date") or x.get("decided_at", ""), x.get("wp") or x.get("account", ""),
                               x.get("kind", ""), x.get("summary") or x.get("question") or x.get("decision", ""),
                               x.get("decided_by", "")], 1):
            cell(d, k, j, v)
    for ws in wb.worksheets:
        page(ws)
    path = os.path.join(af, "수행기록.xlsx")
    wb.save(path)
    print(json.dumps({"file": path, "산출요소": len(items), "진행중": cnt["진행중"], "미수행": cnt["미수행"]},
                     ensure_ascii=False))


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("cmd", choices=["build", "export", "trail"])
    ap.add_argument("case", nargs="?", default=".")
    ap.add_argument("--auditflow")
    ap.add_argument("--general")
    ap.add_argument("--workpapers")
    ap.add_argument("--to")
    a = ap.parse_args()
    if not os.path.isdir(a.case):
        sys.exit(f"안건 폴더가 없다: {a.case}")
    a.auditflow = a.auditflow or os.path.join(a.case, "auditflow")
    if a.cmd == "build":
        build(a)
    elif a.cmd == "export":
        if not a.to:
            sys.exit("export는 --to <받는 사람>이 필요하다")
        export(a)
    else:
        trail(a)


if __name__ == "__main__":
    main()
