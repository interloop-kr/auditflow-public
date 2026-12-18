"""일반조서 서식 판정. 구간 폴더를 만들고 서식별 대상 여부와 상태를 정한다.
결과는 auditflow/general_forms.json과 작업노트 화면(감사절차 > 일반조서)에서 본다(결정 269).
엑셀 체크리스트 파일은 --xlsx를 줄 때만 만든다(작업노트 없이 일반조서만 맡은 경우).

사용:
  python3 general_checklist.py init    <출력폴더> [--auditflow auditflow] [--company 회사] [--year FY2026] [--standard KIFRS|KGAAP|small]
  python3 general_checklist.py ask     <출력폴더> [--auditflow auditflow] [--all]   사용자에게 물을 것(마크다운)
  python3 general_checklist.py confirm <출력폴더> [--auditflow auditflow] --factor 연결 --value yes|no --by 확인자
  python3 general_checklist.py build   <출력폴더> [--auditflow auditflow] [--strict] [--xlsx]
  python3 general_checklist.py cells   <서식 사본.xlsx> [--form <동봉 서식 원본>]       가려진 값·인쇄 영역 밖 값 점검

--auditflow를 주지 않으면 <출력폴더>/auditflow, 그 위 폴더의 auditflow 순으로 general_forms.json을 찾는다.
못 찾으면 <출력폴더> 위 폴더에 auditflow를 만들고 경고한다.

init    : <출력폴더> 아래에 1000_감사계약, 2000_위험평가, 3000_위험대응, 7000_그룹감사, 8000_감사완결 폴더를
          만들고(있으면 그대로), auditflow/general_forms.json이 없으면 판정 요소를 빈 값으로 만든 뒤 build를 돌린다.
ask     : 포함 여부를 물어야 하는 범위 요소(대상으로 판단했는데 확인 전)와 근거를 못 찾은 요소만 표로 낸다.
          --all이면 판정 요소 전체.
confirm : 사용자 답을 profile에 적고 build를 돌린다. 내부회계 감사를 포함하면 9000_내부회계 폴더를 만든다.
build   : 판정을 다시 하고 요약을 출력한다. --xlsx면 <출력폴더>/일반조서_체크리스트.xlsx도 만든다.
          --strict면 열린 필수 서식이 있을 때 종료 코드 1.
cells   : 서식 사본에서 병합 안쪽 칸에 들어가 가려진 값과 인쇄 영역 밖에 있는 값을 찾는다. 있으면 종료 코드 1.
          새로 쓴 칸의 조서번호(Ref. 뒤나 번호만 든 칸)가 서식 목록에 없거나, 예시값(XX, 홍길동, "(예시" 등)이
          남아 있어도 잡는다. 번호가 주제에 맞는지는 출력 끝의 "Ref. 목록"을 보고 사람이 확인한다.
          원본 서식에 있던 값은 원본(--form)을 주면 빼고 본다.

판정 요소(references/general-forms.json의 factors):
  자료   자료와 DART로 Claude가 판정한다. 묻지 않고 근거를 적는다.
  진행   감사 중에 생기는 것(유의적 사항). 값이 비어도 묻지 않고 작성전으로 둔다.
  범위   조서화 여부가 감사 범위 결정인 것(그룹감사, 내부회계 감사, 전문가·내부감사·서비스조직 활용, 통제 의존).
         자료로 대상이 아니면 해당없음과 근거. 대상으로 판단되면 포함 여부를 사용자에게 확인한다.

auditflow/general_forms.json:
  {"company": "", "year": "", "standard": "KIFRS | KGAAP | small(서식명을 그 묶음 이름으로 낸다)",
   "profile": {"초도감사": {"value": true | false | null, "basis": "판정 근거", "confirmed_by": ""}, ...},
   "forms": {"1300A": {"applies": "예|아니오", "handling": "시스템대체|해당없음",
                       "file": "", "reason": "", "system": "법인 시스템 이름", "system_ref": "기록 위치",
                       "reviewed": "검토완료 날짜"}}}

상태는 다섯 단어만 쓴다: 작성(파일 있음), 검토완료(작성 + forms.<번호>.reviewed), 작성전, 시스템대체, 해당없음.
작업노트(worknote.py build)에서 상태를 검토완료로 바꾸면 reviewed에 날짜가 남는다.
비고: 해당 시 서식은 판정 근거를 적는다. 확인할 것은 맨 앞에 "확인 필요: ..."로 적고 노란색으로 둔다.
      포함 여부 질문은 요소마다 첫 행에만 적고, 같은 요소의 다른 행은 "포함 여부 확인 후 작성"으로 적는다.
시스템대체 행은 상태~비고를 회색으로. 산출 파일 "[법인 시스템] <system>", 비고 "시스템 기록: <system_ref>".
시트는 하나(체크리스트): 맨 위 집계, 아래에 구간별로 서식 한 줄씩(서식번호·서식명·구분·상태·산출 파일·비고).
"""

import argparse
import datetime as dt
import json
import os
import re
import sys

for _s in (sys.stdout, sys.stderr):  # Windows 콘솔에서 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
REF = os.path.join(HERE, "..", "references", "general-forms.json")
FOLDERS = {"감사계약": "1000_감사계약", "위험평가": "2000_위험평가", "위험 대응": "3000_위험대응",
           "그룹감사": "7000_그룹감사", "감사완결": "8000_감사완결", "내부회계 감사": "9000_내부회계"}
BASE_FOLDERS = [v for k, v in FOLDERS.items() if k != "내부회계 감사"]
OUT_NAME = "일반조서_체크리스트.xlsx"
STATUS = ("작성", "검토완료", "작성전", "시스템대체", "해당없음")  # 상태 칸에는 이 다섯 단어만 쓴다

FONT = "맑은 고딕"
FILL = {k: PatternFill("solid", fgColor=v) for k, v in {
    "head": "002060", "sec": "D9E1F2", "작성": "E2EFDA", "검토완료": "C6E0B4", "작성전": "FCE4D6", "시스템대체": "D9D9D9",
    "확인": "FFF2CC"}.items()}
SIDE = Side(style="thin", color="A6A6A6")
BOX = Border(left=SIDE, right=SIDE, top=SIDE, bottom=SIDE)


def load_json(path, default):
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return default


def save_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)


def find_files(out_dir: str, codes: list[str]) -> dict[str, list[str]]:
    """파일명 앞머리 서식번호(여러 개면 · 로 이음)로 파일을 찾는다."""
    found: dict[str, list[str]] = {}
    for root, _, files in os.walk(out_dir):
        if os.path.basename(root) == "auditflow":
            continue
        for fn in files:
            if fn.startswith(("~$", ".")) or fn == OUT_NAME:
                continue
            head = os.path.splitext(re.split(r"[_ ]", fn, maxsplit=1)[0])[0]
            for part in head.split("·"):
                if part not in codes:
                    # 프로세스별로 나눈 파일(2531-1, 2531A-2 등)은 본 서식으로 센다
                    base = re.sub(r"-\d+$", "", part)
                    if base == part or base not in codes:
                        continue
                    part = base
                found.setdefault(part, []).append(fn)
    return found


def by_profile(when: list[str], profile: dict, factors: dict) -> dict:
    """when 요소를 profile로 판정한다."""
    reasons, ask, unknown = [], [], []
    for w in when:
        neg, key = w.startswith("!"), w.lstrip("!")
        item = profile.get(key) or {}
        v = item.get("value")
        if v is None:
            if factors.get(key, {}).get("kind") == "진행":
                reasons.append(f"{key}: {factors[key]['how']}")
            else:
                unknown.append(key)
            continue
        label = f"{key} {'예' if v else '아니오'}" + (f"({item['basis']})" if item.get("basis") else "")
        ok = (not v) if neg else bool(v)
        if not ok:
            return {"applies": "아니오", "basis": label, "ask": [], "unknown": []}
        reasons.append(label)
        if factors.get(key, {}).get("kind") == "범위" and v and not item.get("confirmed_by"):
            ask.append(key)
    if unknown:
        return {"applies": "판정 필요", "basis": "; ".join(reasons), "ask": ask, "unknown": unknown}
    return {"applies": "예", "basis": "; ".join(reasons), "ask": ask, "unknown": []}


def judge(form: dict, st: dict, data: dict, files: list[str], factors: dict) -> dict:
    p = {"applies": st.get("applies"), "basis": "", "ask": [], "unknown": []}
    if not p["applies"]:
        if form["class"] == "필수":
            p["applies"] = "예"
        elif form["class"] == "보조":
            p["applies"] = "선택"
        else:
            p = by_profile(form.get("when", []), data.get("profile", {}), factors)
    applies = p["applies"]
    handling = (st.get("handling") or "").replace(" ", "")
    if handling == "시스템대체":
        status = "시스템대체"
    elif files:
        status = "검토완료" if st.get("reviewed") else "작성"
    elif handling == "해당없음" or applies in ("아니오", "선택"):
        status = "해당없음"
    else:
        status = "작성전"

    out = list(files) or ([os.path.basename(st["file"])] if st.get("file") else [])
    check, notes = [], []
    if p["unknown"]:
        check.append("판정 근거 없음: " + ", ".join(p["unknown"]))
    if st.get("reason"):
        notes.append(st["reason"])
    elif p["basis"]:
        notes.append("근거: " + p["basis"])
    if applies == "선택" and status == "해당없음" and not st.get("reason"):
        notes.append("보조 서식. 필요할 때만 쓴다")
    sysname, sysref = st.get("system", ""), st.get("system_ref", "")
    if status == "시스템대체":
        out = [f"[법인 시스템] {sysname or '(시스템 이름)'}"] + out
        if sysref:
            notes.append(f"시스템 기록: {sysref}")
        else:
            check.append("시스템 기록 위치(승인일·문서번호)")
    elif sysname or sysref:
        notes.append(f"일부 법인 시스템 참조: {' '.join(t for t in (sysname, sysref) if t)}")
    elif status == "작성전" and form.get("system") == "대체 흔함":
        notes.append("법인 시스템 기록이 있으면 시스템대체")
    elif status == "작성전" and form.get("system") == "일부 대체":
        notes.append("일부 칸은 법인 시스템 기록으로 갈음할 수 있음")
    if status == "해당없음" and applies == "예" and not st.get("reason"):
        check.append("해당없음 사유")
    if form.get("note"):
        notes.append(form["note"])
    need_work = status == "작성전" and applies in ("예", "판정 필요") and form.get("cards") != "카드 없음"
    return {"applies": applies, "status": status, "ask": p["ask"], "need_work": need_work,
            "check_items": check, "notes": notes, "file": "\n".join(out)}


def finish(rows: list[dict], factors: dict) -> None:
    """포함 여부 질문은 요소마다 첫 행에만 확인 필요로 적고, 나머지 행은 같은 질문을 가리킨다."""
    seen = set()
    for x in rows:
        check = list(x["check_items"])
        if x["ask"]:
            new = [k for k in x["ask"] if k not in seen]
            if new:
                check.insert(0, "포함 여부(" + ", ".join(factors[k]["q"] for k in new) + ")")
                seen.update(new)
            else:
                x["notes"].insert(0, "포함 여부 확인 후 작성(" + ", ".join(x["ask"]) + ")")
        x["check"] = bool(check)
        x["open"] = x["need_work"] or bool(check)
        x["note"] = "\n".join(([f"확인 필요: {'; '.join(check)}"] if check else []) + x["notes"])


def put(ws, r, j, v, fill=None, bold=False, center=False, plain=False, size=10, color=None):
    c = ws.cell(r, j, v)
    c.font = Font(name=FONT, size=size, bold=bold, color=color)
    c.alignment = Alignment(vertical="top", wrap_text=not plain, horizontal="center" if center else None)
    c.border = Border() if plain else BOX
    if fill:
        c.fill = fill
    return c


def rows_of(out_dir: str, af_dir: str):
    ref = load_json(REF, None)
    data = load_json(os.path.join(af_dir, "general_forms.json"), {"forms": {}})
    files = find_files(out_dir, [f["code"] for f in ref["forms"]])
    std = (data.get("standard") or "KIFRS").upper()
    if std == "KGAAP":
        ref["forms"] = [{**f, "name": f.get("name_kgaap", f["name"])} for f in ref["forms"]]
    rows = [{**f, **judge(f, data.get("forms", {}).get(f["code"], {}), data, files.get(f["code"], []), ref["factors"])}
            for f in ref["forms"]]
    finish(rows, ref["factors"])
    return ref, data, rows


def build(out_dir: str, af_dir: str, xlsx: bool = False) -> tuple[str, list[dict]]:
    ref, data, rows = rows_of(out_dir, af_dir)
    if not xlsx:
        return "", rows
    wb = Workbook()
    ws = wb.active
    ws.title = "체크리스트"
    fill_sheet(ws, ref, data, rows)
    path = os.path.join(out_dir, OUT_NAME)
    wb.save(path)
    return path, rows


def fill_sheet(ws, ref, data, rows, checks_to_todo=False) -> list[str]:
    """체크리스트 한 시트를 채운다. checks_to_todo면 '확인 필요'를 비고에 쓰지 않고 목록으로 돌려준다
    (작업노트 할 일 '공통' 판단 확인으로 보낸다)."""
    todo = []
    if checks_to_todo:
        # 포함 여부(범위 요소)는 사람이 정한다: 비고 대신 요소마다 한 줄로 돌려준다
        factors = ref["factors"]
        for k in dict.fromkeys(k for x in rows for k in x["ask"]):
            codes = [x["code"] for x in rows if k in x["ask"]]
            todo.append(f"{factors[k]['q']} (서식 {', '.join(codes[:6])}{' 외' if len(codes) > 6 else ''}) ① 포함 ② 제외")
        for x in rows:
            if x["ask"]:
                x["note"] = "\n".join(l for l in x["note"].split("\n")
                                      if not l.startswith("포함 여부 확인 후") and "포함 여부(" not in l)
                x["note"] = x["note"].replace("확인 필요: ; ", "확인 필요: ")
                if x["note"].strip() in ("확인 필요:", "확인 필요: "):
                    x["note"] = ""
                x["check"] = x["note"].startswith("확인 필요")
    heads = ["서식번호", "서식명", "구분", "상태", "산출 파일", "비고"]
    widths = [9, 36, 8, 12, 38, 46]

    put(ws, 1, 1, f"일반조서 체크리스트 — {data.get('company') or '(회사)'} {data.get('year') or ''}".strip(),
        plain=True, size=14, bold=True, color="002060")
    cnt = {s: sum(x["status"] == s for x in rows) for s in STATUS}
    put(ws, 2, 1, f"서식 {len(rows)}개 · 작성 {cnt['작성']} · 검토완료 {cnt['검토완료']} · 작성전 {cnt['작성전']} · 시스템대체 {cnt['시스템대체']}"
                  f" · 해당없음 {cnt['해당없음']}  |  확인 필요 {sum(x['check'] for x in rows) + len(todo)}"
                  f" · 조치가 필요한 필수 서식 {sum(x['class'] == '필수' and x['open'] for x in rows)}", plain=True, bold=True)
    asks = sorted({k for x in rows for k in x["ask"]})
    if asks:
        put(ws, 3, 1, "포함 여부 확인 전: " + ", ".join(asks), plain=True, bold=True, color="9C5700")
    put(ws, 4, 1, f"기준: {ref['edition']}. 상태는 작성·검토완료·작성전·시스템대체·해당없음. 해당 시 서식은 비고에 판정 근거, "
                  + ("확인할 것은 작업노트 할 일 '공통'에 있다." if checks_to_todo else "확인할 것은 비고 맨 앞에 적는다."), plain=True, size=9, color="595959")

    hr = 6
    for j, (h, w) in enumerate(zip(heads, widths), 1):
        c = put(ws, hr, j, h, fill=FILL["head"], bold=True, center=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(hr + 1, 3)
    ws.print_title_rows = f"{hr}:{hr}"

    r = hr + 1
    for sec, folder in FOLDERS.items():
        part = [x for x in rows if x["section"] == sec]
        if not part:
            continue
        put(ws, r, 1, f"{folder.replace('_', ' ')}  ({len(part)}개)", bold=True, fill=FILL["sec"])
        for j in range(2, len(heads) + 1):
            put(ws, r, j, None, fill=FILL["sec"])
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(heads))
        r += 1
        for x in part:
            gray = x["status"] == "시스템대체"
            for j, v in enumerate([x["code"], x["name"], x["class"], x["status"], x["file"], x["note"]], 1):
                fill = None
                if gray and j >= 4:
                    fill = FILL["시스템대체"]
                elif j == 4:
                    fill = FILL.get(x["status"])
                if j == 6 and x["check"]:
                    fill = FILL["확인"]
                put(ws, r, j, v, fill=fill, center=j in (1, 3, 4), bold=j == 1 and x["class"] == "필수",
                    color="808080" if x["status"] == "해당없음" and j >= 4 else None)
            r += 1
    ws.auto_filter.ref = f"A{hr}:{get_column_letter(len(heads))}{r - 1}"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_view.showGridLines = False
    if checks_to_todo:
        dv = DataValidation(type="list", formula1='"' + ",".join(STATUS) + '"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"D{hr + 1}:D{r - 1}")
    return todo


def ask_table(out_dir: str, af_dir: str, show_all: bool) -> str:
    ref, data, rows = rows_of(out_dir, af_dir)
    prof = data.get("profile", {})
    asks = {k for x in rows for k in x["ask"]}
    lines = ["| 판정 요소 | 판정 | 근거 | 갈리는 서식 |", "|---|---|---|---|"]
    for key, f in ref["factors"].items():
        item = prof.get(key) or {}
        v = item.get("value")
        if not show_all and key not in asks and (v is not None or f["kind"] == "진행"):
            continue
        codes = [x["code"] for x in ref["forms"] if any(w.lstrip("!") == key for w in x.get("when", []))]
        val = "예" if v is True else ("아니오" if v is False else "미정")
        if key in asks:
            val += " → 포함할까요?"
        lines.append(f"| {f['q']} | {val} | {item.get('basis', '') or f['how']} | {', '.join(codes)} |")
    return "\n".join(lines) if len(lines) > 2 else "확인할 사항이 없습니다."


def init(out_dir: str, af_dir: str, company: str, year: str, standard: str = ""):
    for folder in BASE_FOLDERS:
        os.makedirs(os.path.join(out_dir, folder), exist_ok=True)
    os.makedirs(af_dir, exist_ok=True)
    sp = os.path.join(af_dir, "general_forms.json")
    if not os.path.exists(sp):
        factors = load_json(REF, None)["factors"]
        save_json(sp, {"company": company, "year": year, "standard": standard or "KIFRS",
                       "profile": {k: {"value": None, "basis": "", "confirmed_by": ""} for k in factors},
                       "forms": {}})
    elif standard:
        data = load_json(sp, {})
        data["standard"] = standard
        save_json(sp, data)


_CODE = re.compile(r"(?<![\d.\-])(?<!\d,)([1-37-9]\d{3}[A-Z]{0,2})(?:-([0-9A-Za-z]+))?(?!\d|,\d)")
_CODE_ONLY = re.compile(r"^\s*(?:Ref\.?\s*)?[1-37-9]\d{3}[A-Z]{0,2}(?:-[0-9A-Za-z]+)?(?:\s*[,/·]\s*(?:Ref\.?\s*)?[1-37-9]\d{3}[A-Z]{0,2}(?:-[0-9A-Za-z]+)?)*\s*$")
_DATE = re.compile(r"\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}")
EXAMPLE_MARKS = re.compile(r"\bX{2,}\b|홍길동|ABC ERP|OO페이롤|\(예시")


def form_codes() -> set[str]:
    return {f["code"] for f in load_json(REF, {"forms": []})["forms"]}


def ref_issues(text: str, codes: set[str], explicit_only: bool = False) -> list[str]:
    """Ref. 번호가 서식 목록에 없거나 예시값(XX, 홍길동 등)이 남았으면 알린다.
    explicit_only면 "Ref" 뒤 번호만 본다(계정 조서처럼 숫자가 많은 시트)."""
    if not isinstance(text, str) or not text.strip():
        return []
    out = []
    if EXAMPLE_MARKS.search(text):
        out.append("예시값이 남아 있다(" + EXAMPLE_MARKS.search(text).group(0).strip() + ")")
    body = _DATE.sub(" ", text)
    if explicit_only:
        spans = [m.group(1) for m in re.finditer(r"Ref\.?\s*([^\n;)]*)", body)]
    else:
        spans = [body] if (_CODE_ONLY.match(body) or "Ref" in body) else []
    for sp in spans:
        for base, sub in _CODE.findall(sp):
            if base not in codes and base[:4] not in codes:
                out.append(f"서식 목록에 없는 조서번호 {base}" + (f"-{sub}" if sub else ""))
            elif sub and re.fullmatch(r"X+|x+", sub):
                out.append(f"조서번호 자리표시 {base}-{sub}")
    return out


def ref_list(path: str, form: str | None = None) -> list[str]:
    """새로 쓴 칸의 조서번호와 서식명을 모은다."""
    import openpyxl
    names = {f["code"]: f["name"] for f in load_json(REF, {"forms": []})["forms"]}
    base = {}
    if form:
        fb = openpyxl.load_workbook(form)
        base = {(ws.title, c.coordinate): c.value for ws in fb.worksheets for row in ws.iter_rows() for c in row}
    out = []
    for ws in openpyxl.load_workbook(path).worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or base.get((ws.title, c.coordinate)) == v:
                    continue
                if not (_CODE_ONLY.match(_DATE.sub(" ", v)) or "Ref" in v):
                    continue
                for b, sub in _CODE.findall(_DATE.sub(" ", v)):
                    nm = names.get(b) or names.get(b[:4], "?")
                    out.append(f"{ws.title}!{c.coordinate} {b}{'-' + sub if sub else ''}({nm})")
    return out


def find_auditflow(out_dir: str, given: str, cmd: str) -> str:
    """--auditflow를 주지 않았으면 출력 폴더 쪽 auditflow 기록을 먼저 찾는다. 못 찾으면 어디에 만드는지 알린다."""
    if given != "auditflow" or os.path.exists(os.path.join(given, "general_forms.json")):
        return given
    out = os.path.abspath(out_dir)
    for cand in (os.path.join(out, "auditflow"), os.path.join(os.path.dirname(out), "auditflow"),
                 os.path.join(os.path.dirname(os.path.dirname(out)), "auditflow")):
        if os.path.exists(os.path.join(cand, "general_forms.json")):
            print(f"auditflow 기록: {cand}", file=sys.stderr)
            return cand
    where = os.path.join(os.path.dirname(out), "auditflow")
    if cmd != "init":
        print(f"경고: auditflow 기록(general_forms.json)을 찾지 못했다. {where}에 새로 만든다. "
              "기존 기록이 있으면 --auditflow로 그 폴더를 준다.", file=sys.stderr)
    return where


def cells_check(path: str, form: str | None = None) -> list[str]:
    """병합 안쪽 칸의 값(가려짐)과 인쇄 영역 밖 값을 찾는다. form이 있으면 원본에도 있던 값은 뺀다.
    머리글이 "검증"인 열은 수행원칙의 검산 열이라 인쇄 영역 밖이어도 뺀다.
    원본에서 수식이던 칸(보조열 등)은 다시 계산하면 값이 바뀌므로 뺀다.
    openpyxl은 병합 안쪽 값을 읽지 않으므로 시트 XML을 직접 본다.
    공유 문자열은 번호가 아니라 글자로 비교한다(Excel로 저장하면 번호가 바뀐다)."""
    import zipfile
    import xml.etree.ElementTree as ET
    from openpyxl.utils import column_index_from_string, range_boundaries

    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

    def read(p):
        z = zipfile.ZipFile(p)
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        names = [s.get("name") for s in wb.find("m:sheets", ns)]
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", ns):
                shared.append("".join(t.text or "" for t in si.iter("{%s}t" % ns["m"])))
        areas = {}
        for d in wb.iter("{%s}definedName" % ns["m"]):
            if d.get("name") == "_xlnm.Print_Area" and d.get("localSheetId") is not None:
                areas[names[int(d.get("localSheetId"))]] = d.text or ""
        sheets = {}
        for s in wb.find("m:sheets", ns):
            t = rels[s.get(rid)].lstrip("/")
            t = t if t.startswith("xl/") else "xl/" + t
            x = ET.fromstring(z.read(t))
            vals, formulas = {}, set()
            for c in x.iter("{%s}c" % ns["m"]):
                if c.find("m:f", ns) is not None:
                    formulas.add(c.get("r"))
                v = c.find("m:v", ns)
                isv = c.find("m:is", ns)
                if (v is not None and (v.text or "") != "") or isv is not None:
                    if v is None:
                        val = "".join(isv.itertext())
                    elif c.get("t") == "s" and v.text.isdigit() and int(v.text) < len(shared):
                        val = shared[int(v.text)]
                    else:
                        val = v.text
                    vals[c.get("r")] = val
            merges = [m.get("ref") for m in x.iter("{%s}mergeCell" % ns["m"])]
            sheets[s.get("name")] = (vals, merges, areas.get(s.get("name"), ""), formulas)
        return sheets

    def rc(ref):
        m = re.match(r"([A-Z]+)(\d+)", ref)
        return column_index_from_string(m.group(1)), int(m.group(2))

    cur = read(path)
    base = read(form) if form else {}
    issues = []
    codes = form_codes()
    for name, (vals, merges, area, _) in cur.items():
        bvals, _, _, bform = base.get(name, ({}, [], "", set()))
        new = {k: v for k, v in vals.items() if bvals.get(k) != v and k not in bform}
        for ref, v in new.items():
            for msg in ref_issues(v, codes):
                issues.append(f"{name}!{ref} {msg}")
        for mref in merges:
            c0, r0, c1, r1 = range_boundaries(mref)
            for ref in new:
                c, r = rc(ref)
                if c0 <= c <= c1 and r0 <= r <= r1 and (c, r) != (c0, r0):
                    issues.append(f"{name}!{ref} 병합 {mref} 안쪽이라 가려짐")
        if area:
            boxes = [range_boundaries(x.split("!")[-1].replace("$", "")) for x in area.split(",")]
            # 수행원칙의 "검증" 열(인쇄 영역 밖 검산 수식)은 허용한다.
            check_cols = {rc(k)[0] for k, v in vals.items() if isinstance(v, str) and v.strip() == "검증"}
            for ref in new:
                c, r = rc(ref)
                if c in check_cols:
                    continue
                if not any(b[0] <= c <= b[2] and b[1] <= r <= b[3] for b in boxes):
                    issues.append(f"{name}!{ref} 인쇄 영역({area.split('!')[-1]}) 밖")
    return issues


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "cells":
        cp = argparse.ArgumentParser()
        cp.add_argument("cmd")
        cp.add_argument("file")
        cp.add_argument("--form")
        ca = cp.parse_args()
        found = cells_check(ca.file, ca.form)
        print("\n".join(found) if found else "가려진 값·인쇄 영역 밖 값·조서번호·예시값 0건")
        refs = ref_list(ca.file, ca.form)
        if refs:
            print("Ref. 목록(번호가 칸 주제와 맞는지 확인): " + "; ".join(refs))
        sys.exit(1 if found else 0)
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", choices=["init", "ask", "confirm", "build"])
    ap.add_argument("out")
    ap.add_argument("--auditflow", default="auditflow")
    ap.add_argument("--company", default="")
    ap.add_argument("--year", default="")
    ap.add_argument("--standard", default="", choices=["", "KIFRS", "KGAAP", "small"])
    ap.add_argument("--factor")
    ap.add_argument("--value", choices=["yes", "no"])
    ap.add_argument("--by", default="")
    ap.add_argument("--all", action="store_true")
    ap.add_argument("--strict", action="store_true")
    ap.add_argument("--xlsx", action="store_true", help="엑셀 체크리스트 파일도 만든다")
    a = ap.parse_args()
    if a.cmd != "init" and not os.path.isdir(a.out):
        sys.exit(f"출력 폴더를 찾을 수 없습니다: {a.out}. `init`을 먼저 실행하세요.")
    a.auditflow = find_auditflow(a.out, a.auditflow, a.cmd)
    if a.cmd == "ask":
        print(ask_table(a.out, a.auditflow, a.all))
        return
    if a.cmd == "init":
        init(a.out, a.auditflow, a.company, a.year, a.standard)
    if a.cmd == "confirm":
        sp = os.path.join(a.auditflow, "general_forms.json")
        data = load_json(sp, None)
        item = data.setdefault("profile", {}).setdefault(a.factor, {})
        today = dt.date.today().isoformat()
        if a.value == "no":
            item.update(value=False, basis=f"사용자 확인: 포함 안 함({a.by} {today})".replace(" )", ")"))
        else:
            item["value"] = True
        item["confirmed_by"] = f"{a.by} {today}".strip()
        save_json(sp, data)
        if a.factor == "내부회계 감사 대상" and a.value == "yes":
            os.makedirs(os.path.join(a.out, FOLDERS["내부회계 감사"]), exist_ok=True)
    path, rows = build(a.out, a.auditflow, a.xlsx)
    opened = [x for x in rows if x["open"]]
    print(json.dumps({"file": path, "서식": len(rows),
                      "포함 확인 전": sorted({k for x in rows for k in x["ask"]}),
                      "확인 필요": [x["code"] for x in rows if x["check"]],
                      "열린 필수": [x["code"] for x in opened if x["class"] == "필수"]}, ensure_ascii=False))
    if a.strict and any(x["class"] == "필수" for x in opened):
        sys.exit(1)


if __name__ == "__main__":
    main()
