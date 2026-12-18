"""로컬 검산과 조서 점검.

사용:
  python3 check.py <입력.json> [--log auditflow/check_runs.jsonl]       숫자 검산
  python3 check.py workpaper <조서.xlsx> [<조서2.xlsx> ...] --note <작업노트.xlsx> [--card <카드 스킬 이름>] [--wp <조서번호>]
                                                                        [--auditflow <auditflow 폴더>] [--log auditflow/check_runs.jsonl]
                                                                        조서 점검(아래 "조서 점검")

입력 JSON:
  {"tool": "sum_to_ledger", "target_ref": "...", "source_ref": "...", "file_hash": "...",
   "lines": [...], "ledger_balance": ..., "rounded_items": 0}
  {"tool": "rollforward", ..., "prior_closing": ..., "current_opening": ...}
  {"tool": "tieout", ..., "workpaper_items": [{"key","amount"}], "source_items": [...], "rounded_items": 0}
  {"tool": "presentation", ..., "items": [{"name","source_amount","displayed"}], "totals": [...], "display_unit": "천원"}

값 자리에는 숫자 대신 파일 참조를 쓴다. 조서 쪽과 원천 쪽을 각각 그 파일에서 읽어야 검산 증거가 된다.
  {"file": "조서.xlsx", "sheet": "시트", "cell": "E40"}                         한 칸
  {"file": "조서.xlsx", "sheet": "시트", "range": "E15:E39"}                    값 목록(빈칸 제외)
  {"file": "원천.xlsx", "sheet": "시트", "keys": "B2:B90", "amounts": "F2:F90"}  항목 목록(tieout)
  예: {"tool": "sum_to_ledger", "lines": {"file": "4300.xlsx", "sheet": "Lead", "range": "E8:E20"},
       "ledger_balance": {"file": "정산표.xlsx", "sheet": "BS", "cell": "F15"}}
기록에는 읽은 파일 이름·해시(앞 16자)·참조 칸이 남는다. 값을 모두 직접 넣으면 경고하고 read_from_file=false로 남긴다.

커넥터로 검산해도 결과는 같은 형식으로 이 파일에 남긴다. 서버는 검산 기록을 저장하지 않는다.

조서 점검(전달하기 전에 돌린다. 문제가 하나라도 있으면 종료 코드 1, 경고는 0):
  조서
  1. 계산값: 수식 셀에 저장된 계산값이 있다. 없으면 recalc.py로 다시 계산해서 저장한다.
  2. 수식 오류(#REF! 등)와 자기 참조가 0건이다.
  3. 표지·목차·요약·체크리스트·검산로그·발견사항 시트가 없다.
  4. 쓰지 않는 표현(카드 ID, 모듈 단계 ID, 결정 번호, 추천, 확인 필요, Claude 초안, 예정 표현, 무변동 설명)이 없다.
     원천 시트(이름 끝 "(원천)")와 원천 시트 값을 그대로 받는 수식의 결과는 회사 원문이라 보지 않는다.
     "원천"이 들어 있는데 이름 끝이 "(원천)"이 아닌 시트는 경고.
  5. "검증" 머리글 열의 계산값에 FALSE가 없다.
  6. 시트 안 하이퍼링크가 없는 시트를 가리키지 않는다. location 없이 target "#..."으로 건 링크는 경고.
  7. 인쇄: A4, 너비 1쪽 맞춤, 바닥글, 인쇄 영역. 인쇄 영역이 검증 열을 포함하면 경고.
  8. "Ref." 뒤 일반조서 번호가 서식 목록에 없거나 자리표시(XX)·예시값이 남아 있으면 경고.
  9. "리뷰:"로 시작하는 셀 메모가 없다. "조치:"를 덧붙인 메모는 리뷰어 확인 전이라 경고.
  작업노트(--note, worknote.py가 만든 안건당 한 파일)
  10. "할 일"·"자료 요청"·"질의" 시트가 있다. 옛 형식("미결 목록")이면 경고하고 옛 규칙으로 본다.
  11. 할 일의 판단 확인·회신 후 줄 위치(시트!셀, 범위도 된다)가 조서에 있고 그 칸이 비어 있다.
      --wp를 주면 그 조서 묶음만 보고, 조서에 없는 시트는 문제다. --wp가 없으면 전달한 조서에 없는 시트는 건너뛴다.
  12. 할 일에 명백히 사소한 금액 미만 차이 줄이 없다.
  13. 할 일·질의 비고에 쓴 R-·Q- 번호가 자료 요청·질의에 있다.
  수행기록(--card, auditflow/engagement.json)
  14. 카드 필수 산출요소 ID가 engagement.json의 그 카드 항목에 모두 있다. 미수행·진행중이면 경고.
      모듈 단계 ID가 없으면 경고. --wp를 주면 wp가 그 조서인 항목만 본다.
      engagement.json이 없고 옛 작업노트에 "수행기록" 탭이 있으면 그 탭에서 찾는다.
출력에는 시트 이름, 셀 주소, ID만 쓴다. 회사·금액은 쓰지 않는다. openpyxl이 필요하다.
"""

import json
import os
import pathlib
import re
import sys

for _s in (sys.stdout, sys.stderr):  # Windows 콘솔에서 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")
import time
import uuid
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import checks  # noqa: E402


def _read_refs(spec: dict) -> tuple[dict, list]:
    """spec 안의 파일 참조를 값으로 바꾼다. 읽은 파일의 해시와 참조를 함께 돌려준다.

    참조 형식(값 자리에 쓴다):
      {"file": "조서.xlsx", "sheet": "시트", "cell": "E40"}            → 한 칸 값
      {"file": "조서.xlsx", "sheet": "시트", "range": "E15:E39"}       → 빈칸을 뺀 값 목록
      {"file": "원천.xlsx", "sheet": "시트", "keys": "B2:B90", "amounts": "F2:F90"} → [{"key", "amount"}]
    값은 계산값(data_only)으로 읽는다. 수식 칸에 계산값이 없으면 멈춘다(recalc.py로 다시 계산).
    """
    import hashlib
    books, sources = {}, {}

    def ws_of(ref):
        f = ref["file"]
        if f not in books:
            openpyxl = _load_xlsx()
            books[f] = (openpyxl.load_workbook(f, data_only=True), openpyxl.load_workbook(f))
            sources[f] = {"file": pathlib.Path(f).name,
                          "sha256": hashlib.sha256(pathlib.Path(f).read_bytes()).hexdigest()[:16], "refs": []}
        sources[f]["refs"].append(f"{ref['sheet']}!{ref.get('cell') or ref.get('range') or ref.get('amounts')}")
        vb, fb = books[f]
        if ref["sheet"] not in vb.sheetnames:
            sys.exit(f"없는 시트: {pathlib.Path(f).name} {ref['sheet']}")
        return vb[ref["sheet"]], fb[ref["sheet"]]

    def val(ws, fs, coord):
        v = ws[coord].value
        if v is None and isinstance(fs[coord].value, str) and fs[coord].value.startswith("="):
            sys.exit(f"계산값 없는 수식: {ws.title}!{coord}. recalc.py로 다시 계산한 뒤 돌린다")
        return v

    def cells(ws, fs, rng):
        return [val(ws, fs, c.coordinate) for row in ws[rng] for c in row]

    def walk(v):
        if isinstance(v, dict) and "file" in v and "sheet" in v:
            ws, fs = ws_of(v)
            if "cell" in v:
                return val(ws, fs, v["cell"])
            if "range" in v:
                return [x for x in cells(ws, fs, v["range"]) if x not in (None, "")]
            if "keys" in v and "amounts" in v:
                ks, am = cells(ws, fs, v["keys"]), cells(ws, fs, v["amounts"])
                if len(ks) != len(am):
                    sys.exit(f"keys와 amounts 칸 수가 다르다: {v['keys']} / {v['amounts']}")
                return [{"key": str(k).strip(), "amount": a} for k, a in zip(ks, am) if k not in (None, "")]
            sys.exit("파일 참조에는 cell, range, keys+amounts 중 하나가 있어야 한다")
        if isinstance(v, dict):
            return {k: walk(x) for k, x in v.items()}
        if isinstance(v, list):
            return [walk(x) for x in v]
        return v

    out = walk(spec)
    return out, list(sources.values())


def run(spec: dict):
    tool = spec["tool"]
    if tool == "sum_to_ledger":
        return checks.sum_to_ledger(spec["lines"], spec["ledger_balance"], int(spec.get("rounded_items", 0)))
    if tool == "rollforward":
        return checks.rollforward(spec["prior_closing"], spec["current_opening"])
    if tool == "tieout":
        return checks.tieout(spec["workpaper_items"], spec["source_items"], int(spec.get("rounded_items", 0)))
    if tool == "presentation":
        return checks.presentation(spec["items"], spec.get("totals", []), spec["display_unit"])
    raise ValueError(f"알 수 없는 도구: {tool}")


# ---------------------------------------------------------------------------
# 조서 점검

def _load_xlsx():
    try:
        import openpyxl  # noqa: F401
        return openpyxl
    except ImportError:  # pragma: no cover
        sys.exit("openpyxl이 필요합니다: pip install openpyxl")


_OTHER_SHEET = re.compile(r"(?:'[^']+'|[^\s=(),+\-*/&:!'\"]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?")
_CELL = re.compile(r"(?<![A-Z$])\$?([A-Z]{1,3})\$?(\d+)(?![\d(])")


def _uncached(path):
    n = 0
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                xml = z.read(name).decode("utf-8")
                for attrs, cell in re.findall(r"<c ([^>]*?)(?<!/)>(.*?)</c>", xml, re.S):
                    if "<f" not in cell:
                        continue
                    # Excel은 빈 문자열 결과를 <v/>로, 앞뒤 공백 문자열을 <v xml:space="preserve">로 저장한다.
                    v = re.search(r"<v(?:\s[^>]*)?(?:/>|>(.*?)</v>)", cell, re.S)
                    if v is None or (not v.group(1) and 't="str"' not in attrs):
                        n += 1
    return n


_GC = {}


def _gc():
    if "m" not in _GC:
        import general_checklist
        _GC["m"] = general_checklist
    return _GC["m"]


def _gc_codes():
    if "codes" not in _GC:
        _GC["codes"] = _gc().form_codes()
    return _GC["codes"]


def _link_sheet(link):
    loc = (link.location or link.target or "").lstrip("#")
    return loc.split("!")[0].strip("'") if "!" in loc else None


def scan_workpaper(path):
    openpyxl = _load_xlsx()
    probs, warns = [], []
    wf = openpyxl.load_workbook(path)
    wv = openpyxl.load_workbook(path, data_only=True)
    names = wf.sheetnames
    for name in names:
        if checks.banned_sheet(name):
            probs.append(f"두지 않는 시트: {name}")
    for name in names:
        if checks.misnamed_source_sheet(name):
            warns.append(f"원천 시트 이름은 끝에 '(원천)'을 붙인다(예: '시산표 (원천)'). 지금 이름은 표현 점검 대상이다: {name}")
    sources = {n for n in names if checks.source_sheet(n)}
    for ws in wf.worksheets:
        vs = wv[ws.title]
        is_source = checks.source_sheet(ws.title)
        check_cols = set()
        for row in ws.iter_rows(max_row=min(ws.max_row, 400)):
            for c in row:
                if isinstance(c.value, str) and c.value.strip() == "검증":
                    check_cols.add(c.column)
        for row in ws.iter_rows():
            for c in row:
                memo = c.comment.text if c.comment is not None else ""
                if memo and _REVIEW.match(memo):
                    if "조치:" in memo:
                        warns.append(f"리뷰 메모가 남아 있다(조치 후 리뷰어 확인 전): {ws.title}!{c.coordinate}")
                    else:
                        probs.append(f"리뷰 메모가 조치 전이다: {ws.title}!{c.coordinate}")
                v = c.value
                if v is None:
                    continue
                cached = vs[c.coordinate].value
                if isinstance(cached, str) and cached in checks.ERROR_VALUES:
                    probs.append(f"수식 오류 {cached}: {ws.title}!{c.coordinate}")
                if isinstance(v, str) and v.startswith("="):
                    local = _OTHER_SHEET.sub("", re.sub(r'"[^"]*"', "", v))
                    if c.coordinate in {f"{a}{b}" for a, b in _CELL.findall(local)}:
                        probs.append(f"자기 참조(순환): {ws.title}!{c.coordinate}")
                    if c.column in check_cols and cached is False:
                        probs.append(f"검증 FALSE: {ws.title}!{c.coordinate}")
                    text = cached if isinstance(cached, str) else None
                    refs = {m.split("!")[0].strip("'") for m in _OTHER_SHEET.findall(v)}
                    if refs and refs <= sources:
                        # 원천 시트 값을 그대로 보여 주는 수식: 회사 원문이라 수식 안 문구만 본다.
                        text = " ".join(re.findall(r'"([^"]*)"', v))
                else:
                    text = v if isinstance(v, str) else None
                for b in ([] if is_source else checks.banned_expressions(text or "")):
                    probs.append(f"쓰지 않는 표현({b}): {ws.title}!{c.coordinate}")
                for b in ([] if is_source else _gc().ref_issues(text or "", _gc_codes(), explicit_only=True)):
                    warns.append(f"{b}: {ws.title}!{c.coordinate}")
                if c.hyperlink is not None:
                    t = _link_sheet(c.hyperlink)
                    if not c.hyperlink.location and (c.hyperlink.target or "").startswith("#"):
                        warns.append(f"시트 링크는 location으로 건다(target '#...'은 재계산 뒤 외부 링크가 될 수 있다): {ws.title}!{c.coordinate}")
                    if t is not None and t not in names:
                        probs.append(f"없는 시트로 가는 링크: {ws.title}!{c.coordinate}")
        ps = ws.page_setup
        if str(ps.paperSize) != str(ws.PAPERSIZE_A4):
            probs.append(f"용지가 A4가 아니다: {ws.title}")
        fit = ws.sheet_properties.pageSetUpPr
        # Excel은 기본값 fitToWidth=1을 저장하지 않는다. 값이 없으면 1로 본다.
        if not (fit is not None and fit.fitToPage and ps.fitToWidth in (None, 1, "1")):
            probs.append(f"너비 1쪽 맞춤이 없다: {ws.title}")
        if not ws.oddFooter.left.text and not ws.oddFooter.right.text:
            probs.append(f"바닥글이 없다: {ws.title}")
        area = ws.print_area
        if not area:
            probs.append(f"인쇄 영역이 없다: {ws.title}")
        elif check_cols:
            from openpyxl.utils.cell import range_boundaries
            last = max(range_boundaries(a.split("!")[-1].replace("$", ""))[2] for a in str(area).split(","))
            if any(col <= last for col in check_cols):
                warns.append(f"인쇄 영역에 검증 열이 들어 있다: {ws.title}")
    # 문장 속 숫자와 주석 표시: 계산값이 있는 셀 숫자와 대조한다(결정 264).
    mm_set, pct_set = checks.number_index(
        c.value for ws in wv.worksheets for row in ws.iter_rows() for c in row)
    for ws in wf.worksheets:
        if checks.source_sheet(ws.title):
            continue
        texts = [(c.coordinate, c.value) for row in ws.iter_rows() for c in row
                 if isinstance(c.value, str) and not c.value.startswith("=")]
        marks, notes = checks.note_marks(texts)
        for m in sorted(marks - notes, key=int):
            probs.append(f"주석 표시 (*{m})의 주석 문장이 없다: {ws.title}")
        for m in sorted(notes - marks, key=int):
            warns.append(f"주석 문장 (*{m})을 가리키는 표시가 없다: {ws.title}")
        for coord, t in texts:
            for x in checks.number_mismatches(t, mm_set, pct_set):
                warns.append(f"문장 속 숫자가 조서 셀 값에 없다({x}): {ws.title}!{coord}")
    _check_sources(path, wf, wv, probs, warns)
    n = _uncached(path)
    if n:
        probs.append(f"계산값 없는 수식 {n}개: 다시 계산해서 저장")
    return probs, warns, {ws.title: ws for ws in wf.worksheets}


def _check_sources(path, wf, wv, probs, warns):
    """source_sheet.py로 넣은 원천 시트를 받은 파일과 비교한다: 수식 수, 상수 값."""
    from source_sheet import parse_provenance
    openpyxl = _load_xlsx()
    base = os.path.dirname(os.path.abspath(path))
    cache = {}
    for ws in wf.worksheets:
        if not checks.source_sheet(ws.title):
            continue
        prov, conv = None, set()
        for c in ws[1]:
            prov = parse_provenance(c.value)
            if prov:
                below = ws.cell(row=2, column=c.column).value
                if isinstance(below, str) and ":" in below:
                    conv = {x.strip() for x in below.split(":", 1)[1].split(",") if x.strip()}
                break
        if not prov:
            head = " ".join(str(c.value) for row in ws.iter_rows(max_row=3) for c in row if isinstance(c.value, str))
            if re.search(r"\.xls[xm]?\b", head):
                warns.append(f"엑셀 자료를 source_sheet.py로 넣지 않아 수식·값 보존을 확인할 수 없다: {ws.title}")
            continue
        src = os.path.normpath(os.path.join(base, prov.get("경로", "")))
        if not os.path.exists(src):
            warns.append(f"원천 시트의 받은 파일을 찾지 못해 원본 비교를 하지 않았다({prov.get('파일')}): {ws.title}")
            continue
        if src not in cache:
            cache[src] = openpyxl.load_workbook(src)
        sheet = prov.get("시트")
        if sheet not in cache[src].sheetnames:
            warns.append(f"받은 파일에 원본 시트 '{sheet}'가 없다: {ws.title}")
            continue
        o = cache[src][sheet]
        n_orig = n_now = 0
        changed = []
        for row in o.iter_rows():
            for oc in row:
                ov = oc.value
                if ov is None:
                    continue
                cv = ws[oc.coordinate].value
                if isinstance(ov, str) and ov.startswith("="):
                    n_orig += 1
                    if isinstance(cv, str) and cv.startswith("="):
                        n_now += 1
                elif oc.coordinate not in conv and cv != ov:
                    changed.append(oc.coordinate)
        if n_now + len(conv) < n_orig:
            probs.append(f"원천 수식 손실: 원본 {n_orig}개, 조서 {n_now}개, 값으로 바꾼 셀 {len(conv)}개: {ws.title}")
        if changed:
            probs.append(f"원천 값 변경 {len(changed)}셀(예: {', '.join(changed[:5])}): {ws.title}")


def _tab(wb, name):
    for ws in wb.worksheets:
        if ws.title.replace(" ", "") == name.replace(" ", ""):
            return ws
    return None


def _rows(ws, wp):
    head, out = None, []
    for row in ws.iter_rows(values_only=True):
        if head is None:
            if any(isinstance(v, str) and "조서번호" in v for v in row):
                head = [str(v).strip() if v is not None else "" for v in row]
            continue
        rec = dict(zip(head, row))
        if wp and str(rec.get("조서번호") or "").strip() not in ("", wp):
            continue
        if any(v is not None for v in row):
            out.append(rec)
    return head, out


def _col(head, *keys):
    for h in head or []:
        if any(k in h for k in keys):
            return h
    return None


_REVIEW = re.compile(r"^\s*리뷰\s*:")
_NO = re.compile(r"\b([RQ])-(\d{3})\b")


def _empty_check(sheets, loc, label, strict):
    """위치 칸이 조서에 있고 비어 있는지 본다."""
    ref = checks.parse_cell_range(loc)
    if ref is None:
        return [], [f"{label}: 위치(시트!셀)를 읽지 못했다"]
    sh, cell = ref
    ws = sheets.get(sh)
    if ws is None:
        return ([f"{label}: 조서에 없는 시트 '{sh}'"] if strict else []), []
    cells = [c for row in ws[cell] for c in row] if ":" in cell else [ws[cell]]
    full = [c.coordinate for c in cells if c.value not in (None, "")]
    if full:
        where = f"{sh}!{full[0]}" + (f" 외 {len(full) - 1}칸" if len(full) > 1 else "")
        return [f"{label}: {where}이 비어 있지 않다(끝나지 않은 칸은 비워 둔다)"], []
    return [], []


def scan_note(note, sheets, wp):
    openpyxl = _load_xlsx()
    wb = openpyxl.load_workbook(note, data_only=True)
    todo, reqs, qs = _tab(wb, "할 일"), _tab(wb, "자료 요청"), _tab(wb, "질의")
    if todo is None and _tab(wb, "미결 목록") is not None:
        p, w = _scan_note_old(wb, sheets, wp)
        return p, ["옛 형식 작업노트(미결 목록). worknote.py build로 새 형식을 만든다"] + w
    probs, warns = [], []
    for name, t in (("할 일", todo), ("자료 요청", reqs), ("질의", qs)):
        if t is None:
            probs.append(f"작업노트에 '{name}' 시트가 없다")
    nos = set()
    for t in (reqs, qs):
        if t is not None:
            nos |= {str(r[0]).strip() for r in t.iter_rows(min_row=5, values_only=True) if r and r[0]}
    if todo is not None:
        cur = "공통"
        for i, row in enumerate(todo.iter_rows(min_row=5, values_only=True), 5):
            row = list(row) + [None] * 5
            kind, text, loc, _, h_wp = row[:5]
            if h_wp:
                cur = str(h_wp).strip()
            if not text or kind is None:
                continue
            if wp and cur != wp:
                continue
            label = f"할 일 {i}행"
            if checks.is_trivial_row(f"{kind} {text}"):
                probs.append(f"{label}: 명백히 사소한 금액 미만 차이는 올리지 않는다")
            for m in _NO.finditer(str(text)):
                if m.group(0) not in nos:
                    probs.append(f"{label}: {m.group(0)}가 자료 요청·질의에 없다")
            if kind in ("판단 확인", "회신 후") and loc and "!" in str(loc):
                p, w = _empty_check(sheets, str(loc), label, strict=bool(wp))
                probs += p
                warns += w
    if qs is not None:
        for i, row in enumerate(qs.iter_rows(min_row=5, values_only=True), 5):
            for m in _NO.finditer(" ".join(str(v) for v in (row or ())[4:5] if v)):
                if m.group(0) not in nos:
                    probs.append(f"질의 {i}행 비고: {m.group(0)}가 자료 요청에 없다")
    return probs, warns


def _scan_note_old(wb, sheets, wp):
    probs, warns = [], []
    open_tab = _tab(wb, "미결 목록")
    head, rows = _rows(open_tab, wp)
    if head is None:
        probs.append("미결 목록에 조서번호 머리글이 없다")
    loc = _col(head, "시트·셀", "셀", "위치")
    for i, r in enumerate(rows, 1):
        txt = " ".join(str(v) for v in r.values() if v is not None)
        if checks.is_trivial_row(txt):
            probs.append(f"미결 목록 {i}행: 명백히 사소한 금액 미만 차이는 올리지 않는다")
        status = str(r.get(_col(head, "상태") or "", "") or "")
        if loc is None or status in ("완료", "종결"):
            continue
        p, w = _empty_check(sheets, str(r.get(loc) or ""), f"미결 목록 {i}행", strict=True)
        probs += p
        warns += w
    return probs, warns


def scan_trail(card, af_dir, note, wp):
    """카드 필수 산출요소 ID가 수행기록(engagement.json)에 있는지 본다."""
    probs, warns = [], []
    ids, mods = checks.card_spec(pathlib.Path(card).read_text(encoding="utf-8"))
    name = pathlib.Path(card).parent.name if pathlib.Path(card).name == "SKILL.md" else pathlib.Path(card).stem
    eng_path = os.path.join(af_dir, "engagement.json") if af_dir else ""
    if eng_path and os.path.exists(eng_path):
        with open(eng_path, encoding="utf-8") as f:
            eng = json.load(f)
        items = [i for t in eng.get("threads", []) if t.get("card") in (name, None) or not name
                 for i in t.get("items", []) if not wp or (i.get("wp") or t.get("wp")) in (None, wp)]
        text = "\n".join(i.get("item_code", "") for i in items)
        open_ = [i["item_code"] for i in items if i.get("status") in ("미수행", "진행중")]
        if open_:
            warns.append(f"수행기록에 끝나지 않은 항목 {len(open_)}개: {', '.join(open_[:10])}")
        src = "수행기록(engagement.json)"
    elif note:
        openpyxl = _load_xlsx()
        rec = _tab(openpyxl.load_workbook(note, data_only=True), "수행기록")
        if rec is None:
            return [f"수행기록이 없다: {eng_path or 'auditflow/engagement.json'}"], []
        _, rows = _rows(rec, wp)
        text = "\n".join(" ".join(str(v) for v in r.values() if v is not None) for r in rows)
        src = "작업노트 수행기록 탭(옛 형식)"
    else:
        return [f"수행기록이 없다: {eng_path or 'auditflow/engagement.json'}"], []
    miss = checks.missing_ids(ids, text)
    if miss:
        probs.append(f"{src}에 카드 ID 없음 {len(miss)}개: {', '.join(miss)}")
    mm = checks.missing_modules(mods, text)
    if mm:
        warns.append(f"{src}에 모듈 단계 ID 없음: {', '.join(mm)}")
    return probs, warns


def _card_path(arg):
    p = pathlib.Path(arg)
    if p.exists():
        return p
    here = pathlib.Path(__file__).resolve().parent
    for cand in (here.parent.parent / arg / "SKILL.md", here.parent.parent / f"{arg}.md"):
        if cand.exists():
            return cand
    sys.exit(f"카드를 찾지 못했습니다: {arg}")


def workpaper(argv):
    def opt(k):
        if k in argv:
            i = argv.index(k)
            v = argv[i + 1]
            del argv[i:i + 2]
            return v
        return None
    note, card, wp, log, af = opt("--note"), opt("--card"), opt("--wp"), opt("--log"), opt("--auditflow")
    unknown = [a for a in argv if a.startswith("--")]
    if unknown:
        sys.exit(f"모르는 옵션: {', '.join(unknown)} (workpaper는 --note, --card, --wp, --auditflow, --log를 받는다)")
    if card and not af:
        for cand in ([os.path.join(os.path.dirname(os.path.abspath(note)), "auditflow")] if note else []) + ["auditflow"]:
            if os.path.isdir(cand):
                af = cand
                break
    files = argv
    if not files:
        sys.exit(__doc__)
    probs, warns, sheets = [], [], {}
    for f in files:
        p, w, s = scan_workpaper(f)
        probs += [f"{pathlib.Path(f).name}: {x}" for x in p]
        warns += [f"{pathlib.Path(f).name}: {x}" for x in w]
        sheets.update(s)
    if note:
        p, w = scan_note(note, sheets, wp)
        probs += p
        warns += w
    if card:
        p, w = scan_trail(_card_path(card), af, note, wp)
        probs += p
        warns += w
    print(f"조서 {len(files)}개" + (f", 작업노트 {pathlib.Path(note).name}" if note else ""))
    for x in probs:
        print("- " + x)
    for x in warns:
        print("- 경고: " + x)
    print(f"조서 점검 결과: 문제 {len(probs)}건, 경고 {len(warns)}건")
    if log:
        rec = {"run_id": f"run_{uuid.uuid4().hex[:12]}", "tool": "workpaper",
               "target_ref": ", ".join(pathlib.Path(f).name for f in files),
               "source_ref": pathlib.Path(note).name if note else "", "run_at": time.time(),
               "result": "FAIL" if probs else "PASS", "problems": len(probs), "warnings": len(warns)}
        os.makedirs(os.path.dirname(log) or ".", exist_ok=True)
        with open(log, "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    return 1 if probs else 0


def main(argv):
    if argv and argv[0] == "workpaper":
        return workpaper(list(argv[1:]))
    if not argv:
        print(__doc__)
        return 2
    with open(argv[0], encoding="utf-8") as f:
        spec = json.load(f)
    log = argv[argv.index("--log") + 1] if "--log" in argv else None
    spec, sources = _read_refs(spec)
    res = run(spec).as_dict()
    rec = {"run_id": f"run_{uuid.uuid4().hex[:12]}", "tool": spec["tool"], "target_ref": spec.get("target_ref", ""),
           "source_ref": spec.get("source_ref", ""), "file_hash": spec.get("file_hash"), "run_at": time.time(),
           "read_from_file": bool(sources), "sources": sources, **res}
    if not sources:
        print("경고: 검산에 사용한 값이 모두 직접 입력되었습니다. 조서 또는 원천 자료에서 값을 읽으려면 값 대신 파일 참조를 지정하세요(맨 위 설명).",
              file=sys.stderr)
    if log:
        os.makedirs(os.path.dirname(log) or ".", exist_ok=True)
        with open(log, "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    print(json.dumps(rec, ensure_ascii=False, indent=2))
    return 0 if res["result"] != checks.FAIL else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
