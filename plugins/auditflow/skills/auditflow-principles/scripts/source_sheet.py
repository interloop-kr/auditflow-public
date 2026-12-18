"""회사가 준 엑셀 시트를 조서에 원천 시트로 통째로 넣는다.

사용:
  python3 source_sheet.py insert <조서.xlsx> <받은자료.xlsx> --sheet <시트> [--sheet <시트2> ...]
                          [--as <새 이름>] [--received YYYY-MM-DD] [--with excel|openpyxl]

- 수식, 병합, 서식, 열 너비, 숨김 행을 그대로 둔다. 값으로 바꾸지 않고 행·열을 다시 짜지 않는다.
- 여러 시트를 한 번에 넣으면 그 시트끼리의 참조는 수식으로 남는다. 원본 수식이 넣지 않은
  다른 시트나 다른 파일을 참조하면 그 셀만 계산값으로 바꾸고 셀 목록을 출처 칸 아래에 적는다.
- 시트 이름은 "<원래 이름>(원천)"이다(31자를 넘으면 앞을 줄인다). --as는 시트를 하나 넣을 때만 쓴다.
- 출처 칸: 원본 사용 범위 오른쪽으로 두 열 띄운 1행. "원천: 파일 … / 시트 … / 경로 … / 받은 날 … / SHA256 …".
  check.py workpaper가 이 칸을 읽어 원본과 수식 수·값을 비교한다.
- 인쇄 설정: A4, 너비 1쪽, 바닥글, 인쇄 영역(원본 사용 범위. 출처 칸은 밖).
- Excel이 있으면(Windows PowerShell COM) Excel로 복사한다. 없으면 openpyxl로 값·수식·스타일·병합·
  열 너비·행 높이를 복사한다(조건부 서식·데이터 유효성·그림은 옮기지 않는다).
끝나면 시트마다 원본 수식 수, 넣은 수식 수, 값으로 바꾼 셀 수를 찍는다.
"""

import argparse
import copy
import datetime as dt
import hashlib
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

MARK = "원천:"
SUFFIX = "(원천)"


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def target_name(orig, existing, alias=None):
    base = alias or orig
    if not base.endswith(SUFFIX):
        base = base[: 31 - len(SUFFIX)] + SUFFIX
    name, i = base, 2
    while name in existing:
        tail = f"{i}{SUFFIX}"
        name = base[: 31 - len(tail)].removesuffix(SUFFIX) + tail
        i += 1
    return name


def provenance(src, sheet, wp, received):
    rel = os.path.relpath(os.path.abspath(src), os.path.dirname(os.path.abspath(wp)))
    return (f"{MARK} 파일 {os.path.basename(src)} / 시트 {sheet} / 경로 {rel} / "
            f"받은 날 {received} / SHA256 {sha256(src)[:16]}")


def parse_provenance(text):
    """check.py가 쓴다. 출처 칸 문자열 → dict."""
    if not isinstance(text, str) or not text.startswith(MARK):
        return None
    out = {}
    for part in text[len(MARK):].split(" / "):
        k, _, v = part.strip().partition(" ")
        out[k] = v
    return out


# ---------------- Excel(COM) ----------------
PS = r"""
param([string]$cfg)
$ErrorActionPreference = 'Stop'
$c = Get-Content -Raw -Encoding UTF8 $cfg | ConvertFrom-Json
function L($m) { Add-Content -Encoding UTF8 -Path ($cfg + '.log') -Value ((Get-Date -Format 'HH:mm:ss') + ' ' + $m) }
L 'start'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AskToUpdateLinks = $false
$res = @()
try {
  $dst = $xl.Workbooks.Open($c.wp, 0, $false)
  $src = $xl.Workbooks.Open($c.src, 0, $true)
  L 'opened'
  $srcName = $src.Name; $srcFull = $src.FullName
  $names = @($c.sheets)
  # 여러 시트를 한 번에 복사해야 시트끼리의 참조가 이 조서 안 참조로 남는다
  $src.Activate()
  $first = $true
  foreach ($n in $names) { $src.Worksheets.Item($n).Select($first); $first = $false }
  $last = $dst.Worksheets.Item($dst.Worksheets.Count)
  $before = $dst.Worksheets.Count
  $xl.ActiveWindow.SelectedSheets.Copy([Type]::Missing, $last)
  $copied = @()
  for ($k = 1; $k -le $names.Count; $k++) { $copied += $dst.Worksheets.Item($before + $k) }
  $src.Close($false)
  L 'copied'
  # 넣지 않은 시트나 다른 파일을 가리키는 수식은 계산값으로 바꾼다
  $info = @{}
  foreach ($ws in $copied) {
    $ext = @(); $n = 0
    $ur = $ws.UsedRange
    $r0 = $ur.Row; $c0 = $ur.Column; $nr = $ur.Rows.Count; $nc = $ur.Columns.Count
    $fa = $ur.Formula
    if ($nr -eq 1 -and $nc -eq 1) { $tmp = New-Object 'object[,]' 1,1; $tmp[0,0] = $fa; $fa = $tmp; $lb = 0 } else { $lb = 1 }
    for ($i = 0; $i -lt $nr; $i++) { for ($j = 0; $j -lt $nc; $j++) {
      $f = $fa[($i + $lb), ($j + $lb)]
      if (-not ($f -is [string]) -or -not $f.StartsWith('=')) { continue }
      $keep = $true
      foreach ($m in [regex]::Matches($f, "'?(?:[^'!\[]*\[([^\]]+)\])([^'!]+)'?!")) {
        if ($m.Groups[1].Value -ne $srcName -or -not ($names -contains $m.Groups[2].Value)) { $keep = $false }
      }
      if ($keep) { $n++ } else {
        $cell = $ws.Cells.Item($r0 + $i, $c0 + $j)
        $ext += $cell.Address($false, $false); $v = $cell.Value2
        try { $cell.Value2 = $v } catch { $cell.Value2 = [string]$cell.Text }
      }
    } }
    $info[$ws.Name] = @($n, $ext, $ur.Address($false, $false))
  }
  L 'scanned'
  # 같이 복사된 이름 중 다른 파일이나 #REF를 가리키는 것은 지운다(회사 PC·네트워크 경로가 남아 저장이 멈출 수 있다)
  $dropped = 0
  foreach ($nm in @($dst.Names)) { try { if ($nm.RefersTo -match '\[|#REF') { $nm.Delete(); $dropped++ } } catch {} }
  L ('names dropped ' + $dropped)
  $links = $dst.LinkSources(1)
  if ($links) { foreach ($l in $links) { L ('break ' + $l); $dst.BreakLink($l, 1) } }
  L 'links done'
  # Excel은 원본 탭 순서대로 복사하므로 이름으로 짝을 맞춘다
  $map = @{}; for ($i = 0; $i -lt $names.Count; $i++) { $map[$names[$i]] = $c.targets[$i] }
  foreach ($ws in $copied) {
    $old = $ws.Name; $ws.Name = $map[$old]
    $v = $info[$old]
    $res += [pscustomobject]@{ orig = $old; sheet = $ws.Name; formulas = $v[0]; external = @($v[1]); used = $v[2] }
    $ps = $ws.PageSetup
    $ps.PaperSize = 9; $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = $false
    $ps.LeftFooter = '&F / &A'; $ps.RightFooter = '&P / &N'
  }
  L 'renamed'
  $dst.Save(); $dst.Close($false)
  L 'saved'
} finally { $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
ConvertTo-Json -InputObject $res -Depth 4 | Set-Content -Encoding UTF8 $c.out
"""


def have_excel():
    return platform.system() == "Windows" and shutil.which("powershell")


def insert_excel(wp, src, sheets, targets):
    tmp = tempfile.mkdtemp()
    ps1, cfg, out = (os.path.join(tmp, n) for n in ("c.ps1", "c.json", "o.json"))
    open(ps1, "w", encoding="utf-8-sig").write(PS)
    json.dump({"wp": os.path.abspath(wp), "src": os.path.abspath(src), "sheets": sheets,
               "targets": targets, "out": out}, open(cfg, "w", encoding="utf-8"), ensure_ascii=False)
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1, cfg],
                       capture_output=True, text=True, timeout=600)
    if r.returncode != 0:
        log = open(cfg + ".log", encoding="utf-8-sig").read() if os.path.exists(cfg + ".log") else ""
        raise RuntimeError((r.stderr or r.stdout) + "\n" + log)
    res = json.load(open(out, encoding="utf-8-sig"))
    res = res if isinstance(res, list) else [res]
    by = {r["orig"]: r for r in res}
    return [by[s] for s in sheets]


# ---------------- openpyxl ----------------
_REF = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_\.가-힣]+))!")


def insert_openpyxl(wp, src, sheets, targets):
    import openpyxl
    sf = openpyxl.load_workbook(src)
    sv = openpyxl.load_workbook(src, data_only=True)
    wb = openpyxl.load_workbook(wp)
    rename = dict(zip(sheets, targets))
    res = []
    for s, t in zip(sheets, targets):
        a, av = sf[s], sv[s]
        b = wb.create_sheet(t)
        n, ext = 0, []
        for row in a.iter_rows():
            for c in row:
                if c.value is None and not c.has_style:
                    continue
                d = b.cell(row=c.row, column=c.column)
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    refs = {m[0] or m[1] for m in _REF.findall(v)}
                    if "[" in v or any(r not in rename for r in refs):
                        v = av[c.coordinate].value
                        ext.append(c.coordinate)
                    else:
                        for o, nn in rename.items():
                            v = v.replace(f"'{o}'!", f"'{nn}'!").replace(f"{o}!", f"'{nn}'!")
                        n += 1
                d.value = v
                if c.has_style:
                    d._style = copy.copy(c._style)
        for m in a.merged_cells.ranges:
            b.merge_cells(str(m))
        for k, dim in a.column_dimensions.items():
            b.column_dimensions[k].width = dim.width
            b.column_dimensions[k].hidden = dim.hidden
        for k, dim in a.row_dimensions.items():
            b.row_dimensions[k].height = dim.height
            b.row_dimensions[k].hidden = dim.hidden
        b.freeze_panes = a.freeze_panes
        ps = b.page_setup
        ps.paperSize = b.PAPERSIZE_A4
        b.sheet_properties.pageSetUpPr.fitToPage = True
        ps.fitToWidth, ps.fitToHeight = 1, 0
        b.oddFooter.left.text, b.oddFooter.right.text = "&F / &A", "&P / &N"
        res.append({"sheet": t, "formulas": n, "external": ext, "used": a.dimensions})
    wb.save(wp)
    return res


def finish(wp, src, sheets, res, received, keep=()):
    """출처 칸, 값으로 바꾼 셀 목록, 인쇄 영역을 쓰고 딸려 온 이름·외부 링크를 지운다(openpyxl)."""
    import openpyxl
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.cell import range_boundaries
    wb = openpyxl.load_workbook(wp)
    for s, r in zip(sheets, res):
        ws = wb[r["sheet"]]
        _, _, max_c, _ = range_boundaries(r["used"])
        col = max_c + 2
        ws.cell(row=1, column=col, value=provenance(src, s, wp, received))
        ext = r.get("external") or []
        if ext:
            ws.cell(row=2, column=col, value=f"값으로 바꾼 셀(다른 파일·넣지 않은 시트 참조) {len(ext)}개: " + ", ".join(ext[:200]))
        ws.print_area = f"A1:{get_column_letter(max_c)}{ws.max_row}"
    _clean_names(wb, keep)
    wb.save(wp)


def _clean_names(wb, keep):
    """복사하면서 딸려 온 받은 파일의 이름 정의와 외부 링크를 지운다.

    조서에 원래 있던 이름(keep)과 수식이 실제로 쓰는 내부 이름만 남긴다. 받은 파일의 오래된 이름
    (외부 파일·#N/A·배열 상수)과 외부 링크 부분을 openpyxl로 다시 쓰면 Excel이 파일을 열지 못하고,
    이름 정의에 담긴 개인 정보(작성자, 메일 주소 등)가 조서로 옮겨진다.
    """
    used = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    used.update(re.findall(r"[A-Za-z_\\][\w.]*", c.value))
    for k in list(wb.defined_names):
        v = wb.defined_names[k].attr_text or ""
        if k in keep or k.startswith("_xlnm."):
            continue
        if k not in used or re.search(r"\[|#N/A|#REF|^\{|^\"", v):
            del wb.defined_names[k]
    wb._external_links = []


def count_formulas(path, sheet):
    import openpyxl
    ws = openpyxl.load_workbook(path)[sheet]
    return sum(1 for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))


def main(argv):
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", choices=["insert"])
    ap.add_argument("workpaper")
    ap.add_argument("source")
    ap.add_argument("--sheet", action="append", required=True)
    ap.add_argument("--as", dest="alias")
    ap.add_argument("--received", default=None)
    ap.add_argument("--with", dest="engine", choices=["excel", "openpyxl"], default=None)
    a = ap.parse_args(argv)
    if a.alias and len(a.sheet) > 1:
        sys.exit("--as는 시트를 하나 넣을 때만 쓴다")
    import openpyxl
    _wb = openpyxl.load_workbook(a.workpaper, read_only=True)
    existing = set(_wb.sheetnames)
    keep = set(_wb.defined_names)
    _wb.close()  # 파일 핸들을 닫아야 Excel이 저장할 수 있다
    targets = []
    for s in a.sheet:
        t = target_name(s, existing | set(targets), a.alias)
        targets.append(t)
    received = a.received or dt.date.fromtimestamp(os.path.getmtime(a.source)).isoformat()
    engine = a.engine or ("excel" if have_excel() else "openpyxl")
    res = insert_excel(a.workpaper, a.source, a.sheet, targets) if engine == "excel" \
        else insert_openpyxl(a.workpaper, a.source, a.sheet, targets)
    finish(a.workpaper, a.source, a.sheet, res, received, keep)
    for s, r in zip(a.sheet, res):
        orig = count_formulas(a.source, s)
        print(f"{s} → {r['sheet']}: 원본 수식 {orig}, 넣은 수식 {r['formulas']}, "
              f"값으로 바꾼 셀 {len(r.get('external') or [])} ({engine})")


if __name__ == "__main__":
    main(sys.argv[1:])
