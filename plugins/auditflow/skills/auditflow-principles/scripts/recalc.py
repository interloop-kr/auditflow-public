"""조서 수식을 다시 계산해 계산값을 파일에 남긴다.

사용:
  python3 recalc.py <조서.xlsx> [<조서2.xlsx> ...] [--with excel|libreoffice]

openpyxl은 수식을 계산하지 않는다. 저장한 조서에는 계산값이 없으므로 전달하기 전에 이 스크립트로 다시 계산한다.
쓰는 프로그램(먼저 찾은 것):
  1. Excel: Windows는 PowerShell COM, macOS는 osascript. 외부 연결은 갱신하지 않는다.
  2. LibreOffice(soffice): 임시 사용자 프로필로 "불러올 때 항상 다시 계산"을 켜고 xlsx로 다시 저장한다.
     LibreOffice로 저장하면 일부 서식(조건부 서식, 데이터 유효성, 셀 메모 모양)이 바뀔 수 있어 Excel이 있으면 Excel을 쓴다.
끝나면 파일마다 남은 계산값 없는 수식 개수를 적는다. 0이 아니면 종료 코드 1.
"""

import os
import pathlib
import platform
import shutil
import subprocess
import sys

for _s in (sys.stdout, sys.stderr):  # Windows 콘솔에서 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from check import _uncached  # noqa: E402

PS = r"""
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AskToUpdateLinks = $false
try {
  foreach ($p in $args) {
    $wb = $xl.Workbooks.Open($p, 0, $false)
    $xl.CalculateFull()
    $wb.Save()
    $wb.Close($false)
  }
} finally {
  $xl.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
"""

OSA = """
on run argv
  tell application "Microsoft Excel"
    set display alerts to false
    repeat with p in argv
      open (POSIX file (p as text)) update links do not update links
      set wb to active workbook
      calculate full
      save wb
      close wb saving no
    end repeat
  end tell
end run
"""

XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""


def _excel_windows(paths):
    exe = shutil.which("powershell") or shutil.which("pwsh")
    if platform.system() != "Windows" or not exe:
        return False
    paths = [os.path.abspath(p) for p in paths]  # Excel은 상대 경로를 자기 기본 폴더 기준으로 찾는다
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8-sig") as f:
        f.write(PS)
    try:
        r = subprocess.run([exe, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", f.name, *paths],
                           capture_output=True, text=True)
    finally:
        os.unlink(f.name)
    if r.returncode != 0:
        print("Excel(COM)로 다시 계산하지 못했습니다: " + (r.stderr or r.stdout).strip()[-300:])
        return False
    return True


def _excel_mac(paths):
    if platform.system() != "Darwin" or not shutil.which("osascript"):
        return False
    if not os.path.isdir("/Applications/Microsoft Excel.app"):
        return False
    r = subprocess.run(["osascript", "-e", OSA, *paths], capture_output=True, text=True)
    if r.returncode != 0:
        print("Excel(osascript)로 다시 계산하지 못했습니다: " + r.stderr.strip()[-300:])
        return False
    return True


def _soffice():
    for name in ("soffice", "libreoffice"):
        if shutil.which(name):
            return shutil.which(name)
    for p in ("/Applications/LibreOffice.app/Contents/MacOS/soffice",
              r"C:\Program Files\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


def _libreoffice(paths):
    exe = _soffice()
    if not exe:
        return False
    prof = tempfile.mkdtemp(prefix="af_lo_")
    out = tempfile.mkdtemp(prefix="af_out_")
    try:
        user = pathlib.Path(prof, "user")
        user.mkdir(parents=True)
        (user / "registrymodifications.xcu").write_text(XCU, encoding="utf-8")
        r = subprocess.run([exe, f"-env:UserInstallation={pathlib.Path(prof).as_uri()}", "--headless",
                            "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", out, *paths],
                           capture_output=True, text=True, timeout=600)
        ok = True
        for p in paths:
            q = pathlib.Path(out, pathlib.Path(p).stem + ".xlsx")
            if not q.exists():
                print(f"LibreOffice가 결과 파일을 만들지 못했습니다: {pathlib.Path(p).name} {r.stderr.strip()[-200:]}")
                ok = False
                continue
            shutil.copyfile(q, p)
        return ok
    finally:
        shutil.rmtree(prof, ignore_errors=True)
        shutil.rmtree(out, ignore_errors=True)


def main(argv):
    use = None
    if "--with" in argv:
        i = argv.index("--with")
        use = argv[i + 1]
        del argv[i:i + 2]
    paths = [str(pathlib.Path(p).resolve()) for p in argv]
    if not paths:
        print(__doc__)
        return 2
    missing = [p for p in paths if not os.path.exists(p)]
    if missing:
        print("파일이 없습니다: " + ", ".join(missing))
        return 2
    tries = {"excel": [_excel_windows, _excel_mac], "libreoffice": [_libreoffice]}.get(
        use, [_excel_windows, _excel_mac, _libreoffice])
    done = None
    for fn in tries:
        if fn(paths):
            done = fn
            break
    if done is None:
        print("다시 계산할 프로그램을 찾지 못했습니다. Excel이나 LibreOffice로 파일을 열어 저장해 주세요.")
        return 1
    how = "LibreOffice" if done is _libreoffice else "Excel"
    bad = 0
    for p in paths:
        n = _uncached(p)
        bad += n
        print(f"{pathlib.Path(p).name}: {how}로 다시 계산, 계산값 없는 수식 {n}개")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
