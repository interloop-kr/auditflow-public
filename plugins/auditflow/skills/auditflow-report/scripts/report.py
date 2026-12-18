"""조서 서식 마무리. 인쇄 설정과 검증 열 서식을 걸고(apply), 눈금 기호 그림을 넣는다(tick).

사용:
  python3 report.py apply <조서.xlsx> --meta <meta.json> [--out <새 파일>]
  python3 report.py tick <조서.xlsx> --spec <tick.json> [--out <새 파일>]

순서: tick → apply → 재계산. --out이 없으면 <이름>_서식.xlsx에 쓰고, 입력이 이미 _서식 파일이면 그 파일을 이어서 고친다.

meta.json: {"company": "...", "period_end": "...", "wp_no": "..."}
tick.json: {"<시트 이름>": [["E10", "L"], ["E24", "check"]], ...}
  기호는 L(전기 감사보고서와 일치)과 check(당기 재무제표·원천과 일치)를 기본으로 둔다.
  다른 기호는 "legend"에 {"기호": "뜻"}으로 더한다. 범례는 시트 마지막 행 아래 한 줄로 넣는다.

조서 점검은 auditflow-principles의 check.py workpaper로 한다.
원본은 덮어쓰지 않는다. --out이 없으면 "<이름>_서식.xlsx"로 쓴다.
출력에는 시트 이름과 셀 주소만 쓴다. openpyxl이 필요하다. 그림 기호는 Pillow가 있어야 넣고,
없으면 그 칸의 표시 형식 끝에 글자 기호를 붙인다(값과 옆 칸은 그대로).
"""

import io
import json
import pathlib
import sys

for _s in (sys.stdout, sys.stderr):  # Windows 콘솔에서 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

try:
    import openpyxl
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.properties import PageSetupProperties
except ImportError:  # pragma: no cover
    sys.exit("openpyxl이 필요합니다: pip install openpyxl")

FONT = "맑은 고딕"
CHECK_HEAD = "검증"
DEFAULT_LEGEND = {"L": "전기 감사보고서와 일치", "check": "당기 재무제표와 일치"}
RED = "C00000"


def die(msg):
    sys.exit(msg)


def check_columns(ws):
    cols = set()
    for row in ws.iter_rows(max_row=min(ws.max_row, 400)):
        for c in row:
            if isinstance(c.value, str) and c.value.strip() == CHECK_HEAD:
                cols.add(c.column)
    return cols


def print_setup(wb, meta):
    company = str(meta.get("company", ""))
    period = str(meta.get("period_end", ""))
    wp = str(meta.get("wp_no", ""))
    red = PatternFill("solid", fgColor="FFC7CE")
    for ws in wb.worksheets:
        cols = check_columns(ws)
        last_col = ws.max_column
        if cols:
            last_col = min(cols) - 1
            for col in cols:
                letter = get_column_letter(col)
                rng = f"{letter}1:{letter}{ws.max_row}"
                ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=["FALSE"], fill=red,
                                                              font=Font(name=FONT, color=RED)))
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = "landscape" if last_col > 8 else "portrait"
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.oddHeader.left.text = company
        ws.oddHeader.right.text = period
        ws.oddFooter.left.text = f"{wp} &A"
        ws.oddFooter.right.text = "&P / &N"
        ws.print_area = f"A1:{get_column_letter(max(last_col, 1))}{max(ws.max_row, 1)}"


def _icon(symbol, px=13):
    from PIL import Image, ImageDraw
    img = Image.new("RGBA", (px * 4, px * 4), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    w = px * 4
    color = (192, 0, 0, 255)
    if symbol == "check":
        d.line([(w * 0.15, w * 0.55), (w * 0.4, w * 0.8), (w * 0.85, w * 0.2)], fill=color, width=int(w * 0.12))
    else:
        d.ellipse([w * 0.06, w * 0.06, w * 0.94, w * 0.94], outline=color, width=int(w * 0.08))
        try:
            from PIL import ImageFont
            font = ImageFont.load_default(size=int(w * 0.55))
        except Exception:  # pragma: no cover
            font = None
        d.text((w / 2, w / 2), symbol[:1], fill=color, anchor="mm", font=font)
    img = img.resize((px, px))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    buf.seek(0)
    return buf


def _with_suffix(fmt, mark):
    """표시 형식 끝에 기호를 붙인다. 값은 그대로다. 구역(;)마다 붙인다."""
    fmt = fmt or "General"
    tail = f' "{mark}"'
    parts = fmt.split(";")
    if all(p.endswith(tail) for p in parts if p):
        return fmt
    return ";".join(p + tail if p else p for p in parts)


def _place(ws, coord, symbol, pil, left=False):
    if not pil:
        # 그림을 못 넣으면 옆 칸에 쓰지 않는다(옆 칸 값·수식을 덮어쓴다). 그 칸 표시 형식에 기호를 붙인다.
        cell = ws[coord]
        mark = "✓" if symbol == "check" else symbol
        if left:
            return mark
        cell.number_format = _with_suffix(cell.number_format if cell.number_format != "General" or not isinstance(cell.value, str) else "@", mark)
        return
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils.units import pixels_to_EMU
    cell = ws[coord]
    width = ws.column_dimensions[get_column_letter(cell.column)].width or 8.43
    col_px = int(width * 7 + 5)
    img = XLImage(_icon(symbol))
    img.anchor = OneCellAnchor(
        _from=AnchorMarker(col=cell.column - 1, colOff=pixels_to_EMU(3 if left else max(col_px - 15, 0)), row=cell.row - 1,
                           rowOff=pixels_to_EMU(3)),
        ext=XDRPositiveSize2D(pixels_to_EMU(13), pixels_to_EMU(13)))
    ws.add_image(img)
    if left:
        return
    cell.alignment = Alignment(horizontal="right", indent=2, vertical=cell.alignment.vertical, wrap_text=cell.alignment.wrap_text)


def tick(wb, spec):
    try:
        import PIL  # noqa: F401
        pil = True
    except ImportError:
        pil = False
    legend = dict(DEFAULT_LEGEND)
    legend.update(spec.pop("legend", {}) if isinstance(spec.get("legend"), dict) else {})
    for name, marks in spec.items():
        if name not in wb.sheetnames:
            die(f"없는 시트: {name}")
        ws = wb[name]
        used = []
        for coord, sym in marks:
            _place(ws, coord, sym, pil)
            if sym not in used:
                used.append(sym)
        r = ws.max_row + 2
        ws.cell(r, 1, "T/M").font = Font(name=FONT, bold=True)
        col = 2
        for sym in used:
            mark = _place(ws, f"{get_column_letter(col)}{r}", sym, pil, left=True)
            ws.cell(r, col, f"{mark} {legend.get(sym, sym)}" if mark else legend.get(sym, sym)).font = Font(name=FONT)
            ws.cell(r, col).alignment = Alignment(horizontal="left", indent=2)
            col += 2
    return pil


def save(wb, path, out, suffix):
    src = pathlib.Path(path)
    if out:
        dest = pathlib.Path(out)
    elif src.stem.endswith(f"_{suffix}"):
        dest = src  # tick 다음 apply처럼 이 스크립트가 만든 사본은 이어서 고친다
    else:
        dest = src.with_name(f"{src.stem}_{suffix}{src.suffix}")
    if dest.resolve() == src.resolve() and not src.stem.endswith(f"_{suffix}"):
        die("원본을 덮어쓰지 않는다. --out에 다른 이름을 준다")
    wb.save(dest)
    return dest


def main(argv):
    if len(argv) < 2 or argv[0] not in ("apply", "tick") or argv[1] in ("-h", "--help"):
        die(__doc__)
    out = argv[argv.index("--out") + 1] if "--out" in argv else None
    wb = openpyxl.load_workbook(argv[1])
    if argv[0] == "apply":
        if "--meta" not in argv:
            die("apply에는 --meta <meta.json>이 필요하다")
        meta = json.loads(pathlib.Path(argv[argv.index("--meta") + 1]).read_text(encoding="utf-8"))
        print_setup(wb, meta)
        dest = save(wb, argv[1], out, "서식")
        print(f"저장: {dest.name}. 파일을 다시 계산해 저장한 뒤 `check.py workpaper`로 점검하세요.")
        return 0
    if "--spec" not in argv:
        die("tick에는 --spec <tick.json>이 필요하다")
    spec = json.loads(pathlib.Path(argv[argv.index("--spec") + 1]).read_text(encoding="utf-8"))
    pil = tick(wb, spec)
    dest = save(wb, argv[1], out, "서식")
    print(f"저장: {dest.name}" + ("" if pil else " (Pillow 없음: 표시 형식에 글자 기호를 붙임)"))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
