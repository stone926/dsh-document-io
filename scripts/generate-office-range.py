import argparse
import json
from pathlib import Path


def generate(directory):
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    directory.mkdir(parents=True, exist_ok=True)
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "预算 表"
    sheet.merge_cells("A1:D1")
    sheet["A1"] = "区域验证 RANGE PROBE"
    sheet["A1"].font = Font(name="Microsoft YaHei", size=22, bold=True, color="000000")
    sheet["A1"].alignment = Alignment(horizontal="center")
    sheet.row_dimensions[1].height = 40
    rows = [
        ["Alpha probe", 123456.75, "中文文本", "VISIBLE"],
        ["Beta", 42, "Borders", "Row three"],
        ["Gamma", 0, "Purple cells", "No other sheet"],
        ["Delta", False, "Saved grid", "A1:D6"],
        ["Last row", 7.5, "End marker", "END"],
    ]
    black = Side(style="medium", color="000000")
    for row_number, row in enumerate(rows, 2):
        sheet.row_dimensions[row_number].height = 32
        for column, value in enumerate(row, 1):
            cell = sheet.cell(row_number, column, value)
            cell.fill = PatternFill("solid", fgColor="FFFF00" if column <= 2 else "CC99FF")
            cell.font = Font(name="Microsoft YaHei", size=16, color="000000", bold=row_number == 2)
            cell.border = Border(left=black, right=black, top=black, bottom=black)
            cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet["B2"].number_format = "#,##0.00"
    for column in "ABCD":
        sheet.column_dimensions[column].width = 24
    other = workbook.create_sheet("Other sheet")
    for row in range(1, 7):
        for column in range(1, 5):
            cell = other.cell(row, column, "WRONG SHEET")
            cell.fill = PatternFill("solid", fgColor="FF0000")
    for name, state, color in (("Hidden", "hidden", "CC99FF"), ("Very hidden", "veryHidden", "FFFF00")):
        hidden = workbook.create_sheet(name)
        hidden.sheet_state = state
        hidden["B5"].fill = hidden["C6"].fill = PatternFill("solid", fgColor=color)
        hidden.row_dimensions[5].hidden = True
        hidden.column_dimensions.group("C", "E", hidden=True)
        if state == "veryHidden":
            hidden.sheet_format.zeroHeight = True
    workbook.save(directory / "range-styled.xlsx")
    workbook.close()

    large = openpyxl.Workbook(write_only=True)
    sheet = large.create_sheet("Cancellation synthetic")
    for row in range(60000):
        sheet.append([f"Synthetic row {row}", row, row * 3, "Native cancellation test"])
    large.save(directory / "cancel-large.xlsx")
    large.close()
    print(json.dumps({"generated": True, "sheet": "预算 表", "range": "A1:D6", "rows": 60000}, ensure_ascii=False))


def pixels(path):
    from PIL import Image

    image = Image.open(path).convert("RGBA")
    counts = {"opaque": 0, "yellow": 0, "purple": 0, "black": 0, "red": 0}
    for red, green, blue, alpha in image.getdata():
        counts["opaque"] += alpha > 240
        counts["yellow"] += alpha > 240 and red > 230 and green > 230 and blue < 60
        counts["purple"] += alpha > 240 and 160 <= red <= 225 and 100 <= green <= 185 and blue > 225
        counts["black"] += alpha > 240 and max(red, green, blue) < 70
        counts["red"] += alpha > 240 and red > 230 and green < 60 and blue < 60
    print(json.dumps({"width": image.width, "height": image.height, "pixels": image.width * image.height, **counts}))


def hide_legacy_sheet(source, target):
    import shutil
    import struct
    import olefile

    shutil.copyfile(source, target)
    with olefile.OleFileIO(target, write_mode=True) as ole:
        data = bytearray(ole.openstream("Workbook").read())
        offset = 0
        while offset + 4 < len(data):
            kind, size = struct.unpack_from("<HH", data, offset)
            if kind == 0x0085 and data[offset+12:offset+size+4] == b"Sheet1":
                data[offset+8] = 2
                ole.write_stream("Workbook", bytes(data))
                return
            offset += size + 4
    raise ValueError("Synthetic legacy workbook fixture lacks Sheet1 metadata")


parser = argparse.ArgumentParser()
parser.add_argument("operation", choices=["generate", "pixels", "hide-legacy-sheet"])
parser.add_argument("path")
parser.add_argument("target", nargs="?")
args = parser.parse_args()
if args.operation == "generate":
    generate(Path(args.path))
elif args.operation == "hide-legacy-sheet":
    hide_legacy_sheet(Path(args.path), Path(args.target))
else:
    pixels(Path(args.path))
