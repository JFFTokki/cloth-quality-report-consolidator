import json
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


def rgb(value):
    if not value:
        return None
    text = str(value).strip()
    if text.startswith("#"):
        text = text[1:]
    if len(text) == 6:
        return "FF" + text.upper()
    if len(text) == 8:
        return text.upper()
    return None


def cell_range(r):
    start = f"{get_column_letter(r['col'] + 1)}{r['row'] + 1}"
    end = f"{get_column_letter(r['col'] + r['colCount'])}{r['row'] + r['rowCount']}"
    return start if start == end else f"{start}:{end}"


def iter_cells(ws, r):
    for row in ws.iter_rows(
        min_row=r["row"] + 1,
        max_row=r["row"] + r["rowCount"],
        min_col=r["col"] + 1,
        max_col=r["col"] + r["colCount"],
    ):
        for cell in row:
            yield cell


def assign_font(cell, key, value):
    kwargs = {
        "name": cell.font.name,
        "sz": cell.font.sz,
        "b": cell.font.b,
        "i": cell.font.i,
        "color": cell.font.color.rgb if cell.font.color and cell.font.color.type == "rgb" else None,
    }
    if key == "name":
        kwargs["name"] = value
    elif key == "size":
        kwargs["sz"] = value
    elif key == "bold":
        kwargs["b"] = bool(value)
    elif key == "italic":
        kwargs["i"] = bool(value)
    elif key == "color":
        color = rgb(value)
        if color:
            kwargs["color"] = color
    cell.font = Font(**kwargs)


def apply_alignment(cell, key, value):
    horizontal = cell.alignment.horizontal
    vertical = cell.alignment.vertical
    wrap_text = cell.alignment.wrap_text
    if key == "horizontalAlignment":
        horizontal = str(value).lower()
    elif key == "verticalAlignment":
        vertical = str(value).lower()
    elif key == "wrapText":
        wrap_text = bool(value)
    cell.alignment = Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap_text)


def write_workbook(payload, output_path):
    wb = Workbook()
    default = wb.active
    wb.remove(default)

    for sheet_payload in payload["sheets"]:
        ws = wb.create_sheet(sheet_payload["name"])
        ws.sheet_view.showGridLines = bool(sheet_payload.get("showGridLines", True))

        for block in sheet_payload.get("values", []):
            r = block["range"]
            for row_offset, row_values in enumerate(block["values"]):
                for col_offset, value in enumerate(row_values):
                    cell = ws.cell(row=r["row"] + row_offset + 1, column=r["col"] + col_offset + 1)
                    if isinstance(value, str) and value.endswith("Z") and "T" in value:
                        try:
                            value = datetime.fromisoformat(value.replace("Z", "+00:00")).replace(tzinfo=None)
                        except ValueError:
                            pass
                    cell.value = value
                    if isinstance(value, str) and value.startswith("="):
                        cell.data_type = "s"

        for merge in sheet_payload.get("merges", []):
            ws.merge_cells(merge)

        for fmt in sheet_payload.get("numberFormats", []):
            number_format = fmt["format"]
            if number_format == "@":
                number_format = "@"
            for cell in iter_cells(ws, fmt["range"]):
                cell.number_format = number_format

        for fmt in sheet_payload.get("rangeFormats", []):
            r = fmt["range"]
            key = fmt["key"]
            value = fmt["value"]
            if key == "rowHeight":
                for row in range(r["row"] + 1, r["row"] + r["rowCount"] + 1):
                    ws.row_dimensions[row].height = value
            elif key == "columnWidth":
                for col in range(r["col"] + 1, r["col"] + r["colCount"] + 1):
                    ws.column_dimensions[get_column_letter(col)].width = value
            elif key in {"horizontalAlignment", "verticalAlignment", "wrapText"}:
                for cell in iter_cells(ws, r):
                    apply_alignment(cell, key, value)

        for fmt in sheet_payload.get("formats", []):
            r = fmt["range"]
            key = fmt["key"]
            value = fmt["value"]
            if fmt["kind"] == "fill" and key == "color":
                color = rgb(value)
                if color:
                    fill = PatternFill("solid", fgColor=color)
                    for cell in iter_cells(ws, r):
                        cell.fill = fill
            elif fmt["kind"] == "font":
                for cell in iter_cells(ws, r):
                    assign_font(cell, key, value)

        for table_payload in sheet_payload.get("tables", []):
            table = Table(displayName=table_payload["name"], ref=table_payload["address"])
            table.tableStyleInfo = TableStyleInfo(
                name=table_payload.get("style") or "TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            ws.add_table(table)

        for cf in sheet_payload.get("conditionalFormats", []):
            opts = cf.get("options", {})
            text = str(opts.get("text", ""))
            color = rgb((opts.get("format") or {}).get("fill"))
            font_color = rgb(((opts.get("format") or {}).get("font") or {}).get("color"))
            bold = bool(((opts.get("format") or {}).get("font") or {}).get("bold"))
            fill = PatternFill("solid", fgColor=color) if color else None
            font = Font(color=font_color, bold=bold) if font_color or bold else None
            formula = f'NOT(ISERROR(SEARCH("{text.replace(chr(34), chr(34) + chr(34))}",{get_column_letter(cf["range"]["col"] + 1)}{cf["range"]["row"] + 1})))'
            rule = CellIsRule(operator="equal", formula=["TRUE"], fill=fill, font=font)
            rule.formula = [formula]
            ws.conditional_formatting.add(cell_range(cf["range"]), rule)

    wb.save(output_path)


if __name__ == "__main__":
    payload_path = Path(sys.argv[1])
    output_path = Path(sys.argv[2])
    write_workbook(json.loads(payload_path.read_text("utf-8")), output_path)
