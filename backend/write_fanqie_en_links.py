"""Populate Column E in US Fantasy Fanqie - Free Alternate links.xlsx with verified English-adapted free novel links."""

from copy import copy
import json
from pathlib import Path
import openpyxl

XLSX_PATH = Path(r"E:\Internship\PocketFM\US Fantasy Fanqie - Free Alternate links.xlsx")
LINKS_PATH = Path(
    r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch\verified_fanqie_en_links.json"
)
HEADER_TEXT = "English Adapted Free Link"


def copy_style(src, dst) -> None:
    """Copy font, fill, border, alignment, and number_format from src cell to dst cell."""
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


def main() -> None:
    """Add Column E header and verified clickable English-adaptation URLs only, leaving unmatched rows blank."""
    with LINKS_PATH.open("r", encoding="utf-8") as f:
        links_by_row = {int(k): v for k, v in json.load(f).items()}

    wb = openpyxl.load_workbook(XLSX_PATH)
    ws = wb["Sheet1"]

    # Check if E1..E43 already have unexpected values
    existing_e = [(r, ws.cell(r, 5).value) for r in range(1, 45) if ws.cell(r, 5).value is not None]
    if existing_e:
        print("Notice existing non-empty Column E cells:", existing_e)

    header_cell = ws.cell(1, 5, HEADER_TEXT)
    copy_style(ws.cell(1, 4), header_cell)

    template_link_cell = ws.cell(2, 4)
    template_empty_cell = ws.cell(3, 4)

    written = 0
    for row_idx in range(2, 44):
        title_en = ws.cell(row_idx, 1).value
        if not title_en:
            continue
        cell = ws.cell(row_idx, 5)
        url = links_by_row.get(row_idx)
        if url:
            cell.value = url
            cell.hyperlink = url
            copy_style(template_link_cell, cell)
            written += 1
        else:
            cell.value = None
            cell.hyperlink = None
            if template_empty_cell.has_style:
                copy_style(template_empty_cell, cell)

    ws.column_dimensions["E"].width = 65
    wb.save(XLSX_PATH)
    print(f"Saved {XLSX_PATH} with {written} English-adapted URLs in Column E.")


if __name__ == "__main__":
    main()
