import json
import os
import openpyxl
from openpyxl.styles import Alignment, Font

WORKSPACE = r"E:\Internship\PocketFM"
EXCEL_PATH = os.path.join(WORKSPACE, "Romantasy - Batch 1 (Impact Testing Crawling).xlsx")
RESULTS_PATH = r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch\batch1_verified_results.json"


def main():
    with open(RESULTS_PATH, "r", encoding="utf-8") as f:
        results = json.load(f)

    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb["New selection list"]

    link_font = Font(name="Arial", size=9, color="0563C1", underline="single")

    written_en = 0
    written_cn = 0
    by_platform = {}

    for entry in results:
        row = entry["row"]
        url = entry.get("matched_url")
        if not url:
            continue

        cell = ws.cell(row=row, column=12)  # Column L
        cell.value = url
        cell.hyperlink = url
        cell.font = link_font
        # Preserve existing fill & border while keeping clean left/center alignment
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

        plat = entry.get("platform", "Unknown")
        by_platform[plat] = by_platform.get(plat, 0) + 1
        if entry.get("lang") == "Chinese":
            written_cn += 1
        else:
            written_en += 1

    ws.column_dimensions["L"].width = 58.0
    wb.save(EXCEL_PATH)

    print("=" * 65)
    print("EXCEL UPDATE COMPLETE: Romantasy - Batch 1 (Impact Testing Crawling).xlsx")
    print("=" * 65)
    print(f"Column L ('Alternate free links') populated: {written_en + written_cn} / {len(results)} books")
    print(f"  - English links verified: {written_en} / 89")
    print(f"  - Chinese links verified: {written_cn} / 25")
    print("\nBreakdown by Crawl Platform (from Coverage Col D):")
    for plat, count in sorted(by_platform.items(), key=lambda x: -x[1]):
        print(f"  {plat:<16}: {count}")
    print("=" * 65)


if __name__ == "__main__":
    main()
