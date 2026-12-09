from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import json
from pathlib import Path
import threading
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from moboreader_free_links import (
    ILLEGAL_CHARACTERS_RE,
    search_novelfull,
    search_ownnovel,
)

ROOT = Path(r"E:\Internship\PocketFM")
SOURCE_EXCEL = ROOT / "JoyRead novels.xlsx"
OUT_DIR = ROOT / "Joyread"
SCRATCH = Path(r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch")
STAGE1_CACHE = SCRATCH / "joyread_stage1_cache.jsonl"
_lock = threading.Lock()


def process_row(row_num: int, title: str, desc: str) -> dict[str, Any]:
    for fn in (search_ownnovel, search_novelfull):
        hit = fn(title, "", desc)
        if hit:
            return {"row_num": row_num, "title": title, "matched": True, **hit}
    return {"row_num": row_num, "title": title, "matched": False}


def write_batch_excel(
    batch_rows: list[dict[str, Any]],
    headers: list[str],
    results_map: dict[int, tuple[str, str]],
    start_row: int,
    end_row: int,
    batch_num: int,
    only_with_links: bool = True,
) -> Path:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_path = OUT_DIR / f"Joyread_batch_{batch_num:02d}_rows_{start_row}_{end_row}.xlsx"

    base_cols = [c for c in headers if c not in ("Alternative Free Link", "Free Link Notes")]
    new_headers = base_cols + ["Alternative Free Link", "Free Link Notes"]

    rows_to_write: list[dict[str, Any]] = []
    for i, row_dict in enumerate(batch_rows):
        global_idx = start_row + i
        alt_url, alt_note = results_map.get(global_idx, ("", "No verified Column D link found"))
        if only_with_links and not alt_url:
            continue
        row_copy = dict(row_dict)
        row_copy["Alternative Free Link"] = alt_url
        row_copy["Free Link Notes"] = alt_note
        rows_to_write.append(row_copy)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Batch {batch_num} ({start_row}-{end_row})"
    ws.append(new_headers)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    data_font = Font(name="Calibri", size=11, color="111111")
    link_font = Font(name="Calibri", size=11, color="0563C1", underline="single")
    muted_font = Font(name="Calibri", size=11, color="7F7F7F")
    thin = Side(border_style="thin", color="D9E1F2")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.row_dimensions[1].height = 24
    for col_idx in range(1, len(new_headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for i, row_copy in enumerate(rows_to_write):
        alt_url = row_copy["Alternative Free Link"]
        row_values = [
            ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v
            for v in (row_copy.get(col) for col in new_headers)
        ]
        ws.append(row_values)

        excel_row = i + 2
        is_zebra = excel_row % 2 == 1
        for col_idx, col_name in enumerate(new_headers, start=1):
            cell = ws.cell(row=excel_row, column=col_idx)
            cell.border = border
            if is_zebra:
                cell.fill = zebra_fill

            if col_name in ("Book Link", "Alternative Free Link"):
                url = str(row_copy.get(col_name) or "").strip()
                if url:
                    cell.hyperlink = url
                    cell.font = link_font
                else:
                    cell.font = muted_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=False)
            elif col_name == "Free Link Notes" and not alt_url:
                cell.font = muted_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            else:
                cell.font = data_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    col_widths = {
        "Book Title": 36,
        "Genre": 18,
        "Introduction Paragraph": 60,
        "Keywords": 36,
        "Book Link": 48,
        "Alternative Free Link": 56,
        "Free Link Notes": 50,
    }
    for col_idx, col_name in enumerate(new_headers, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(col_name, 22)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(new_headers))}{max(1, len(rows_to_write) + 1)}"
    wb.save(out_path)
    return out_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Search & verify Column D alternative free links for a Joyread batch.")
    parser.add_argument("--start-row", type=int, default=1)
    parser.add_argument("--end-row", type=int, default=500)
    parser.add_argument("--workers", type=int, default=14)
    parser.add_argument("--batch-num", type=int, default=1)
    args = parser.parse_args()

    wb = openpyxl.load_workbook(SOURCE_EXCEL, read_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    headers = list(next(rows_iter))
    all_rows = [dict(zip(headers, r)) for r in rows_iter if any(r)]
    wb.close()

    start_idx = max(1, args.start_row)
    end_idx = min(len(all_rows), args.end_row)
    batch_num = args.batch_num
    batch_rows = all_rows[start_idx - 1 : end_idx]

    cache: dict[int, dict[str, Any]] = {}
    if STAGE1_CACHE.exists():
        for line in STAGE1_CACHE.read_text(encoding="utf-8").splitlines():
            if line.strip():
                try:
                    rec = json.loads(line)
                    cache[int(rec["row_num"])] = rec
                except Exception:
                    pass

    to_run = []
    for i, r in enumerate(batch_rows):
        rn = start_idx + i
        if rn not in cache:
            to_run.append((rn, str(r.get("Book Title") or "").strip(), str(r.get("Introduction Paragraph") or "").strip()))

    print(f"Joyread Batch {batch_num:02d} (rows {start_idx}..{end_idx}): total={len(batch_rows)}, cached={len(batch_rows)-len(to_run)}, to_scan={len(to_run)}", flush=True)

    if to_run:
        done = 0
        hits = sum(1 for rn in range(start_idx, end_idx + 1) if cache.get(rn, {}).get("matched"))
        with ThreadPoolExecutor(max_workers=args.workers) as pool:
            futs = [pool.submit(process_row, rn, t, d) for rn, t, d in to_run]
            for fut in as_completed(futs):
                rec = fut.result()
                done += 1
                if rec["matched"]:
                    hits += 1
                cache[rec["row_num"]] = rec
                with _lock:
                    with STAGE1_CACHE.open("a", encoding="utf-8") as fh:
                        fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
                if done % 25 == 0 or done == len(to_run):
                    print(f"[stage1] {done}/{len(to_run)} | batch_hits={hits}", flush=True)

    unmatched = []
    results_map: dict[int, tuple[str, str]] = {}
    for i, r in enumerate(batch_rows):
        rn = start_idx + i
        rec = cache.get(rn, {})
        if rec.get("matched"):
            info = rec.get("info", {})
            plat = rec["platform"]
            note = f"Verified on {plat} (HTTP 200, Title+Blurb({info.get('b_ov')}) matched)"
            results_map[rn] = (rec["url"], note)
        else:
            unmatched.append({
                "row_num": rn,
                "title": str(r.get("Book Title") or "").strip(),
                "desc_snippet": str(r.get("Introduction Paragraph") or "").replace("\n", " ").strip()[:220],
            })

    unmatched_path = SCRATCH / f"joy_batch_{batch_num:02d}_unmatched.json"
    unmatched_path.write_text(json.dumps(unmatched, ensure_ascii=False, indent=2), encoding="utf-8")

    out_path = write_batch_excel(batch_rows, headers, results_map, start_idx, end_idx, batch_num)
    print(f"Stage 1 Excel saved: {out_path} | matched={len(results_map)}/{len(batch_rows)} | unmatched={len(unmatched)} ({unmatched_path})", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
