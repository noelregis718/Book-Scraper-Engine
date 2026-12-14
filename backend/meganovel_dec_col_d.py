from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import json
from pathlib import Path
import re
import sys
import threading
from typing import Any
from urllib.parse import quote_plus

from bs4 import BeautifulSoup
from curl_cffi import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

sys.path.insert(0, str(Path(__file__).resolve().parent))
from moboreader_free_links import (
    norm_str,
    norm_tokens,
    search_novelfull,
    search_ownnovel,
    verify_detail_page,
)
from anystories_free_links import search_noveldrama

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36"
}

SOURCE_EXCEL = Path(r"E:\Internship\PocketFM\Meganovel_Dec.xlsx")
BATCH_DIR = Path(r"E:\Internship\PocketFM\Meganovel_Dec")
OUTPUT_EXCEL = Path(r"E:\Internship\PocketFM\Meganovel_Dec_ColumnD_Verified.xlsx")
SCRATCH = Path(r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch")
CACHE_PATH = SCRATCH / "meganovel_dec_col_d_cache.jsonl"

_lock = threading.Lock()


def search_novelarrow(title: str, author: str, desc: str) -> dict[str, Any] | None:
    q = quote_plus(title)
    url = f"https://novelping.com/search?keyword={q}"
    tt = norm_tokens(title)
    try:
        r = requests.get(url, headers=HEADERS, impersonate="chrome120", timeout=15)
        if r.status_code != 200:
            return None
        soup = BeautifulSoup(r.text, "html.parser")
        seen: set[str] = set()
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if "/book/" not in href or "/chapter-" in href:
                continue
            full = href if href.startswith("http") else f"https://novelping.com{href}"
            if full in seen:
                continue
            seen.add(full)
            at = a.get_text(" ", strip=True)
            if not at or (norm_str(title) not in norm_str(at) and len(tt & norm_tokens(at)) / max(1, len(tt)) < 0.75):
                continue
            ok, info = verify_detail_page(full, title, author, desc, cut_markers=("You may also like", "Latest Chapter", "Comments"))
            if ok and info.get("b_ov", 0) >= 12 and info.get("b_ratio", 0) >= 0.35:
                return {"url": info["final_url"], "platform": "NovelArrow", "tier": 1, "info": info}
    except Exception:
        pass
    return None


def search_wuxiaspot(title: str, author: str, desc: str) -> dict[str, Any] | None:
    url = "https://www.wuxiaspot.com/e/search/index.php"
    tt = norm_tokens(title)
    try:
        r = requests.post(
            url,
            data={"keyboard": title, "show": "title", "tempid": "1", "tbname": "news"},
            headers=HEADERS,
            impersonate="chrome120",
            timeout=15,
        )
        if r.status_code != 200:
            return None
        soup = BeautifulSoup(r.text, "html.parser")
        seen: set[str] = set()
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if "/novel/" not in href:
                continue
            full = href if href.startswith("http") else f"https://www.wuxiaspot.com{href}"
            if full in seen:
                continue
            seen.add(full)
            at = a.get_text(" ", strip=True)
            if not at or (norm_str(title) not in norm_str(at) and len(tt & norm_tokens(at)) / max(1, len(tt)) < 0.75):
                continue
            ok, info = verify_detail_page(full, title, author, desc, cut_markers=("You may also like", "Chapter List", "Comments"))
            if ok and info.get("b_ov", 0) >= 12 and info.get("b_ratio", 0) >= 0.35:
                return {"url": info["final_url"], "platform": "Wuxiaspot", "tier": 1, "info": info}
    except Exception:
        pass
    return None


def check_book(key: str, title: str, author: str, desc: str) -> dict[str, Any]:
    if not title or len(norm_str(title)) < 3:
        return {"key": key, "title": title, "matched": False, "platform": None, "url": None, "info": None}

    for fn in (search_noveldrama, search_ownnovel, search_novelfull, search_novelarrow, search_wuxiaspot):
        hit = fn(title, author, desc)
        if hit:
            info = hit.get("info", {})
            if info.get("b_ov", 0) >= 12 and info.get("b_ratio", 0) >= 0.35:
                return {"key": key, "title": title, "matched": True, **hit}

    return {"key": key, "title": title, "matched": False, "platform": None, "url": None, "info": None}


STD_COLS = [
    "Link", "Title", "Author", "Genre", "Last Updated", "Language",
    "Chapter_count", "Views", "Tags", "Age", "Status", "Description",
    "Ratings", "Reviews", "Stars Number",
]


def collect_unique_books() -> list[dict[str, Any]]:
    wb = openpyxl.load_workbook(SOURCE_EXCEL, read_only=True)
    seen: set[str] = set()
    ordered: list[dict[str, Any]] = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        rows_iter = ws.iter_rows(values_only=True)
        hdr = list(next(rows_iter, []))
        if not hdr:
            continue
        idx_map = {h: i for i, h in enumerate(hdr)}
        for r in rows_iter:
            if not any(r):
                continue
            lnk = str(r[idx_map.get("Link", 0)] or "").strip()
            ttl = str(r[idx_map.get("Title", 1)] or "").strip()
            if not ttl:
                continue
            key = lnk.lower() or f"title::{norm_str(ttl)}"
            if key in seen:
                continue
            seen.add(key)
            row_dict = {col: (r[idx_map[col]] if col in idx_map and idx_map[col] < len(r) else "") for col in STD_COLS}
            row_dict["_key"] = key
            row_dict["_sheet"] = sname
            ordered.append(row_dict)
    wb.close()
    return ordered


def write_batch_excel(batch_items: list[dict[str, Any]], cache: dict[str, dict[str, Any]], start_row: int, end_row: int, batch_num: int) -> Path:
    BATCH_DIR.mkdir(parents=True, exist_ok=True)
    out_path = BATCH_DIR / f"Meganovel_Dec_batch_{batch_num:02d}_rows_{start_row}_{end_row}.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Batch {batch_num} ({start_row}-{end_row})"
    cols = STD_COLS + ["Alternative Free Link", "Reason"]
    ws.append(cols)

    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(bold=True, color="FFFFFF")
    for c_idx in range(1, len(cols) + 1):
        cell = ws.cell(1, c_idx)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    matched_count = 0
    r_num = 2
    for item in batch_items:
        rec = cache.get(item["_key"], {})
        if not rec.get("matched"):
            continue
        matched_count += 1
        info = rec.get("info") or {}
        alt_url = rec["url"]
        reason = f"Verified on {rec['platform']} (HTTP 200, Title+Blurb({info.get('b_ov', '')}) matched)"
        vals = [item[c] for c in STD_COLS] + [alt_url, reason]
        for c_idx, val in enumerate(vals, start=1):
            if isinstance(val, str):
                val = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", val)
            cell = ws.cell(r_num, c_idx, val)
            if c_idx in (1, 16) and isinstance(val, str) and val.startswith("http"):
                cell.hyperlink = val
                cell.style = "Hyperlink"
        r_num += 1

    ws.column_dimensions["A"].width = 45
    ws.column_dimensions["B"].width = 32
    ws.column_dimensions["L"].width = 50
    ws.column_dimensions["P"].width = 48
    ws.column_dimensions["Q"].width = 46
    ws.freeze_panes = "A2"

    wb.save(out_path)
    return out_path, matched_count


def main() -> int:
    parser = argparse.ArgumentParser(description="Search & verify Column D alternative free links for Meganovel_Dec batches.")
    parser.add_argument("--start-row", type=int, default=1)
    parser.add_argument("--end-row", type=int, default=500)
    parser.add_argument("--batch-num", type=int, default=1)
    parser.add_argument("--workers", type=int, default=12)
    args = parser.parse_args()

    all_unique = collect_unique_books()
    start_idx = max(1, args.start_row)
    end_idx = min(len(all_unique), args.end_row)
    batch_items = all_unique[start_idx - 1 : end_idx]

    cache: dict[str, dict[str, Any]] = {}
    if CACHE_PATH.exists():
        for line in CACHE_PATH.read_text(encoding="utf-8").splitlines():
            if line.strip():
                try:
                    rec = json.loads(line)
                    cache[rec["key"]] = rec
                except Exception:
                    pass

    to_run = [
        (it["_key"], str(it["Title"] or "").strip(), str(it["Author"] or "").strip(), str(it["Description"] or "").strip())
        for it in batch_items
        if it["_key"] not in cache
    ]
    already_hits = sum(1 for it in batch_items if cache.get(it["_key"], {}).get("matched"))
    print(
        f"Meganovel_Dec Batch {args.batch_num:02d} (unique {start_idx}..{end_idx} of {len(all_unique)}): "
        f"total={len(batch_items)}, cached={len(batch_items)-len(to_run)} (hits={already_hits}), to_scan={len(to_run)}",
        flush=True,
    )

    if to_run:
        done = 0
        hits = already_hits
        with ThreadPoolExecutor(max_workers=args.workers) as pool:
            futs = [pool.submit(check_book, k, t, a, d) for k, t, a, d in to_run]
            for fut in as_completed(futs):
                rec = fut.result()
                done += 1
                if rec["matched"]:
                    hits += 1
                cache[rec["key"]] = rec
                with _lock:
                    with CACHE_PATH.open("a", encoding="utf-8") as fh:
                        fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
                if done % 25 == 0 or done == len(to_run):
                    print(f"[stage1] {done}/{len(to_run)} | batch_hits={hits}", flush=True)

    out_path, matched_count = write_batch_excel(batch_items, cache, start_idx, end_idx, args.batch_num)
    print(f"Batch Excel saved: {out_path} | matched={matched_count}/{len(batch_items)}", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
