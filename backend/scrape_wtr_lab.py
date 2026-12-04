"""Scrape novel listing metadata from WTR-LAB Next.js pages into a formatted Excel workbook."""

from __future__ import annotations

import argparse
import json
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

from bs4 import BeautifulSoup
from curl_cffi import requests as creq
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

STATUS_MAP = {
    0: "Ongoing",
    1: "Completed",
    2: "Hiatus",
    3: "Dropped",
}

ILLEGAL_XL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
WTR_TAG_RE = re.compile(r"%\{([^|}]+)\|[^}]*\}")
DEFAULT_OUTPUT = Path(r"E:\Internship\PocketFM\WTR_Lab_Fantasy_Novels.xlsx")
DEFAULT_CACHE = Path(
    r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch\wtr_lab_genre9_cache.jsonl"
)


def clean_xl_text(val: object) -> str:
    """Resolve WTR-LAB %{label|b64} placeholders and strip XML-illegal control characters."""
    if val is None:
        return ""
    text = WTR_TAG_RE.sub(r"\1", str(val))
    return ILLEGAL_XL_RE.sub("", text).strip()


def fetch_build_id(genre: int, page: int = 1) -> tuple[str, dict | None]:
    """Fetch initial HTML page to extract Next.js buildId and optionally pageProps."""
    url = f"https://wtr-lab.com/en/novel-list?genre={genre}&page={page}"
    for attempt in range(4):
        try:
            res = creq.get(url, impersonate="chrome", timeout=25)
            if res.status_code != 200:
                time.sleep(1.5 * (attempt + 1))
                continue
            soup = BeautifulSoup(res.content.decode("utf-8", "replace"), "html.parser")
            nd = soup.select_one("script#__NEXT_DATA__")
            if not nd or not nd.string:
                time.sleep(1.5 * (attempt + 1))
                continue
            data = json.loads(nd.string)
            return data["buildId"], data.get("props", {}).get("pageProps")
        except Exception:
            time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"Failed to retrieve __NEXT_DATA__ from {url}")


def fetch_page_series(genre: int, page: int, build_id: str) -> tuple[int, list[dict], str | None]:
    """Fetch one listing page via Next.js _next/data JSON (with HTML fallback)."""
    nd_url = f"https://wtr-lab.com/_next/data/{build_id}/en/novel-list.json?genre={genre}&page={page}"
    for attempt in range(4):
        try:
            res = creq.get(nd_url, impersonate="chrome", timeout=25)
            if res.status_code == 200:
                payload = res.json()
                series = payload.get("pageProps", {}).get("series", [])
                return page, series, None
            if res.status_code == 404:
                new_bid, pp = fetch_build_id(genre, page)
                series = (pp or {}).get("series", [])
                return page, series, new_bid
            if res.status_code in (429, 500, 502, 503, 504):
                time.sleep(2.0 * (attempt + 1))
                continue
        except Exception:
            time.sleep(1.5 * (attempt + 1))

    # Final fallback: full HTML page
    new_bid, pp = fetch_build_id(genre, page)
    return page, (pp or {}).get("series", []), new_bid


def parse_series_item(item: dict) -> dict:
    """Map one raw WTR-LAB series dict to the requested clean spreadsheet fields."""
    data = item.get("data") or {}
    chapters = int(item.get("chapter_count") or 0)
    unlock = int(item.get("unlock_count") or 0)
    ai_enabled = bool(item.get("ai_enabled"))
    if chapters > 0 and ai_enabled:
        ai_ratio = min(1.0, max(0.0, unlock / chapters))
    elif chapters > 0 and unlock > 0:
        ai_ratio = min(1.0, max(0.0, unlock / chapters))
    else:
        ai_ratio = 0.0

    raw_rating = item.get("rating")
    rating_val = round(float(raw_rating), 1) if raw_rating is not None else 0.0

    try:
        gems_val = int(item.get("gem") or 0)
    except (TypeError, ValueError):
        gems_val = 0

    status_code = item.get("status")
    status_label = STATUS_MAP.get(status_code, str(status_code) if status_code is not None else "")

    raw_id = item.get("raw_id") or item.get("id")
    slug = str(item.get("slug") or "").strip()
    book_link = f"https://wtr-lab.com/en/novel/{raw_id}/{slug}" if raw_id and slug else ""

    return {
        "Title Name": clean_xl_text(data.get("title")),
        "Status": status_label,
        "Views": int(item.get("view") or 0),
        "Chapters": chapters,
        "Rating": rating_val,
        "Readers": int(item.get("in_library") or 0),
        "Characters": int(item.get("raw_char_count") or 0),
        "Gems": gems_val,
        "AI Percentage": round(ai_ratio, 4),
        "Description": clean_xl_text(data.get("description")),
        "Book Link": book_link,
    }


def write_styled_excel(rows: list[dict], output_path: Path) -> None:
    """Write parsed novel records to a clean, share-ready formatted Excel workbook."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "WTR-LAB Novels"
    ws.views.sheetView[0].showGridLines = True

    headers = [
        "Title Name",
        "Status",
        "Views",
        "Chapters",
        "Rating",
        "Readers",
        "Characters",
        "Gems",
        "AI Percentage",
        "Description",
        "Book Link",
    ]
    widths = [44, 13, 12, 11, 10, 11, 14, 10, 14, 72, 55]

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    zebra_fill = PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=10, color="111827")
    link_font = Font(name="Calibri", size=10, color="0563C1", underline="single")
    thin = Side(border_style="thin", color="D1D5DB")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.row_dimensions[1].height = 28
    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=col_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = cell_border
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    int_cols = {3, 4, 6, 7, 8}
    for row_idx, rec in enumerate(rows, start=2):
        use_zebra = (row_idx % 2 == 1)
        for col_idx, h in enumerate(headers, start=1):
            val = rec[h]
            c = ws.cell(row=row_idx, column=col_idx, value=val)
            c.font = link_font if (col_idx == 11 and val) else data_font
            c.border = cell_border
            if use_zebra:
                c.fill = zebra_fill
            if col_idx == 2:
                c.alignment = Alignment(horizontal="center", vertical="top")
            elif col_idx in int_cols:
                c.alignment = Alignment(horizontal="right", vertical="top")
                c.number_format = "#,##0"
            elif col_idx == 5:
                c.alignment = Alignment(horizontal="right", vertical="top")
                c.number_format = "0.0"
            elif col_idx == 9:
                c.alignment = Alignment(horizontal="right", vertical="top")
                c.number_format = "0.0%"
            elif col_idx == 11:
                c.alignment = Alignment(horizontal="left", vertical="top")
                # Respect Excel's hard 65,530 hyperlinks-per-worksheet cap so the file opens cleanly
                if val and row_idx <= 65501:
                    c.hyperlink = val
            else:
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, len(rows) + 1)}"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Scrape WTR-LAB novel list pages to Excel.")
    parser.add_argument("--genre", type=int, default=9)
    parser.add_argument("--start-page", type=int, default=1)
    parser.add_argument("--end-page", type=int, default=500)
    parser.add_argument("--workers", type=int, default=6)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--cache", type=Path, default=DEFAULT_CACHE)
    args = parser.parse_args()

    pages_data: dict[int, list[dict]] = {}
    if args.cache.exists():
        with args.cache.open("r", encoding="utf-8") as f:
            for line in f:
                if not line.strip():
                    continue
                obj = json.loads(line)
                pg = int(obj["page"])
                if args.start_page <= pg <= args.end_page and obj.get("series"):
                    pages_data[pg] = obj["series"]
        print(f"Loaded {len(pages_data)} cached pages from {args.cache}")

    missing_pages = [p for p in range(args.start_page, args.end_page + 1) if p not in pages_data]
    print(f"Target pages: {args.start_page}..{args.end_page} | Remaining to fetch: {len(missing_pages)}")

    if missing_pages:
        build_id, pp1 = fetch_build_id(args.genre, missing_pages[0])
        print(f"Initial buildId: {build_id}")
        if missing_pages[0] not in pages_data and pp1 and pp1.get("series"):
            pages_data[missing_pages[0]] = pp1["series"]
            args.cache.parent.mkdir(parents=True, exist_ok=True)
            with args.cache.open("a", encoding="utf-8") as cf:
                cf.write(json.dumps({"page": missing_pages[0], "series": pp1["series"]}, ensure_ascii=False) + "\n")
            missing_pages = missing_pages[1:]

        completed = 0
        t0 = time.time()
        with ThreadPoolExecutor(max_workers=args.workers) as ex:
            futures = {ex.submit(fetch_page_series, args.genre, pg, build_id): pg for pg in missing_pages}
            with args.cache.open("a", encoding="utf-8") as cf:
                for fut in as_completed(futures):
                    pg = futures[fut]
                    try:
                        res_pg, series, new_bid = fut.result()
                        if new_bid:
                            build_id = new_bid
                        pages_data[res_pg] = series
                        cf.write(json.dumps({"page": res_pg, "series": series}, ensure_ascii=False) + "\n")
                        completed += 1
                        if completed % 25 == 0 or completed == len(missing_pages):
                            cf.flush()
                            elapsed = time.time() - t0
                            print(f"Fetched {completed}/{len(missing_pages)} pages ({elapsed:.1f}s)...")
                    except Exception as exc:
                        print(f"ERROR page {pg}: {exc}")

    rows: list[dict] = []
    seen_ids: set[int] = set()
    empty_pages: list[int] = []
    for pg in range(args.start_page, args.end_page + 1):
        items = pages_data.get(pg, [])
        if not items:
            empty_pages.append(pg)
            continue
        for item in items:
            sid = item.get("id")
            if sid is not None:
                if sid in seen_ids:
                    continue
                seen_ids.add(sid)
            rows.append(parse_series_item(item))

    print(f"Total unique novels parsed: {len(rows)} | Empty/missing pages: {len(empty_pages)}")
    if empty_pages:
        print(f"Empty pages sample: {empty_pages[:10]}")

    write_styled_excel(rows, args.output)
    print(f"Saved Excel workbook: {args.output}")


if __name__ == "__main__":
    main()
