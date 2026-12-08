from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import json
import math
from pathlib import Path
import re
import sys
import threading
import time
from typing import Any

from curl_cffi import requests
import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

API_BASE = "https://web-api.joyreadings.com"
SITE_BASE = "https://www.joyread.com"
DEFAULT_OUTPUT = Path(r"E:\Internship\PocketFM\JoyRead novels.xlsx")
CACHE_DIR = Path(
    r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch"
)
LIST_CACHE_FILE = CACHE_DIR / "joyread_pages.jsonl"
DETAIL_CACHE_FILE = CACHE_DIR / "joyread_details.jsonl"

DEFAULT_GENRES = [
    (1, "Fantasy Female"),
    (24, "Dark Romance"),
    (12, "Royal Romance"),
]

EXCEL_COLUMNS = [
    "Book Title",
    "Genre",
    "Introduction Paragraph",
    "Keywords",
    "Book Link",
]

HEADERS = {
    "accept": "application/json, text/plain, */*",
    "accept-language": "en-US,en;q=0.9",
    "origin": SITE_BASE,
    "referer": f"{SITE_BASE}/",
    "x-lang": "en",
    "x-platform": "web",
}

_thread_local = threading.local()
_cache_lock = threading.Lock()


def get_session() -> requests.Session:
    session = getattr(_thread_local, "session", None)
    if session is None:
        session = requests.Session(impersonate="chrome")
        _thread_local.session = session
    return session


def fetch_json(url: str, max_retries: int = 4) -> dict[str, Any]:
    last_err: Exception | None = None
    for attempt in range(max_retries):
        try:
            resp = get_session().get(url, headers=HEADERS, timeout=30)
            if resp.status_code == 200:
                payload = resp.json()
                if payload.get("status") == 200 or "data" in payload:
                    return payload
                last_err = RuntimeError(f"API error {payload.get('status')}: {payload.get('message')} ({url})")
            else:
                last_err = RuntimeError(f"HTTP {resp.status_code} for {url}")
            if resp.status_code in (429, 500, 502, 503, 504):
                time.sleep(1.5 * (attempt + 1))
                continue
        except Exception as exc:
            last_err = exc
            time.sleep(1.2 * (attempt + 1))
    raise RuntimeError(f"Failed fetching {url}: {last_err}")


def slugify_title(title: str) -> str:
    # Matches JoyRead's router URL pattern: remove apostrophes, replace punctuation/spaces with hyphens
    cleaned = re.sub(r"['’`]", "", title)
    cleaned = re.sub(r"[^A-Za-z0-9]+", "-", cleaned)
    return cleaned.strip("-")


def build_book_link(novel_id: int | str, title: str) -> str:
    slug = slugify_title(title)
    if slug:
        return f"{SITE_BASE}/{novel_id}-{slug}"
    return f"{SITE_BASE}/{novel_id}"


def clean_text(raw: Any) -> str:
    if raw is None:
        return ""
    text = str(raw).replace("\r\n", "\n").strip()
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.split("\n")]
    text = "\n".join(line for line in lines if line)
    return ILLEGAL_CHARACTERS_RE.sub("", text).strip()


def load_list_cache() -> dict[str, dict[str, Any]]:
    cache: dict[str, dict[str, Any]] = {}
    if not LIST_CACHE_FILE.exists():
        return cache
    with LIST_CACHE_FILE.open("r", encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                rec = json.loads(line)
                cache[rec["key"]] = rec["data"]
            except Exception:
                continue
    return cache


def append_list_cache(key: str, data: dict[str, Any]) -> None:
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    with _cache_lock:
        with LIST_CACHE_FILE.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps({"key": key, "data": data}, ensure_ascii=False) + "\n")


def load_detail_cache() -> dict[int, dict[str, Any]]:
    cache: dict[int, dict[str, Any]] = {}
    if not DETAIL_CACHE_FILE.exists():
        return cache
    with DETAIL_CACHE_FILE.open("r", encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                rec = json.loads(line)
                cache[int(rec["novel_id"])] = rec
            except Exception:
                continue
    return cache


def append_detail_cache(record: dict[str, Any]) -> None:
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    with _cache_lock:
        with DETAIL_CACHE_FILE.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(record, ensure_ascii=False) + "\n")


def fetch_category_novels(category_id: int, genre_label: str, list_cache: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    per_page = 100
    page = 1
    total_pages = 1
    stubs: list[dict[str, Any]] = []
    seen_ids: set[int] = set()

    while page <= total_pages:
        key = f"cat={category_id}|page={page}|per={per_page}"
        if key in list_cache:
            data = list_cache[key]
        else:
            url = (
                f"{API_BASE}/api/category/novels"
                f"?category={category_id}&page={page}&per_page={per_page}"
                f"&only_completed=0&order_by=hot&z_lang=en"
            )
            payload = fetch_json(url)
            data = payload.get("data") or {}
            append_list_cache(key, data)
            list_cache[key] = data

        total = int(data.get("total") or 0)
        total_pages = max(1, math.ceil(total / per_page)) if total else 1
        items = data.get("list") or []
        if not items:
            break

        for item in items:
            nid = int(item["novel_id"])
            if nid in seen_ids:
                continue
            seen_ids.add(nid)
            stubs.append(
                {
                    "novel_id": nid,
                    "title": item.get("title") or "",
                    "genre": (item.get("category") or {}).get("name") or genre_label,
                    "tags": item.get("tags") or [],
                    "summary": item.get("summary") or "",
                }
            )

        print(
            f"[listing] {genre_label} (cat={category_id}) page {page}/{total_pages}: "
            f"{len(items)} items (total_collected={len(stubs)}/{total})",
            flush=True,
        )
        page += 1

    return stubs


def fetch_novel_detail(stub: dict[str, Any]) -> dict[str, Any]:
    nid = int(stub["novel_id"])
    url = f"{API_BASE}/api/novel/detail?novel_id={nid}&z_lang=en"
    payload = fetch_json(url)
    d = payload.get("data") or {}

    title = clean_text(d.get("title") or stub.get("title") or "")
    genre = clean_text(((d.get("category") or {}).get("name")) or stub.get("genre") or "")
    intro = clean_text(d.get("summary") or stub.get("summary") or "")
    raw_tags = d.get("tags") if isinstance(d.get("tags"), list) and d.get("tags") else stub.get("tags") or []
    tags = [clean_text(t) for t in raw_tags if clean_text(t)]

    return {
        "novel_id": nid,
        "Book Title": title,
        "Genre": genre,
        "Introduction Paragraph": intro,
        "Keywords": ", ".join(tags),
        "Book Link": build_book_link(nid, title),
    }


def write_styled_excel(
    records: list[dict[str, Any]],
    output_path: Path,
    sheet_name: str = "Novels",
    append: bool = False,
) -> int:
    existing_rows: list[dict[str, Any]] = []
    seen_links: set[str] = set()

    if append and output_path.exists():
        wb_old = openpyxl.load_workbook(output_path)
        ws_old = wb_old[sheet_name] if sheet_name in wb_old.sheetnames else wb_old.active
        old_headers = [cell.value for cell in next(ws_old.iter_rows(min_row=1, max_row=1))]
        for row_cells in ws_old.iter_rows(min_row=2, values_only=True):
            if not any(row_cells):
                continue
            row_dict = dict(zip(old_headers, row_cells))
            link = str(row_dict.get("Book Link") or "").strip()
            if link and link in seen_links:
                continue
            if link:
                seen_links.add(link)
            existing_rows.append({col: row_dict.get(col) for col in EXCEL_COLUMNS})
        wb_old.close()

    merged_rows = list(existing_rows)
    for rec in records:
        link = str(rec.get("Book Link") or "").strip()
        if link and link in seen_links:
            continue
        if link:
            seen_links.add(link)
        merged_rows.append(rec)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")
    data_font = Font(name="Calibri", size=10.5, color="111827")
    link_font = Font(name="Calibri", size=10.5, color="0563C1", underline="single")
    thin_side = Side(style="thin", color="D1D5DB")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.append(EXCEL_COLUMNS)
    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(EXCEL_COLUMNS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row_idx, rec in enumerate(merged_rows, start=2):
        row_values = [
            ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v
            for v in (rec.get(col) for col in EXCEL_COLUMNS)
        ]
        ws.append(row_values)
        is_zebra = row_idx % 2 == 1

        for col_idx, col_name in enumerate(EXCEL_COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border
            if is_zebra:
                cell.fill = zebra_fill

            if col_name == "Book Link":
                url = str(rec.get("Book Link") or "").strip()
                if url:
                    cell.hyperlink = url
                cell.font = link_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=False)
            else:
                cell.font = data_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    col_widths = {
        "Book Title": 38,
        "Genre": 20,
        "Introduction Paragraph": 72,
        "Keywords": 42,
        "Book Link": 62,
    }
    for col_idx, col_name in enumerate(EXCEL_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(col_name, 20)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(EXCEL_COLUMNS))}{max(1, len(merged_rows) + 1)}"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return len(merged_rows)


def resolve_target_genres(requested_names: list[str] | None) -> list[tuple[int, str]]:
    if not requested_names:
        return DEFAULT_GENRES
    cats_payload = fetch_json(f"{API_BASE}/api/category?z_lang=en")
    by_lower = {
        str(c["name"]).strip().lower(): (int(c["id"]), str(c["name"]).strip())
        for c in (cats_payload.get("data") or [])
    }
    resolved: list[tuple[int, str]] = []
    for name in requested_names:
        key = name.strip().lower()
        if key not in by_lower:
            raise ValueError(f"Unknown JoyRead genre '{name}'. Available: {[v[1] for v in by_lower.values()]}")
        resolved.append(by_lower[key])
    return resolved


def main() -> int:
    parser = argparse.ArgumentParser(description="Scrape selected JoyRead genres into a styled Excel workbook.")
    parser.add_argument("--genres", nargs="*", help="Exact genre names (default: Fantasy Female, Dark Romance, Royal Romance)")
    parser.add_argument("--workers", type=int, default=16)
    parser.add_argument("--append", action="store_true")
    parser.add_argument("--sheet-name", default="Novels")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()

    target_genres = resolve_target_genres(args.genres)
    list_cache = load_list_cache()
    detail_cache = load_detail_cache()

    ordered_stubs: list[dict[str, Any]] = []
    seen_ids: set[int] = set()

    for cat_id, genre_label in target_genres:
        cat_stubs = fetch_category_novels(cat_id, genre_label, list_cache)
        added = 0
        for s in cat_stubs:
            if s["novel_id"] not in seen_ids:
                seen_ids.add(s["novel_id"])
                ordered_stubs.append(s)
                added += 1
        print(f"[genre] {genre_label}: {added} unique novels queued (running total={len(ordered_stubs)})", flush=True)

    to_fetch = [s for s in ordered_stubs if s["novel_id"] not in detail_cache]
    print(f"[details] total={len(ordered_stubs)}, cached={len(ordered_stubs) - len(to_fetch)}, to_fetch={len(to_fetch)}", flush=True)

    if to_fetch:
        done = 0
        errors = 0
        with ThreadPoolExecutor(max_workers=max(1, args.workers)) as pool:
            futures = {pool.submit(fetch_novel_detail, s): s for s in to_fetch}
            for fut in as_completed(futures):
                stub = futures[fut]
                done += 1
                try:
                    rec = fut.result()
                    detail_cache[stub["novel_id"]] = rec
                    append_detail_cache(rec)
                except Exception as exc:
                    errors += 1
                    print(f"[error] novel_id={stub['novel_id']}: {exc}", file=sys.stderr, flush=True)
                if done % 100 == 0 or done == len(to_fetch):
                    print(f"[details] progress {done}/{len(to_fetch)} (errors={errors})", flush=True)

    final_records = [detail_cache[s["novel_id"]] for s in ordered_stubs if s["novel_id"] in detail_cache]
    total_written = write_styled_excel(
        final_records,
        args.output,
        sheet_name=args.sheet_name,
        append=args.append,
    )
    print(f"[excel] wrote {total_written} rows to {args.output}", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
