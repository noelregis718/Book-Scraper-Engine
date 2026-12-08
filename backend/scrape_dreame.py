"""Scrape Dreame genre listing and book detail metadata into a formatted Excel workbook."""

from __future__ import annotations

import argparse
import json
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

from bs4 import BeautifulSoup
from curl_cffi import requests as creq
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ILLEGAL_XL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
DEFAULT_OUTPUT = Path(r"E:\Internship\PocketFM\Dreame novels.xlsx")
DEFAULT_LIST_CACHE = Path(
    r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch\dreame_1_fantasy_pages.jsonl"
)
DEFAULT_DETAIL_CACHE = Path(
    r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch\dreame_1_fantasy_details.jsonl"
)

_thread_local = threading.local()


def get_session() -> creq.Session:
    if not hasattr(_thread_local, "session"):
        _thread_local.session = creq.Session(impersonate="chrome")
    return _thread_local.session


def clean_xl_text(val: object) -> str:
    """Strip XML-illegal control characters and outer whitespace."""
    if val is None:
        return ""
    return ILLEGAL_XL_RE.sub("", str(val)).strip()


def to_int(val: object) -> int:
    try:
        return int(float(val)) if val not in (None, "") else 0
    except (TypeError, ValueError):
        return 0


def format_maturity_rating(raw_rating: object) -> str:
    """Format Dreame numeric c_rating (e.g. '16' -> '16+', '0' -> 'All')."""
    txt = str(raw_rating or "").strip()
    if not txt:
        return ""
    if txt == "0":
        return "All"
    if txt.isdigit():
        return f"{txt}+"
    return txt


def make_slug(title: str) -> str:
    """Match Dreame's exact canonical slug rule (replace each non-alnum char with '-' without collapsing)."""
    return re.sub(r"[^a-z0-9]", "-", (title or "").lower())


def extract_next_data_from_html(html: str) -> tuple[str, dict]:
    soup = BeautifulSoup(html, "html.parser")
    nd = soup.select_one("script#__NEXT_DATA__")
    if not nd or not nd.string:
        raise RuntimeError("Missing #__NEXT_DATA__ in HTML response")
    payload = json.loads(nd.string)
    return payload["buildId"], payload.get("props", {}).get("pageProps", {})


def fetch_genre_html_props(genre_slug: str, page: int = 1) -> tuple[str, dict]:
    url = f"https://www.dreame.com/all-genres/{genre_slug}.html?page={page}"
    sess = get_session()
    for attempt in range(4):
        try:
            res = sess.get(url, timeout=25)
            if res.status_code == 200:
                return extract_next_data_from_html(res.content.decode("utf-8", "replace"))
            time.sleep(1.5 * (attempt + 1))
        except Exception:
            time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"Failed to load Dreame genre HTML: {url}")


def fetch_genre_page(genre_slug: str, page: int, build_id: str) -> tuple[int, list[dict], int, str | None]:
    """Fetch one Dreame genre listing page via _next/data JSON (with HTML fallback)."""
    nd_url = f"https://www.dreame.com/_next/data/{build_id}/en/all-genres/{genre_slug}.json?page={page}"
    sess = get_session()
    for attempt in range(4):
        try:
            res = sess.get(nd_url, timeout=25)
            if res.status_code == 200:
                gd = res.json().get("pageProps", {}).get("genreData", {})
                return page, gd.get("list", []), to_int(gd.get("total")), None
            if res.status_code == 404:
                new_bid, pp = fetch_genre_html_props(genre_slug, page)
                gd = pp.get("genreData", {})
                return page, gd.get("list", []), to_int(gd.get("total")), new_bid
            if res.status_code in (429, 500, 502, 503, 504):
                time.sleep(2.0 * (attempt + 1))
                continue
        except Exception:
            time.sleep(1.5 * (attempt + 1))

    new_bid, pp = fetch_genre_html_props(genre_slug, page)
    gd = pp.get("genreData", {})
    return page, gd.get("list", []), to_int(gd.get("total")), new_bid


def fetch_book_detail(book_id: int, build_id: str) -> tuple[int, dict, str | None]:
    """Fetch Dreame story detail JSON to retrieve Maturity Rating Age (c_rating) & metadata."""
    nd_url = f"https://www.dreame.com/_next/data/{build_id}/en/story/{book_id}.json"
    html_url = f"https://www.dreame.com/story/{book_id}"
    sess = get_session()
    for attempt in range(4):
        try:
            res = sess.get(nd_url, timeout=25)
            if res.status_code == 200:
                novel = res.json().get("pageProps", {}).get("novelInfo", {}).get("novel", {})
                if novel:
                    return book_id, novel, None
            if res.status_code == 404:
                hr = sess.get(html_url, timeout=25)
                if hr.status_code == 200:
                    new_bid, pp = extract_next_data_from_html(hr.content.decode("utf-8", "replace"))
                    return book_id, pp.get("novelInfo", {}).get("novel", {}), new_bid
            if res.status_code in (429, 500, 502, 503, 504):
                time.sleep(2.0 * (attempt + 1))
                continue
        except Exception:
            time.sleep(1.5 * (attempt + 1))

    hr = sess.get(html_url, timeout=25)
    if hr.status_code == 200:
        new_bid, pp = extract_next_data_from_html(hr.content.decode("utf-8", "replace"))
        return book_id, pp.get("novelInfo", {}).get("novel", {}), new_bid
    return book_id, {}, None


def build_record(list_item: dict, detail: dict, genre_label: str = "") -> dict:
    """Merge listing item and story detail dict into clean workbook columns."""
    bid = to_int(list_item.get("id") or detail.get("id"))
    title = clean_xl_text(detail.get("name") or list_item.get("name"))
    author = clean_xl_text(detail.get("author_name") or list_item.get("author_name"))

    # Listing tags come as [{'name': ...}], detail uses 'tag': [{'tag_name': ...}]
    raw_tags = list_item.get("tags") or detail.get("tag") or []
    kw_list: list[str] = []
    for t in raw_tags:
        if isinstance(t, dict):
            nm = clean_xl_text(t.get("name") or t.get("tag_name"))
        else:
            nm = clean_xl_text(t)
        if nm and nm not in kw_list:
            kw_list.append(nm)

    reads = to_int(list_item.get("read_num") or detail.get("read_num"))
    followers = to_int(detail.get("follow_num") or detail.get("collection_num") or detail.get("collect_count"))
    maturity = format_maturity_rating(detail.get("c_rating"))
    blurb = clean_xl_text(detail.get("descr") or list_item.get("descr"))

    slug = make_slug(title)
    book_link = f"https://www.dreame.com/story/{bid}-{slug}" if slug else f"https://www.dreame.com/story/{bid}"

    return {
        "Title Name": title,
        "Author Name": author,
        "Reads": reads,
        "Maturity Rating Age": maturity,
        "Followers": followers,
        "Keywords": ", ".join(kw_list),
        "Blurb": blurb,
        "Book Link": book_link,
        "Genre": genre_label,
    }


def extract_story_id_from_url(url: str) -> int | None:
    m = re.search(r"/story/(\d+)", str(url or ""))
    return int(m.group(1)) if m else None


def load_existing_excel_rows(output_path: Path, default_genre: str = "Fantasy") -> tuple[str, list[dict]]:
    """Read existing records from an earlier Dreame workbook so new genres can append cleanly."""
    wb = openpyxl.load_workbook(output_path, data_only=True)
    ws = wb.active
    sheet_title = ws.title
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    has_genre = "Genre" in headers
    rows: list[dict] = []
    for r in range(2, ws.max_row + 1):
        title = ws.cell(r, 1).value
        if not title:
            continue
        link_cell = ws.cell(r, 8)
        book_link = link_cell.hyperlink.target if link_cell.hyperlink else (link_cell.value or "")
        rows.append({
            "Title Name": clean_xl_text(title),
            "Author Name": clean_xl_text(ws.cell(r, 2).value),
            "Reads": to_int(ws.cell(r, 3).value),
            "Maturity Rating Age": clean_xl_text(ws.cell(r, 4).value),
            "Followers": to_int(ws.cell(r, 5).value),
            "Keywords": clean_xl_text(ws.cell(r, 6).value),
            "Blurb": clean_xl_text(ws.cell(r, 7).value),
            "Book Link": clean_xl_text(book_link),
            "Genre": clean_xl_text(ws.cell(r, 9).value) if has_genre else default_genre,
        })
    return sheet_title, rows


def write_styled_excel(rows: list[dict], output_path: Path, sheet_title: str = "Dreame Fantasy") -> None:
    """Write parsed Dreame records to a formatted Excel workbook."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title
    ws.views.sheetView[0].showGridLines = True

    headers = [
        "Title Name",
        "Author Name",
        "Reads",
        "Maturity Rating Age",
        "Followers",
        "Keywords",
        "Blurb",
        "Book Link",
        "Genre",
    ]
    widths = [40, 24, 14, 20, 14, 42, 72, 58, 16]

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

    for row_idx, rec in enumerate(rows, start=2):
        use_zebra = (row_idx % 2 == 1)
        for col_idx, h in enumerate(headers, start=1):
            val = rec.get(h, "")
            c = ws.cell(row=row_idx, column=col_idx, value=val)
            c.font = link_font if (col_idx == 8 and val) else data_font
            c.border = cell_border
            if use_zebra:
                c.fill = zebra_fill

            if col_idx in (3, 5):
                c.alignment = Alignment(horizontal="right", vertical="top")
                c.number_format = "#,##0"
            elif col_idx in (4, 9):
                c.alignment = Alignment(horizontal="center", vertical="top")
            elif col_idx == 8:
                c.alignment = Alignment(horizontal="left", vertical="top")
                if val and row_idx <= 65501:
                    c.hyperlink = val
            else:
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, len(rows) + 1)}"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Scrape Dreame genre listing and book metadata to Excel.")
    parser.add_argument("--genre-slug", default="1-fantasy", help="Dreame URL genre slug (e.g. 1-fantasy)")
    parser.add_argument("--genre-label", default="", help="Genre label written to Column I (e.g. Fantasy, Romantasy)")
    parser.add_argument("--append", action="store_true", help="Append deduplicated rows into existing --output workbook")
    parser.add_argument("--start-page", type=int, default=1)
    parser.add_argument("--end-page", type=int, default=50, help="Max listing pages; stops automatically when pages repeat/empty")
    parser.add_argument("--workers", type=int, default=6)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--list-cache", type=Path, default=None)
    parser.add_argument("--detail-cache", type=Path, default=DEFAULT_DETAIL_CACHE)
    args = parser.parse_args()

    genre_label = args.genre_label.strip() or (
        "Romantasy" if "romance" in args.genre_slug.lower() else args.genre_slug.split("-", 1)[-1].title()
    )
    list_cache = args.list_cache or DEFAULT_LIST_CACHE.with_name(
        f"dreame_{re.sub(r'[^a-z0-9]+', '_', args.genre_slug.lower())}_pages.jsonl"
    )

    # Phase 1: Collect unique listing pages sequentially until end-page or duplicate/clamped tail page
    build_id, pp1 = fetch_genre_html_props(args.genre_slug, args.start_page)
    print(f"Dreame buildId: {build_id} | Target: {args.genre_slug} ({genre_label})", flush=True)

    ordered_items: list[dict] = []
    seen_ids: set[int] = set()
    list_cache.parent.mkdir(parents=True, exist_ok=True)

    with list_cache.open("w", encoding="utf-8") as lf:
        for pg in range(args.start_page, args.end_page + 1):
            if pg == args.start_page and pp1.get("genreData"):
                gd = pp1["genreData"]
                items = gd.get("list", [])
                total = to_int(gd.get("total"))
            else:
                _, items, total, new_bid = fetch_genre_page(args.genre_slug, pg, build_id)
                if new_bid:
                    build_id = new_bid

            if not items:
                print(f"Page {pg}: empty list -> stopping pagination.", flush=True)
                break

            new_items = []
            for it in items:
                bid = to_int(it.get("id"))
                if bid and bid not in seen_ids:
                    seen_ids.add(bid)
                    new_items.append(it)

            if not new_items:
                print(f"Page {pg}: 0 new books (clamped repeat of earlier page) -> stopping pagination.", flush=True)
                break

            ordered_items.extend(new_items)
            lf.write(json.dumps({"page": pg, "total": total, "items": new_items}, ensure_ascii=False) + "\n")
            print(f"Page {pg:2d}: +{len(new_items):2d} new books (unique total: {len(ordered_items)}, reported total: {total})", flush=True)

    # Phase 2: Load detail cache and fetch /story/{id}.json concurrently for maturity rating age & followers
    details_by_id: dict[int, dict] = {}
    if args.detail_cache.exists():
        with args.detail_cache.open("r", encoding="utf-8") as df:
            for line in df:
                if line.strip():
                    obj = json.loads(line)
                    if obj.get("id") and obj.get("novel"):
                        details_by_id[int(obj["id"])] = obj["novel"]

    pending_ids = [to_int(it["id"]) for it in ordered_items if to_int(it["id"]) not in details_by_id]
    print(f"\nFetching detail pages for {len(pending_ids)} books ({len(details_by_id)} cached)...", flush=True)

    if pending_ids:
        t0 = time.time()
        with ThreadPoolExecutor(max_workers=args.workers) as ex:
            futs = {ex.submit(fetch_book_detail, bid, build_id): bid for bid in pending_ids}
            done = 0
            with args.detail_cache.open("a", encoding="utf-8") as df:
                for fut in as_completed(futs):
                    bid = futs[fut]
                    try:
                        res_id, novel, new_bid = fut.result()
                        if new_bid:
                            build_id = new_bid
                        details_by_id[res_id] = novel
                        df.write(json.dumps({"id": res_id, "novel": novel}, ensure_ascii=False) + "\n")
                        done += 1
                        if done % 25 == 0 or done == len(pending_ids):
                            df.flush()
                            print(f"  Fetched {done}/{len(pending_ids)} details ({time.time() - t0:.1f}s)...", flush=True)
                    except Exception as exc:
                        print(f"  ERROR book {bid}: {exc}", flush=True)

    new_rows = [build_record(it, details_by_id.get(to_int(it["id"]), {}), genre_label=genre_label) for it in ordered_items]

    sheet_title = "Dreame Novels"
    combined_rows = new_rows
    if args.append and args.output.exists():
        sheet_title, existing_rows = load_existing_excel_rows(args.output)
        existing_ids = {extract_story_id_from_url(r.get("Book Link", "")) for r in existing_rows}
        existing_ids.discard(None)
        added = 0
        skipped_dups = 0
        combined_rows = list(existing_rows)
        for nr in new_rows:
            sid = extract_story_id_from_url(nr.get("Book Link", ""))
            if sid and sid in existing_ids:
                skipped_dups += 1
                continue
            if sid:
                existing_ids.add(sid)
            combined_rows.append(nr)
            added += 1
        print(f"Merged into existing '{sheet_title}': kept {len(existing_rows)}, added {added} new, skipped {skipped_dups} duplicates.")

    write_styled_excel(combined_rows, args.output, sheet_title=sheet_title)
    print(f"\nDONE | Total rows in workbook: {len(combined_rows)} | Saved: {args.output}", flush=True)


if __name__ == "__main__":
    main()
