"""Scrape MoboReader genre listings and book detail pages into a styled Excel workbook."""

from __future__ import annotations

import argparse
import json
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from urllib.parse import urljoin

from bs4 import BeautifulSoup
from curl_cffi import requests as creq
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ILLEGAL_XL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
BASE_URL = "https://www.moboreader.com"
DEFAULT_OUTPUT = Path(r"E:\Internship\PocketFM\MoboReader novels.xlsx")
CACHE_DIR = Path(r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch")

_thread_local = threading.local()


def get_session() -> creq.Session:
    if not hasattr(_thread_local, "session"):
        _thread_local.session = creq.Session(impersonate="chrome")
    return _thread_local.session


def clean_xl_text(val: object) -> str:
    if val is None:
        return ""
    return ILLEGAL_XL_RE.sub("", str(val)).strip()


def to_int(val: object) -> int:
    try:
        return int(float(str(val).replace(",", "").strip())) if val not in (None, "") else 0
    except (TypeError, ValueError):
        return 0


def to_float(val: object) -> float:
    try:
        return round(float(str(val).strip()), 1) if val not in (None, "") else 0.0
    except (TypeError, ValueError):
        return 0.0


def parse_compact_number(raw: str) -> int:
    """Convert display counts like '104.9K' or '1.2M' into integers."""
    txt = (raw or "").strip().upper().replace(",", "")
    if not txt:
        return 0
    m = re.match(r"^([\d.]+)\s*([KMB])?$", txt)
    if not m:
        return to_int(re.sub(r"[^\d]", "", txt))
    num = float(m.group(1))
    mult = {"K": 1_000, "M": 1_000_000, "B": 1_000_000_000}.get(m.group(2) or "", 1)
    return int(round(num * mult))


def extract_book_id(url: str) -> str:
    m = re.search(r"/bookDetail/(\d+)", str(url or ""), re.I)
    return m.group(1) if m else str(url or "")


def fetch_listing_page(channel: str, genre: str, page: int) -> tuple[int, list[dict], int]:
    """Fetch one MoboReader listing page (?page=N) and parse book cards + detected last page."""
    url = f"{BASE_URL}/Books/{channel}/{genre}?page={page}"
    sess = get_session()
    for attempt in range(4):
        try:
            r = sess.get(url, timeout=25, allow_redirects=True)
            if r.status_code != 200:
                time.sleep(1.5 * (attempt + 1))
                continue
            soup = BeautifulSoup(r.content.decode("utf-8", "replace"), "html.parser")

            max_page = 0
            for b in soup.select("button"):
                bt = b.get_text(strip=True)
                if bt.isdigit():
                    max_page = max(max_page, int(bt))

            cards: list[dict] = []
            seen_urls: set[str] = set()
            for a in soup.select("a[href*='/bookDetail/']"):
                href = urljoin(BASE_URL, a.get("href", "").strip())
                if not href or href in seen_urls:
                    continue
                # Find the card container holding title, author, rating, and preview blurb
                card = a.find_parent("div", class_="item")
                if not card:
                    continue
                seen_urls.add(href)
                t_el = card.select_one("h3.title")
                auth_el = card.select_one("a.classify")
                star_el = card.select_one(".item-star")
                intro_el = card.select_one("p.introduce")
                cards.append({
                    "id": extract_book_id(href),
                    "title": clean_xl_text(t_el.get_text(" ", strip=True) if t_el else ""),
                    "author": clean_xl_text(auth_el.get_text(" ", strip=True) if auth_el else ""),
                    "rating": to_float(star_el.get_text(strip=True) if star_el else ""),
                    "preview_desc": clean_xl_text(intro_el.get_text(" ", strip=True) if intro_el else ""),
                    "book_link": href,
                })

            return page, cards, max_page
        except Exception:
            time.sleep(1.5 * (attempt + 1))
    return page, [], 0


def fetch_book_detail(book_url: str) -> tuple[str, dict]:
    """Fetch a MoboReader book detail page for Chapters, Views, Keywords, and full Description."""
    sess = get_session()
    bid = extract_book_id(book_url)
    for attempt in range(4):
        try:
            r = sess.get(book_url, timeout=25, allow_redirects=True)
            if r.status_code != 200:
                time.sleep(1.5 * (attempt + 1))
                continue
            soup = BeautifulSoup(r.content.decode("utf-8", "replace"), "html.parser")

            h1_el = soup.select_one("h1.title") or soup.find("h1")
            title = clean_xl_text(h1_el.get_text(" ", strip=True) if h1_el else "")

            # Parse Book JSON-LD for reliable author name fallback
            author = ""
            for sc in soup.select('script[type="application/ld+json"]'):
                if not sc.string:
                    continue
                try:
                    ld = json.loads(sc.string)
                    if isinstance(ld, dict) and ld.get("@type") == "ItemList":
                        is_part = ld.get("isPartOf") or {}
                        auth_obj = is_part.get("author") or {}
                        if isinstance(auth_obj, dict) and auth_obj.get("name"):
                            author = clean_xl_text(auth_obj["name"])
                            break
                except Exception:
                    continue

            if not author:
                auth_el = soup.select_one(".info-box .right a[href*='/author/'], .info-box .right .author")
                if auth_el:
                    author = clean_xl_text(auth_el.get_text(" ", strip=True))

            star_el = soup.select_one(".info-box .item-star, .info-box .star-box")
            rating_txt = ""
            if star_el:
                m_rat = re.search(r"(\d+\.\d+)", star_el.get_text(" ", strip=True))
                if m_rat:
                    rating_txt = m_rat.group(1)

            chapters = 0
            views = 0
            for item_div in soup.select(".info-box-bottom .item"):
                txt = item_div.get_text(" ", strip=True)
                strong = item_div.find("strong")
                val_txt = strong.get_text(strip=True) if strong else ""
                if "chapter" in txt.lower():
                    chapters = parse_compact_number(val_txt)
                elif "view" in txt.lower():
                    views = parse_compact_number(val_txt)

            keywords: list[str] = []
            for tag_el in soup.select(".tag-box .tag"):
                kw = clean_xl_text(tag_el.get_text(" ", strip=True))
                if kw and kw not in keywords:
                    keywords.append(kw)

            intro_el = soup.select_one(".intro-box p.introduce-text") or soup.select_one("p.introduce-text")
            short_desc = clean_xl_text(intro_el.get_text("\n", strip=True) if intro_el else "")

            return bid, {
                "id": bid,
                "title": title,
                "author": author,
                "rating": to_float(rating_txt),
                "chapters": chapters,
                "views": views,
                "keywords": ", ".join(keywords),
                "short_desc": short_desc,
                "book_link": book_url,
            }
        except Exception:
            time.sleep(1.5 * (attempt + 1))

    return bid, {}


def build_record(list_item: dict, detail: dict, genre_label: str) -> dict:
    title = detail.get("title") or list_item.get("title") or ""
    author = detail.get("author") or list_item.get("author") or ""
    rating = detail.get("rating") or list_item.get("rating") or 0.0
    desc = detail.get("short_desc") or list_item.get("preview_desc") or ""
    return {
        "Title Name": clean_xl_text(title),
        "Author Name": clean_xl_text(author),
        "Rating": to_float(rating),
        "Chapter Count": to_int(detail.get("chapters")),
        "View": to_int(detail.get("views")),
        "Keywords": clean_xl_text(detail.get("keywords", "")),
        "Short Description": clean_xl_text(desc),
        "Book Link": clean_xl_text(list_item.get("book_link") or detail.get("book_link", "")),
        "Genre": genre_label,
    }


def load_existing_excel_rows(output_path: Path, default_genre: str = "Fantasy") -> tuple[str, list[dict]]:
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
            "Rating": to_float(ws.cell(r, 3).value),
            "Chapter Count": to_int(ws.cell(r, 4).value),
            "View": to_int(ws.cell(r, 5).value),
            "Keywords": clean_xl_text(ws.cell(r, 6).value),
            "Short Description": clean_xl_text(ws.cell(r, 7).value),
            "Book Link": clean_xl_text(book_link),
            "Genre": clean_xl_text(ws.cell(r, 9).value) if has_genre else default_genre,
        })
    return sheet_title, rows


def write_styled_excel(rows: list[dict], output_path: Path, sheet_title: str = "MoboReader Novels") -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title
    ws.views.sheetView[0].showGridLines = True

    headers = [
        "Title Name",
        "Author Name",
        "Rating",
        "Chapter Count",
        "View",
        "Keywords",
        "Short Description",
        "Book Link",
        "Genre",
    ]
    widths = [40, 24, 10, 15, 14, 42, 72, 62, 14]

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

            if col_idx == 3:
                c.alignment = Alignment(horizontal="right", vertical="top")
                c.number_format = "0.0"
            elif col_idx in (4, 5):
                c.alignment = Alignment(horizontal="right", vertical="top")
                c.number_format = "#,##0"
            elif col_idx == 9:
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
    parser = argparse.ArgumentParser(description="Scrape MoboReader genre listings and book details to Excel.")
    parser.add_argument("--channel", default="Women")
    parser.add_argument("--genre", default="Fantasy")
    parser.add_argument("--genre-label", default="")
    parser.add_argument("--start-page", type=int, default=1)
    parser.add_argument("--end-page", type=int, default=61)
    parser.add_argument("--workers", type=int, default=8)
    parser.add_argument("--append", action="store_true", help="Append deduplicated rows into existing --output workbook")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()

    genre_label = args.genre_label.strip() or args.genre
    slug = re.sub(r"[^a-z0-9]+", "_", f"{args.channel}_{args.genre}".lower()).strip("_")
    list_cache = CACHE_DIR / f"moboreader_{slug}_pages.jsonl"
    detail_cache = CACHE_DIR / "moboreader_details.jsonl"

    # Phase 1: Load cached listing pages and fetch remaining listing pages
    pages_data: dict[int, list[dict]] = {}
    if list_cache.exists():
        with list_cache.open("r", encoding="utf-8") as f:
            for line in f:
                if line.strip():
                    obj = json.loads(line)
                    pg = int(obj["page"])
                    if obj.get("items"):
                        pages_data[pg] = obj["items"]

    missing_pages = [p for p in range(args.start_page, args.end_page + 1) if p not in pages_data]
    print(f"MoboReader {args.channel}/{args.genre} | Target pages {args.start_page}..{args.end_page} | Fetch needed: {len(missing_pages)}", flush=True)

    if missing_pages:
        list_cache.parent.mkdir(parents=True, exist_ok=True)
        with ThreadPoolExecutor(max_workers=min(args.workers, len(missing_pages))) as ex:
            futs = {ex.submit(fetch_listing_page, args.channel, args.genre, pg): pg for pg in missing_pages}
            with list_cache.open("a", encoding="utf-8") as lf:
                for fut in as_completed(futs):
                    pg, items, max_pg = fut.result()
                    pages_data[pg] = items
                    lf.write(json.dumps({"page": pg, "max_page": max_pg, "items": items}, ensure_ascii=False) + "\n")
                    print(f"  Listing page {pg}: {len(items)} books (detected max_page={max_pg})", flush=True)

    ordered_items: list[dict] = []
    seen_ids: set[str] = set()
    for pg in range(args.start_page, args.end_page + 1):
        for it in pages_data.get(pg, []):
            bid = str(it.get("id") or "")
            if bid and bid not in seen_ids:
                seen_ids.add(bid)
                ordered_items.append(it)

    # Phase 2: Load cached detail records and fetch missing book details
    details_by_id: dict[str, dict] = {}
    if detail_cache.exists():
        with detail_cache.open("r", encoding="utf-8") as df:
            for line in df:
                if line.strip():
                    obj = json.loads(line)
                    if obj.get("id"):
                        details_by_id[str(obj["id"])] = obj

    pending = [it for it in ordered_items if str(it["id"]) not in details_by_id]
    print(f"Fetching detail pages for {len(pending)}/{len(ordered_items)} books...", flush=True)

    if pending:
        t0 = time.time()
        with ThreadPoolExecutor(max_workers=args.workers) as ex:
            futs = {ex.submit(fetch_book_detail, it["book_link"]): it["id"] for it in pending}
            done = 0
            with detail_cache.open("a", encoding="utf-8") as df:
                for fut in as_completed(futs):
                    bid, det = fut.result()
                    if det:
                        details_by_id[bid] = det
                        df.write(json.dumps(det, ensure_ascii=False) + "\n")
                    done += 1
                    if done % 20 == 0 or done == len(pending):
                        df.flush()
                        print(f"  Details fetched: {done}/{len(pending)} ({time.time() - t0:.1f}s)", flush=True)

    new_rows = [build_record(it, details_by_id.get(str(it["id"]), {}), genre_label) for it in ordered_items]

    sheet_title = "MoboReader Novels"
    combined_rows = new_rows
    if args.append and args.output.exists():
        sheet_title, existing_rows = load_existing_excel_rows(args.output)
        existing_ids = {extract_book_id(r.get("Book Link", "")) for r in existing_rows}
        existing_ids.discard("")
        combined_rows = list(existing_rows)
        added = 0
        skipped = 0
        for nr in new_rows:
            bid = extract_book_id(nr.get("Book Link", ""))
            if bid and bid in existing_ids:
                skipped += 1
                continue
            if bid:
                existing_ids.add(bid)
            combined_rows.append(nr)
            added += 1
        print(f"Merged into '{sheet_title}': kept {len(existing_rows)}, added {added}, skipped {skipped} duplicates.")

    write_styled_excel(combined_rows, args.output, sheet_title=sheet_title)
    print(f"DONE | Saved {len(combined_rows)} rows to {args.output}", flush=True)


if __name__ == "__main__":
    main()
