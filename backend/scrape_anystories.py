from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import json
from pathlib import Path
import re
import sys
import threading
import time
from typing import Any
from urllib.parse import urlencode, urljoin

from bs4 import BeautifulSoup
from curl_cffi import requests
import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_URL = "https://www.anystories.app"
DEFAULT_GENRE_PATH = "romance_68ee0df8716fc476e9e06aed"
DEFAULT_OUTPUT = Path(r"E:\Internship\PocketFM\AnyStories novels.xlsx")
CACHE_DIR = Path(
    r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch"
)
PAGE_CACHE_FILE = CACHE_DIR / "anystories_pages.jsonl"
DETAIL_CACHE_FILE = CACHE_DIR / "anystories_details.jsonl"

HEADERS = {
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": f"{BASE_URL}/",
}

EXCEL_COLUMNS = [
    "Title Name",
    "Words",
    "Views",
    "Chapters",
    "Introduction",
    "Book Link",
    "Keywords",
    "Hot Rating",
]

_thread_local = threading.local()
_cache_lock = threading.Lock()


def get_session() -> requests.Session:
    session = getattr(_thread_local, "session", None)
    if session is None:
        session = requests.Session(impersonate="chrome")
        _thread_local.session = session
    return session


def fetch_html(url: str, max_retries: int = 4) -> str:
    last_err: Exception | None = None
    for attempt in range(max_retries):
        try:
            resp = get_session().get(url, headers=HEADERS, timeout=30)
            if resp.status_code == 200:
                return resp.text
            last_err = RuntimeError(f"HTTP {resp.status_code} for {url}")
            if resp.status_code in (429, 500, 502, 503, 504):
                time.sleep(1.5 * (attempt + 1))
                continue
            raise last_err
        except Exception as exc:
            last_err = exc
            time.sleep(1.2 * (attempt + 1))
    raise RuntimeError(f"Failed fetching {url}: {last_err}")


def build_listing_url(
    genre_path: str,
    gender: str,
    words: str,
    status: str,
    order: str,
    page: int,
) -> str:
    params = urlencode(
        {
            "gender": gender,
            "words": words,
            "status": status,
            "order": order,
            "page": page,
        }
    )
    clean_genre = genre_path.strip("/")
    return f"{BASE_URL}/genre/{clean_genre}?{params}"


def parse_compact_number(raw: str | None) -> int | float | None:
    if not raw:
        return None
    text = raw.strip().replace(",", "").upper()
    m = re.match(r"^([\d.]+)\s*([KMB])?$", text)
    if not m:
        return None
    val = float(m.group(1))
    suffix = m.group(2)
    mult = {"K": 1_000, "M": 1_000_000, "B": 1_000_000_000}.get(suffix or "", 1)
    num = val * mult
    if abs(num - round(num)) < 1e-6:
        return int(round(num))
    return round(num, 2)


def parse_number(value: Any) -> int | float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value) if value.is_integer() else round(value, 2)
    text = str(value).strip()
    if not text:
        return None
    return parse_compact_number(text)


def clean_introduction(raw: str | None) -> str:
    if not raw:
        return ""
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in raw.replace("\r\n", "\n").split("\n")]
    while lines and not lines[0]:
        lines.pop(0)
    while lines and (not lines[-1] or lines[-1].lower() in ("read more", "show more", "less")):
        lines.pop()
    text = "\n".join(line for line in lines if line)
    text = ILLEGAL_CHARACTERS_RE.sub("", text)
    return re.sub(r"(?:\s|\n)*(?:Read More|Show more)$", "", text, flags=re.IGNORECASE).strip()


def parse_listing_page(html: str, page: int) -> dict[str, Any]:
    soup = BeautifulSoup(html, "html.parser")
    books: list[dict[str, Any]] = []
    seen_urls: set[str] = set()

    for article in soup.find_all("article"):
        link_el = article.select_one("h2 a[href]") or article.select_one('a[href*="/book/"]')
        if not link_el:
            continue
        href = (link_el.get("href") or "").strip()
        if "/book/" not in href:
            continue
        book_url = urljoin(BASE_URL, href.split("?")[0])
        if book_url in seen_urls:
            continue
        seen_urls.add(book_url)

        title = link_el.get_text(" ", strip=True)
        preview_el = article.select_one(".line-clamp-3")
        preview_intro = preview_el.get_text(" ", strip=True) if preview_el else ""

        books.append(
            {
                "title": title,
                "url": book_url,
                "preview_intro": preview_intro,
            }
        )

    has_next = bool(soup.select_one(f'a[href*="page={page + 1}"]'))
    return {"books": books, "has_next": has_next}


def parse_detail_page(html: str, url: str, fallback_title: str = "", fallback_intro: str = "") -> dict[str, Any]:
    soup = BeautifulSoup(html, "html.parser")

    h1 = soup.find("h1")
    title = h1.get_text(" ", strip=True) if h1 else fallback_title

    # Extract full Introduction and Keywords scoped to the Introduction container
    intro = ""
    keywords_list: list[str] = []
    intro_container = None
    for heading in soup.find_all(["h2", "h3"]):
        if "Introduction" in heading.get_text(" ", strip=True):
            intro_container = heading.parent
            break

    desc_el = (intro_container.select_one('[itemprop="description"]') if intro_container else None) or soup.select_one('[itemprop="description"]')
    if desc_el:
        for btn in desc_el.select("button"):
            btn.decompose()
        for br in desc_el.find_all("br"):
            br.replace_with("\n")
        intro = clean_introduction(desc_el.get_text("\n"))

    tag_root = intro_container or soup
    for tag_a in tag_root.select('a[href^="/tag/"]'):
        tag_text = tag_a.get_text(" ", strip=True)
        if tag_text and tag_text not in keywords_list:
            keywords_list.append(tag_text)

    # Extract exact unrounded metrics from the primary book RSC payload
    words: int | float | None = None
    views: int | float | None = None
    chapters: int | float | None = None
    hot_rating: int | float | None = None
    rsc_intro = ""
    rsc_tags: list[str] = []

    unescaped = html.replace('\\"', '"').replace("\\\\", "\\")
    book_id = url.rstrip("/").split("/")[-1]
    book_idx = unescaped.find(f'"bookId":"{book_id}"')
    if book_idx == -1:
        book_idx = unescaped.find(f'"title":"{title}"')
    if book_idx != -1:
        # Take the primary book object slice before recommendations
        sub = unescaped[book_idx : book_idx + 8000]

        m_words = re.search(r'"words":(\d+)', sub)
        if m_words:
            words = int(m_words.group(1))

        m_views = re.search(r'"views":(\d+)', sub)
        if m_views:
            views = int(m_views.group(1))

        m_chapters = re.search(r'"chapterCount":(\d+)', sub)
        if m_chapters:
            chapters = int(m_chapters.group(1))

        m_hot = re.search(r'"hot":([\d.]+)', sub)
        if m_hot:
            hot_rating = parse_number(m_hot.group(1))

        if not intro:
            m_desc = re.search(r'"description":"((?:[^"\\]|\\.)*)"', sub)
            if m_desc:
                candidate = m_desc.group(1).replace("\\n", "\n").strip()
                if candidate and not re.match(r"^\$[0-9a-fA-F]+$", candidate):
                    rsc_intro = clean_introduction(candidate)

        m_tags = re.search(r'"tags":\[(.*?)\]', sub)
        if m_tags:
            for tm in re.finditer(r'"tagName":"([^"]+)"', m_tags.group(1)):
                tname = tm.group(1).strip()
                if tname and tname not in rsc_tags:
                    rsc_tags.append(tname)

    # HTML stats bar fallback if any RSC metric is missing
    if words is None or views is None or chapters is None or hot_rating is None:
        stats_text = ""
        for div in soup.find_all("div"):
            txt = div.get_text(" ", strip=True)
            if "Words" in txt and "Chapters" in txt and len(txt) < 300:
                stats_text = txt
                break
        if stats_text:
            if words is None:
                mw = re.search(r"([\d.,]+\s*[KMB]?)\s+Words", stats_text, re.I)
                if mw:
                    words = parse_compact_number(mw.group(1))
            if hot_rating is None:
                mh = re.search(r"([\d.,]+\s*[KMB]?)\s+Hot", stats_text, re.I)
                if mh:
                    hot_rating = parse_compact_number(mh.group(1))
            if views is None:
                mv = re.search(r"([\d.,]+\s*[KMB]?)\s+Views", stats_text, re.I)
                if mv:
                    views = parse_compact_number(mv.group(1))
            if chapters is None:
                mc = re.search(r"([\d.,]+\s*[KMB]?)\s+Chapters", stats_text, re.I)
                if mc:
                    chapters = parse_compact_number(mc.group(1))

    final_intro = intro or rsc_intro or clean_introduction(fallback_intro)
    final_tags = keywords_list or rsc_tags

    return {
        "Title Name": title.strip() or fallback_title.strip(),
        "Words": words,
        "Views": views,
        "Chapters": chapters,
        "Introduction": final_intro,
        "Book Link": url,
        "Keywords": ", ".join(final_tags),
        "Hot Rating": hot_rating,
    }


def load_page_cache() -> dict[str, dict[str, Any]]:
    cache: dict[str, dict[str, Any]] = {}
    if not PAGE_CACHE_FILE.exists():
        return cache
    with PAGE_CACHE_FILE.open("r", encoding="utf-8") as fh:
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


def append_page_cache(key: str, data: dict[str, Any]) -> None:
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    with _cache_lock:
        with PAGE_CACHE_FILE.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps({"key": key, "data": data}, ensure_ascii=False) + "\n")


def load_detail_cache() -> dict[str, dict[str, Any]]:
    cache: dict[str, dict[str, Any]] = {}
    if not DETAIL_CACHE_FILE.exists():
        return cache
    with DETAIL_CACHE_FILE.open("r", encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                rec = json.loads(line)
                cache[rec["Book Link"]] = rec
            except Exception:
                continue
    return cache


def append_detail_cache(record: dict[str, Any]) -> None:
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    with _cache_lock:
        with DETAIL_CACHE_FILE.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(record, ensure_ascii=False) + "\n")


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

    numeric_cols = {"Words", "Views", "Chapters", "Hot Rating"}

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
            elif col_name in numeric_cols:
                cell.font = data_font
                cell.alignment = Alignment(horizontal="right", vertical="top")
                val = cell.value
                if isinstance(val, int):
                    cell.number_format = "#,##0"
                elif isinstance(val, float):
                    cell.number_format = "#,##0.##"
            else:
                cell.font = data_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    col_widths = {
        "Title Name": 38,
        "Words": 14,
        "Views": 14,
        "Chapters": 12,
        "Introduction": 65,
        "Book Link": 58,
        "Keywords": 40,
        "Hot Rating": 14,
    }
    for col_idx, col_name in enumerate(EXCEL_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(col_name, 20)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(EXCEL_COLUMNS))}{max(1, len(merged_rows) + 1)}"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return len(merged_rows)


def main() -> int:
    parser = argparse.ArgumentParser(description="Scrape AnyStories novels into a styled Excel workbook.")
    parser.add_argument("--genre-path", default=DEFAULT_GENRE_PATH)
    parser.add_argument("--gender", default="female")
    parser.add_argument("--words", default="")
    parser.add_argument("--status", default="")
    parser.add_argument("--order", default="score")
    parser.add_argument("--start-page", type=int, default=1)
    parser.add_argument("--end-page", type=int, default=0, help="0 means scrape until empty page")
    parser.add_argument("--workers", type=int, default=12)
    parser.add_argument("--append", action="store_true")
    parser.add_argument("--sheet-name", default="Novels")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()

    page_cache = load_page_cache()
    detail_cache = load_detail_cache()

    ordered_stubs: list[dict[str, Any]] = []
    seen_urls: set[str] = set()

    page = args.start_page
    while True:
        if args.end_page and page > args.end_page:
            break
        cache_key = f"{args.genre_path}|{args.gender}|{args.words}|{args.status}|{args.order}|{page}"
        if cache_key in page_cache:
            page_data = page_cache[cache_key]
        else:
            url = build_listing_url(
                args.genre_path, args.gender, args.words, args.status, args.order, page
            )
            html = fetch_html(url)
            page_data = parse_listing_page(html, page)
            append_page_cache(cache_key, page_data)
            page_cache[cache_key] = page_data

        books = page_data.get("books", [])
        if not books:
            print(f"[listing] page {page}: 0 books found, stopping pagination.", flush=True)
            break

        added = 0
        for b in books:
            if b["url"] not in seen_urls:
                seen_urls.add(b["url"])
                ordered_stubs.append(b)
                added += 1

        print(f"[listing] page {page}: {len(books)} cards ({added} new, total={len(ordered_stubs)})", flush=True)
        page += 1

    to_fetch = [b for b in ordered_stubs if b["url"] not in detail_cache]
    print(f"[details] total stubs={len(ordered_stubs)}, cached={len(ordered_stubs) - len(to_fetch)}, to_fetch={len(to_fetch)}", flush=True)

    if to_fetch:
        done_count = 0
        errors = 0

        def worker(stub: dict[str, Any]) -> dict[str, Any]:
            html = fetch_html(stub["url"])
            return parse_detail_page(
                html,
                stub["url"],
                fallback_title=stub.get("title", ""),
                fallback_intro=stub.get("preview_intro", ""),
            )

        with ThreadPoolExecutor(max_workers=max(1, args.workers)) as pool:
            futures = {pool.submit(worker, stub): stub for stub in to_fetch}
            for fut in as_completed(futures):
                stub = futures[fut]
                done_count += 1
                try:
                    rec = fut.result()
                    detail_cache[stub["url"]] = rec
                    append_detail_cache(rec)
                except Exception as exc:
                    errors += 1
                    print(f"[error] {stub['url']}: {exc}", file=sys.stderr, flush=True)
                if done_count % 50 == 0 or done_count == len(to_fetch):
                    print(f"[details] progress {done_count}/{len(to_fetch)} (errors={errors})", flush=True)

    final_records = [detail_cache[b["url"]] for b in ordered_stubs if b["url"] in detail_cache]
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
