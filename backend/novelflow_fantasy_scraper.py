import json
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests
import bs4
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36"
}


def fetch_listing_page(page: int) -> tuple[list[dict], int]:
    url = "https://www.novelflow.app/stories/fantasy" if page == 1 else f"https://www.novelflow.app/stories/fantasy/{page}"
    for _ in range(3):
        try:
            r = requests.get(url, headers=HEADERS, timeout=20)
            if r.status_code != 200:
                time.sleep(0.5)
                continue
            soup = bs4.BeautifulSoup(r.text, "html.parser")
            nd_el = soup.find("script", id="__NEXT_DATA__")
            if not nd_el or not nd_el.string:
                time.sleep(0.5)
                continue
            nd = json.loads(nd_el.string)
            pp = nd.get("props", {}).get("pageProps", {})
            return pp.get("books", []) or [], int(pp.get("total") or 0)
        except Exception:
            time.sleep(0.5)
    return [], 0


def scrape_detail(card: dict) -> dict:
    slug = str(card.get("slug") or "").strip()
    url = f"https://www.novelflow.app/novel/{slug}"
    for _ in range(3):
        try:
            r = requests.get(url, headers=HEADERS, timeout=20)
            if r.status_code != 200:
                time.sleep(0.5)
                continue
            soup = bs4.BeautifulSoup(r.text, "html.parser")
            nd_el = soup.find("script", id="__NEXT_DATA__")
            if not nd_el or not nd_el.string:
                time.sleep(0.5)
                continue
            nd = json.loads(nd_el.string)
            book = nd.get("props", {}).get("pageProps", {}).get("bookInfo", {}).get("book", {})
            if not book:
                time.sleep(0.5)
                continue

            raw_tags = book.get("tags") or book.get("mapTags") or card.get("mapTags") or []
            tags = ", ".join(str(t.get("tagName") or "").strip() for t in raw_tags if isinstance(t, dict) and t.get("tagName"))
            score = book.get("bookScore", card.get("bookScore", ""))
            try:
                rating = float(score) if score not in ("", None) else ""
            except (ValueError, TypeError):
                rating = score

            return {
                "title": str(book.get("title") or card.get("title") or "").strip(),
                "tags": tags,
                "intro": str(book.get("description") or card.get("description") or "").strip(),
                "chapters": book.get("chapterCount", ""),
                "views": book.get("views", card.get("views", "")),
                "likes": book.get("addBookShelf", ""),
                "rating": rating,
                "url": url,
            }
        except Exception:
            time.sleep(0.5)

    # Fallback to listing card data if detail page failed after retries
    raw_tags = card.get("mapTags") or []
    tags = ", ".join(str(t.get("tagName") or "").strip() for t in raw_tags if isinstance(t, dict) and t.get("tagName"))
    score = card.get("bookScore", "")
    try:
        rating = float(score) if score not in ("", None) else ""
    except (ValueError, TypeError):
        rating = score
    return {
        "title": str(card.get("title") or "").strip(),
        "tags": tags,
        "intro": str(card.get("description") or "").strip(),
        "chapters": "",
        "views": card.get("views", ""),
        "likes": "",
        "rating": rating,
        "url": url,
    }


def main():
    p1_books, total_pages = fetch_listing_page(1)
    print(f"NovelFlow Fantasy: total_pages={total_pages} | page 1 books={len(p1_books)}", flush=True)

    page_books = {1: p1_books}
    with ThreadPoolExecutor(max_workers=10) as ex:
        fut_map = {ex.submit(fetch_listing_page, p): p for p in range(2, total_pages + 1)}
        for i, fut in enumerate(as_completed(fut_map), 1):
            p = fut_map[fut]
            books, _ = fut.result()
            page_books[p] = books
            if i % 25 == 0 or i == total_pages - 1:
                print(f"[pages] {i + 1}/{total_pages}", flush=True)

    ordered_cards = []
    seen = set()
    for p in sorted(page_books.keys()):
        for c in page_books[p]:
            key = c.get("bookSkuId") or c.get("slug")
            if not key or key in seen:
                continue
            seen.add(key)
            ordered_cards.append(c)

    print(f"Total unique Fantasy books across {total_pages} pages: {len(ordered_cards)}", flush=True)

    details_by_slug = {}
    with ThreadPoolExecutor(max_workers=14) as ex:
        fut_map = {ex.submit(scrape_detail, c): c.get("slug") for c in ordered_cards}
        for i, fut in enumerate(as_completed(fut_map), 1):
            slug = fut_map[fut]
            details_by_slug[slug] = fut.result()
            if i % 150 == 0 or i == len(ordered_cards):
                print(f"[detail] {i}/{len(ordered_cards)}", flush=True)

    rows = [details_by_slug[c.get("slug")] for c in ordered_cards if c.get("slug") in details_by_slug]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NovelFlow Fantasy"
    cols = ["Title Name", "Tags", "Introduction", "Chapters", "Views", "Likes", "Rating", "Book URL"]
    ws.append(cols)

    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(bold=True, color="FFFFFF")
    for c_idx in range(1, len(cols) + 1):
        cell = ws.cell(1, c_idx)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in enumerate(rows, start=2):
        vals = [
            row["title"], row["tags"], row["intro"], row["chapters"],
            row["views"], row["likes"], row["rating"], row["url"],
        ]
        for c_idx, val in enumerate(vals, start=1):
            if isinstance(val, str):
                val = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", val)
            cell = ws.cell(r_idx, c_idx, val)
            cell.alignment = Alignment(vertical="top", wrap_text=(c_idx in (2, 3)))
            if c_idx == 8 and val:
                cell.hyperlink = val
                cell.style = "Hyperlink"

    widths = [34, 38, 60, 12, 12, 12, 10, 52]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    out_path = r"E:\Internship\PocketFM\NovelFlow_Fantasy_All.xlsx"
    wb.save(out_path)
    print(f"DONE: saved {len(rows)} unique Fantasy books to {out_path}")


if __name__ == "__main__":
    main()
