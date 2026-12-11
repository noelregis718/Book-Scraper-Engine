import json
import math
import re
import requests
import bs4
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36"
}


def slugify_title(title: str) -> str:
    s = re.sub(r"[^A-Za-z0-9]+", "-", title).strip("-")
    return s or "book"


def fetch_page(page: int) -> tuple[list[dict], dict]:
    url = "https://www.hinovel.com/genre/Fantasy_27" if page == 1 else f"https://www.hinovel.com/genre/Fantasy_27/{page}"
    r = requests.get(url, headers=HEADERS, timeout=20)
    r.raise_for_status()
    soup = bs4.BeautifulSoup(r.text, "html.parser")
    nd = soup.find("script", id="__NEXT_DATA__")
    if not nd or not nd.string:
        return [], {}
    data = json.loads(nd.string)
    bd = data.get("props", {}).get("pageProps", {}).get("bookData", {})
    return bd.get("list", []) or [], bd.get("paging", {}) or {}


def main():
    p1_list, paging = fetch_page(1)
    count = int(paging.get("count") or len(p1_list))
    limit = int(paging.get("limit") or 20)
    total_pages = math.ceil(count / limit) if limit else 1
    print(f"HiNovel Fantasy_27: count={count}, limit={limit}, total_pages={total_pages}", flush=True)

    all_items = list(p1_list)
    page = 2
    while True:
        lst, _ = fetch_page(page)
        if not lst:
            break
        print(f"[page {page}] items={len(lst)}", flush=True)
        all_items.extend(lst)
        page += 1
        if page > total_pages + 5:
            break

    seen = set()
    rows = []
    for it in all_items:
        bid = it.get("book_id") or it.get("hash_book_id")
        if bid in seen:
            continue
        seen.add(bid)
        title = str(it.get("book_name") or "").strip()
        hbid = str(it.get("hash_book_id") or "").strip()
        book_url = f"https://www.hinovel.com/story/{slugify_title(title)}_{hbid}" if hbid else ""
        labels = it.get("label") or []
        tags = ", ".join(str(x.get("name") or "").strip() for x in labels if isinstance(x, dict) and x.get("name"))
        rows.append({
            "title": title,
            "chapters": it.get("chapters", ""),
            "views": it.get("views", ""),
            "ratings": it.get("avg_score", it.get("score", "")),
            "summary": str(it.get("book_desc") or "").strip(),
            "tags": tags,
            "url": book_url,
        })

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "HiNovel Fantasy"
    cols = ["Title Name", "Chapters", "Views", "Ratings", "Summary", "Tags", "Book URL"]
    ws.append(cols)

    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(bold=True, color="FFFFFF")
    for c_idx in range(1, len(cols) + 1):
        cell = ws.cell(1, c_idx)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in enumerate(rows, start=2):
        vals = [row["title"], row["chapters"], row["views"], row["ratings"], row["summary"], row["tags"], row["url"]]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.alignment = Alignment(vertical="top", wrap_text=(c_idx in (5, 6)))
            if c_idx == 7 and val:
                cell.hyperlink = val
                cell.style = "Hyperlink"

    widths = [34, 12, 12, 10, 60, 38, 48]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    out_path = r"E:\Internship\PocketFM\HiNovel_Fantasy_All.xlsx"
    wb.save(out_path)
    print(f"DONE: saved {len(rows)} unique books to {out_path}")


if __name__ == "__main__":
    main()
