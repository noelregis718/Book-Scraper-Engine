import re
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests
import bs4
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36"
}

CATEGORIES = [
    "Badboy", "Billionaires", "Bisexual", "Brave", "Bxg", "CEO", "Comedy",
    "Dare to love and hate", "Dominant", "Drama", "Fantasy", "Fated",
    "First love", "Goodgirl", "History", "Horror", "King", "LGBT+",
    "Literature", "Love after marriage", "Love-triangle", "Modern", "Mxb",
    "Mystery", "Paranormal", "Revenge", "Romance", "Sci-fi", "Sweet",
    "Twisted", "Vampire", "Werewolf", "YA&Teenfiction", "short fiction",
    "xuanhuan",
]


def get_session() -> requests.Session:
    s = requests.Session()
    s.headers.update(HEADERS)
    return s


def crawl_category(cat: str) -> list[str]:
    s = get_session()
    encoded = urllib.parse.quote(cat)
    found = []
    seen_in_cat = set()
    page = 1
    while True:
        url = f"https://www.novel-cat.com/browse/{encoded}" if page == 1 else f"https://www.novel-cat.com/browse/{encoded}/{page}"
        try:
            r = s.get(url, timeout=20)
            if r.status_code != 200:
                break
        except Exception:
            break
        soup = bs4.BeautifulSoup(r.text, "html.parser")
        page_links = []
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if "/bookDetail/" in href:
                full = "https://www.novel-cat.com" + href if href.startswith("/") else href
                if full not in seen_in_cat:
                    seen_in_cat.add(full)
                    page_links.append(full)
        if not page_links:
            break
        found.extend(page_links)
        page += 1
        if page > 500:
            break
    return found


def scrape_book_detail(url: str) -> dict:
    for attempt in range(3):
        try:
            r = requests.get(url, headers=HEADERS, timeout=20)
            if r.status_code != 200:
                time.sleep(0.5)
                continue
            soup = bs4.BeautifulSoup(r.text, "html.parser")

            h1 = soup.find("h1")
            title = h1.get_text(" ", strip=True) if h1 else ""
            block = h1.parent.parent if h1 and h1.parent and h1.parent.parent else soup
            parts = [p.strip() for p in block.get_text(" | ", strip=True).split("|") if p.strip()]

            author = ""
            word_count = ""
            rating = ""
            for idx, p in enumerate(parts):
                m_w = re.search(r"([\d,]+)\s*words?\b", p, re.I)
                if m_w and not word_count:
                    word_count = m_w.group(1).replace(",", "")
                    if idx >= 2 and not author:
                        author = parts[1]
                if re.fullmatch(r"\d\.\d", p) and not rating:
                    rating = p
            if not author and len(parts) > 1 and not re.search(r"words?\b", parts[1], re.I):
                author = parts[1]

            intro = ""
            for sel in ["[class*=desc]", "[class*=intro]"]:
                el = soup.select_one(sel)
                if el:
                    txt = el.get_text("\n", strip=True)
                    if len(txt) > len(intro):
                        intro = txt

            tags = ""
            for el in soup.select("[class*=tag]"):
                txt = el.get_text(" ", strip=True)
                if "#" in txt and "NovelCat" not in txt:
                    cleaned = re.sub(r"^Tags\s*", "", txt, flags=re.I).strip()
                    tag_list = [t.strip() for t in cleaned.split("#") if t.strip()]
                    if tag_list:
                        tags = ", ".join(tag_list)
                        break

            return {
                "title": title,
                "author": author,
                "rating": float(rating) if rating else "",
                "intro": intro,
                "tags": tags,
                "url": url,
                "word_count": int(word_count) if word_count.isdigit() else word_count,
            }
        except Exception:
            time.sleep(0.5)
    return {"title": "", "author": "", "rating": "", "intro": "", "tags": "", "url": url, "word_count": ""}


def main():
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--category", default="Fantasy")
    parser.add_argument("--output", default=r"E:\Internship\PocketFM\NovelCat_Fantasy_All.xlsx")
    args = parser.parse_args()

    links = crawl_category(args.category)
    unique_by_id = {}
    ordered_urls = []
    for u in links:
        m = re.search(r"/bookDetail/(\d+)/", u)
        bid = m.group(1) if m else u
        if bid not in unique_by_id:
            unique_by_id[bid] = u
            ordered_urls.append(u)

    print(f"[{args.category}] Total unique books across all pages: {len(ordered_urls)}", flush=True)

    results_by_url = {}
    with ThreadPoolExecutor(max_workers=10) as ex:
        fut_map = {ex.submit(scrape_book_detail, u): u for u in ordered_urls}
        for i, fut in enumerate(as_completed(fut_map), 1):
            u = fut_map[fut]
            row = fut.result()
            if row["title"]:
                results_by_url[u] = row
            if i % 10 == 0 or i == len(ordered_urls):
                print(f"[detail] {i}/{len(ordered_urls)} | valid={len(results_by_url)}", flush=True)

    results = [results_by_url[u] for u in ordered_urls if u in results_by_url]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"NovelCat {args.category}"
    cols = ["Book Title", "Author Name", "Ratings", "Introduction", "Tags", "Book URL", "Word Count"]
    ws.append(cols)

    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(bold=True, color="FFFFFF")
    for c in range(1, len(cols) + 1):
        cell = ws.cell(1, c)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in enumerate(results, start=2):
        vals = [row["title"], row["author"], row["rating"], row["intro"], row["tags"], row["url"], row["word_count"]]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.alignment = Alignment(vertical="top", wrap_text=(c_idx in (4, 5)))
            if c_idx == 6 and val:
                cell.hyperlink = val
                cell.style = "Hyperlink"

    widths = [34, 22, 10, 60, 38, 52, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    wb.save(args.output)
    print(f"DONE: saved {len(results)} unique books to {args.output}")


if __name__ == "__main__":
    main()
