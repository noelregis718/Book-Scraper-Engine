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


def fetch_page_urls(page: int) -> list[str]:
    url = f"https://www.meganovel.com/stories/Fantasy-novels?page={page}"
    for _ in range(3):
        try:
            r = requests.get(url, headers=HEADERS, timeout=20)
            if r.status_code != 200:
                time.sleep(0.5)
                continue
            soup = bs4.BeautifulSoup(r.text, "html.parser")
            bl = soup.select_one("div.book-list")
            if not bl:
                return []
            seen = set()
            out = []
            for a in bl.find_all("a", href=True):
                href = a["href"]
                if href.startswith("/story/") and href not in seen:
                    seen.add(href)
                    out.append("https://www.meganovel.com" + href)
            return out
        except Exception:
            time.sleep(0.5)
    return []


def detect_last_page() -> int:
    r = requests.get("https://www.meganovel.com/stories/Fantasy-novels?page=1", headers=HEADERS, timeout=20)
    r.raise_for_status()
    soup = bs4.BeautifulSoup(r.text, "html.parser")
    max_p = 1
    for a in soup.find_all("a", href=True):
        m = re.search(r"/stories/Fantasy-novels\?page=(\d+)", a["href"])
        if m:
            max_p = max(max_p, int(m.group(1)))
    return max_p


def scrape_story(url: str) -> dict:
    for _ in range(3):
        try:
            r = requests.get(url, headers=HEADERS, timeout=20)
            if r.status_code != 200:
                time.sleep(0.5)
                continue
            soup = bs4.BeautifulSoup(r.text, "html.parser")

            h1 = soup.find("h1")
            title = h1.get_text(" ", strip=True) if h1 else ""

            n18 = soup.select_one(".n18")
            maturity = n18.get_text(" ", strip=True) if n18 else ""

            bib = soup.select_one("div.bib_info")
            bib_txt = bib.get_text(" ", strip=True) if bib else ""
            m_ch = re.search(r"Chapters:\s*([\d,]+)", bib_txt, re.I)
            chapters = int(m_ch.group(1).replace(",", "")) if m_ch else ""

            m_vw = re.search(r"views:\s*([0-9.,]+\s*[KMBkmb]?)", bib_txt, re.I)
            views = m_vw.group(1).replace(" ", "") if m_vw else ""

            intro_el = soup.select_one("p.text_indro")
            intro = intro_el.get_text("\n", strip=True) if intro_el else ""

            tags_el = soup.select_one(".tags")
            if tags_el:
                tag_links = [a.get_text(" ", strip=True) for a in tags_el.find_all("a") if a.get_text(strip=True)]
                tags = ", ".join(tag_links) if tag_links else tags_el.get_text(" ", strip=True)
            else:
                tags = ""

            rate_el = soup.select_one(".rate")
            rating_txt = rate_el.get_text(" ", strip=True) if rate_el else ""
            try:
                rating = float(rating_txt) if rating_txt else ""
            except ValueError:
                rating = rating_txt

            cover_el = soup.select_one(".book_cover")
            cover_txt = cover_el.get_text(" ", strip=True) if cover_el else bib_txt
            m_rev = re.search(r"([\d,]+)\s*reviews?", cover_txt, re.I)
            reviews = int(m_rev.group(1).replace(",", "")) if m_rev else ""

            return {
                "title": title,
                "maturity": maturity,
                "chapters": chapters,
                "views": views,
                "intro": intro,
                "tags": tags,
                "url": url,
                "rating": rating,
                "reviews": reviews,
            }
        except Exception:
            time.sleep(0.5)
    return {
        "title": "", "maturity": "", "chapters": "", "views": "",
        "intro": "", "tags": "", "url": url, "rating": "", "reviews": "",
    }


def main():
    last_page = detect_last_page()
    print(f"Detected last page: {last_page}", flush=True)

    page_results = {}
    with ThreadPoolExecutor(max_workers=8) as ex:
        fut_map = {ex.submit(fetch_page_urls, p): p for p in range(1, last_page + 1)}
        for i, fut in enumerate(as_completed(fut_map), 1):
            p = fut_map[fut]
            page_results[p] = fut.result()
            if i % 20 == 0 or i == last_page:
                print(f"[pages] {i}/{last_page}", flush=True)

    # Check if there are any pages beyond detected last_page
    extra_p = last_page + 1
    while True:
        extra = fetch_page_urls(extra_p)
        if not extra:
            break
        page_results[extra_p] = extra
        extra_p += 1

    ordered_urls = []
    seen_ids = set()
    for p in sorted(page_results.keys()):
        for u in page_results[p]:
            m = re.search(r"_(\d+)$", u)
            bid = m.group(1) if m else u
            if bid not in seen_ids:
                seen_ids.add(bid)
                ordered_urls.append(u)

    print(f"Total unique Fantasy books across {len(page_results)} pages: {len(ordered_urls)}", flush=True)

    details_by_url = {}
    with ThreadPoolExecutor(max_workers=12) as ex:
        fut_map = {ex.submit(scrape_story, u): u for u in ordered_urls}
        for i, fut in enumerate(as_completed(fut_map), 1):
            u = fut_map[fut]
            row = fut.result()
            if row["title"]:
                details_by_url[u] = row
            if i % 100 == 0 or i == len(ordered_urls):
                print(f"[detail] {i}/{len(ordered_urls)} | valid={len(details_by_url)}", flush=True)

    results = [details_by_url[u] for u in ordered_urls if u in details_by_url]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MegaNovel Fantasy"
    cols = ["Book Title", "Maturity Rating", "Chapters", "Views", "Introduction", "Tags", "Book URL", "Ratings", "Reviews"]
    ws.append(cols)

    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(bold=True, color="FFFFFF")
    for c in range(1, len(cols) + 1):
        cell = ws.cell(1, c)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in enumerate(results, start=2):
        vals = [
            row["title"], row["maturity"], row["chapters"], row["views"],
            row["intro"], row["tags"], row["url"], row["rating"], row["reviews"],
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.alignment = Alignment(vertical="top", wrap_text=(c_idx in (5, 6)))
            if c_idx == 7 and val:
                cell.hyperlink = val
                cell.style = "Hyperlink"

    widths = [34, 16, 12, 12, 60, 38, 52, 10, 10]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    out_path = r"E:\Internship\PocketFM\MegaNovel_Fantasy_All.xlsx"
    wb.save(out_path)
    print(f"DONE: saved {len(results)} unique Fantasy books to {out_path}")


if __name__ == "__main__":
    main()
