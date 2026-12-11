import json
import requests
import bs4
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36"
}


def decode_nuxt(arr: list):
    def resolve(idx, depth=0):
        if depth > 25:
            return idx
        v = arr[idx] if isinstance(idx, int) and 0 <= idx < len(arr) else idx
        if isinstance(v, list):
            if len(v) == 2 and v[0] in ("ShallowReactive", "Reactive", "Ref", "ShallowRef") and isinstance(v[1], int):
                return resolve(v[1], depth + 1)
            return [resolve(x, depth + 1) for x in v]
        if isinstance(v, dict):
            return {k: resolve(val, depth + 1) for k, val in v.items()}
        return v

    return resolve(1)


def fetch_page(page: int) -> tuple[list[dict], int]:
    url = f"https://www.tapread.com/genre.html?category_type=1&category_id=2&page={page}"
    r = requests.get(url, headers=HEADERS, timeout=20)
    r.raise_for_status()
    soup = bs4.BeautifulSoup(r.text, "html.parser")
    nd = soup.find("script", id="__NUXT_DATA__")
    if not nd or not nd.string:
        return [], 0
    arr = json.loads(nd.string)
    root = decode_nuxt(arr)
    cd = root.get("data", {}).get("combinedData", {})
    cards = cd.get("cards", []) or []
    total_pages = int(cd.get("totalPages") or 0)
    return cards, total_pages


def main():
    cards_p1, total_pages = fetch_page(1)
    print(f"TapRead Fantasy (category_type=1&category_id=2): totalPages={total_pages} | page 1 cards={len(cards_p1)}", flush=True)

    all_cards = list(cards_p1)
    for p in range(2, total_pages + 1):
        cards, _ = fetch_page(p)
        print(f"[page {p}/{total_pages}] cards={len(cards)}", flush=True)
        all_cards.extend(cards)

    # Deduplicate by book id preserving order
    seen = set()
    rows = []
    for c in all_cards:
        bid = str(c.get("id") or "").strip()
        if not bid or bid in seen:
            continue
        seen.add(bid)
        tags_raw = c.get("tags") or []
        tags = ", ".join(str(t).strip() for t in tags_raw if str(t).strip()) if isinstance(tags_raw, list) else str(tags_raw)
        rows.append({
            "title": str(c.get("title") or "").strip(),
            "views": str(c.get("heat_number") or "").strip(),
            "author": str(c.get("author") or "").strip(),
            "tags": tags,
            "intro": str(c.get("intro") or "").strip(),
            "url": f"https://www.tapread.com/book/detail/{bid}",
        })

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TapRead Fantasy"
    cols = ["Title Name", "Views", "Author Name", "Tags", "Introduction", "Book URL"]
    ws.append(cols)

    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(bold=True, color="FFFFFF")
    for c_idx in range(1, len(cols) + 1):
        cell = ws.cell(1, c_idx)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in enumerate(rows, start=2):
        vals = [row["title"], row["views"], row["author"], row["tags"], row["intro"], row["url"]]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.alignment = Alignment(vertical="top", wrap_text=(c_idx in (4, 5)))
            if c_idx == 6 and val:
                cell.hyperlink = val
                cell.style = "Hyperlink"

    widths = [34, 14, 22, 32, 60, 44]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    out_path = r"E:\Internship\PocketFM\TapRead_Fantasy_All.xlsx"
    wb.save(out_path)
    print(f"DONE: saved {len(rows)} unique books to {out_path}")


if __name__ == "__main__":
    main()
