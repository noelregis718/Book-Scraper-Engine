import json
import os
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from difflib import SequenceMatcher
from urllib.parse import urljoin, urlparse

import openpyxl
from bs4 import BeautifulSoup
from curl_cffi import requests as creq

IN_PATH = r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch\fanqie_us_books.json"
OUT_JSON = r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch\fanqie_us_en_results.json"

ALT_EN_TITLES = {
    13: ["After Being Pampered by a Top-Tier Daddy-Type Alpha"],
    16: ["Quick Transmigration: The Villainous Cannon-Fodder Top Is Forced into Love Again"],
    33: ["The Real Young Master Knows How to Reel Them In, and the Wealthy Tycoons Fight to Be His Number One Fan", "The Real Young Master Is a Master Baiter"],
    36: ["Save the Tragic Male Lead? I'd Rather Be a Kept Man!"],
}

PLATFORM_PRIORITY = {
    "Ownnovel": 1,
    "FreeWebNovel": 2,
    "NovelPing": 3,
    "NovelFull": 4,
    "NovelCEO": 5,
}

_thread_local = threading.local()
_save_lock = threading.Lock()


def get_session() -> creq.Session:
    if not hasattr(_thread_local, "session"):
        _thread_local.session = creq.Session(impersonate="chrome")
    return _thread_local.session


def fetch_url(url: str, method: str = "GET", params=None, data=None, timeout: int = 18):
    sess = get_session()
    for attempt in range(2):
        try:
            if method == "POST":
                return sess.post(url, data=data, timeout=timeout, allow_redirects=True)
            return sess.get(url, params=params, timeout=timeout, allow_redirects=True)
        except Exception:
            if attempt == 0:
                time.sleep(1)
    return None


def norm_en(text: str) -> str:
    text = text.lower()
    text = re.sub(r"\[[^\]]*\]|\([^)]*\)", " ", text)
    text = re.sub(r"[^a-z0-9\s]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def en_similarity(a: str, b: str) -> float:
    na, nb = norm_en(a), norm_en(b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    ratio = SequenceMatcher(None, na, nb).ratio()
    if len(na) >= 15 and len(nb) >= 15 and (na in nb or nb in na):
        ratio = max(ratio, 0.90)
    return ratio


def gen_queries(title_en: str, row: int) -> list[str]:
    base_list = [title_en] + ALT_EN_TITLES.get(row, [])
    queries = []
    for t in base_list:
        cleaned = re.sub(r"\[[^\]]*\]|\([^)]*\)", "", t).replace("—", "-").strip()
        for q in [cleaned]:
            q = q.strip(" -:!?")
            if q and q not in queries:
                queries.append(q)
            if ":" in q:
                for p in q.split(":"):
                    p = p.strip(" -:!?")
                    if len(p.split()) >= 3 and p not in queries:
                        queries.append(p)
            if "," in q:
                for p in q.split(","):
                    p = p.strip(" -:!?")
                    if len(p.split()) >= 3 and p not in queries:
                        queries.append(p)
    return queries[:4]


def search_en_site(site: str, query: str) -> list[tuple]:
    cands = []
    if site == "Ownnovel":
        r = fetch_url("https://www.ownnovel.com/index.php", params={"s": "so", "module": "book", "keyword": query}, timeout=15)
        if not r or r.status_code != 200:
            return cands
        soup = BeautifulSoup(r.content.decode("utf-8", "replace"), "html.parser")
        for a in soup.select("a[href]"):
            href = a.get("href", "")
            if re.match(r"^/[^/]+-\d+/?$", href):
                t = a.get_text(strip=True)
                if t:
                    cands.append((site, t, urljoin("https://www.ownnovel.com", href)))
    elif site == "FreeWebNovel":
        r = fetch_url("https://freewebnovel.com/search", method="POST", data={"searchkey": query}, timeout=15)
        if not r or r.status_code != 200:
            return cands
        soup = BeautifulSoup(r.content.decode("utf-8", "replace"), "html.parser")
        for a in soup.select(".li-row .tit a, .col-content h3.tit a"):
            t, href = a.get_text(strip=True), urljoin("https://freewebnovel.com", a.get("href", ""))
            if t and "/novel/" in href:
                cands.append((site, t, href))
    elif site == "NovelFull":
        r = fetch_url("https://novelfull.net/search", params={"keyword": query}, timeout=15)
        if not r or r.status_code != 200:
            return cands
        soup = BeautifulSoup(r.content.decode("utf-8", "replace"), "html.parser")
        for a in soup.select("h3.truyen-title a"):
            t, href = a.get_text(strip=True), urljoin("https://novelfull.net", a.get("href", ""))
            if t:
                cands.append((site, t, href))
    elif site == "NovelPing":
        r = fetch_url("https://novelping.com/search", params={"keyword": query}, timeout=18)
        if not r or r.status_code != 200:
            return cands
        soup = BeautifulSoup(r.content.decode("utf-8", "replace"), "html.parser")
        for a in soup.select("a[href*='/book/']"):
            href = a.get("href", "")
            if "/chapter-" not in href:
                t = a.get_text(strip=True)
                if t:
                    cands.append((site, t, href))
    elif site == "NovelCEO":
        r = fetch_url("https://novelceo.com/search", params={"keyword": query}, timeout=18)
        if not r or r.status_code != 200:
            return cands
        soup = BeautifulSoup(r.content.decode("utf-8", "replace"), "html.parser")
        for a in soup.select("a[href*='/novel/']"):
            href = a.get("href", "")
            if "/chapter-" not in href:
                t = a.get_text(strip=True)
                if t:
                    cands.append((site, t, href))
    return cands


def verify_en_book_and_ch1(url: str, platform: str):
    r = fetch_url(url, timeout=20)
    if not r or r.status_code != 200:
        return False, "", "", ""
    html = r.content.decode("utf-8", "replace")
    if "Just a moment" in html[:1500]:
        return False, "", "", ""
    soup = BeautifulSoup(html, "html.parser")
    h1_el = soup.find("h1")
    page_title = h1_el.get_text(strip=True) if h1_el else (soup.title.get_text(strip=True) if soup.title else "")
    page_text = soup.get_text(" ", strip=True)

    all_links = [a.get("href", "") for a in soup.find_all("a", href=True)]
    ch1_url = None
    if platform == "Ownnovel":
        slug_part = urlparse(r.url).path.strip("/")
        chap_hrefs = [h for h in all_links if slug_part and f"/{slug_part}/" in h and h.endswith(".html")]
        if chap_hrefs:
            ch1_url = urljoin(r.url, chap_hrefs[0])
    else:
        chap_hrefs = [
            h for h in all_links
            if ("chapter" in h.lower() or "chap-" in h.lower())
            and not h.endswith("#")
            and h != r.url
        ]
        for h in chap_hrefs:
            if re.search(r"chapter[-_]0*(1|0)\b|prologue", h, re.I):
                ch1_url = urljoin(r.url, h)
                break
        if not ch1_url and chap_hrefs:
            ch1_url = urljoin(r.url, chap_hrefs[0])

    if not ch1_url:
        return False, page_title, page_text, ""

    rc = fetch_url(ch1_url, timeout=20)
    if not rc or rc.status_code != 200:
        return False, page_title, page_text, ""
    ch_html = rc.content.decode("utf-8", "replace")
    if "Just a moment" in ch_html[:1500]:
        return False, page_title, page_text, ""
    sc = BeautifulSoup(ch_html, "html.parser")
    for tag in sc(["script", "style", "nav", "header", "footer"]):
        tag.decompose()
    ch_body = sc.get_text(" ", strip=True)
    if len(ch_body) < 250:
        return False, page_title, page_text, ""

    return True, page_title, page_text, ch1_url


def process_item(item: dict) -> dict:
    row = item["row"]
    title_en = item["title_en"]
    queries = gen_queries(title_en, row)
    sites = ["Ownnovel", "FreeWebNovel", "NovelPing", "NovelFull", "NovelCEO"]

    seen = set()
    cands = []
    for q in queries:
        for site in sites:
            for s_name, cand_t, href in search_en_site(site, q):
                if href in seen:
                    continue
                seen.add(href)
                sc = max(en_similarity(title_en, cand_t), max((en_similarity(qq, cand_t) for qq in queries), default=0.0))
                if sc >= 0.72:
                    cands.append((s_name, cand_t, href, sc))
        if any(c[3] >= 0.90 for c in cands):
            break

    cands.sort(key=lambda x: (-round(x[3], 2), PLATFORM_PRIORITY.get(x[0], 9)))
    for plat, cand_t, url, sc in cands[:5]:
        ok, page_h1, page_text, ch1 = verify_en_book_and_ch1(url, plat)
        if not ok:
            continue
        h1_sc = max(en_similarity(title_en, page_h1), max((en_similarity(qq, page_h1) for qq in queries), default=0.0))
        if h1_sc >= 0.75:
            return {
                "row": row,
                "title_en": title_en,
                "title_cn": item["title_cn"],
                "matched_url": url,
                "platform": plat,
                "matched_title": page_h1 or cand_t,
                "ch1_verified": ch1,
                "score": round(h1_sc, 3),
            }

    return {
        "row": row,
        "title_en": title_en,
        "title_cn": item["title_cn"],
        "matched_url": None,
    }


def main():
    with open(IN_PATH, "r", encoding="utf-8") as f:
        items = json.load(f)

    print(f"Searching English adapted links for {len(items)} Fanqie titles across Coverage Col D English sites...", flush=True)
    results = {}
    with ThreadPoolExecutor(max_workers=3) as ex:
        futs = {ex.submit(process_item, it): it for it in items}
        done = 0
        for fut in as_completed(futs):
            done += 1
            res = fut.result()
            results[res["row"]] = res
            msg = f"MATCH [{res.get('platform')}] {res.get('matched_title')!r} -> {res.get('matched_url')}" if res.get("matched_url") else "NO MATCH"
            print(f"[{done:2d}/{len(items)}] R{res['row']:2d} {res['title_en'][:36]:<36} | {msg}", flush=True)

    ordered = [results[it["row"]] for it in items]
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(ordered, f, ensure_ascii=False, indent=2)

    hits = [x for x in ordered if x.get("matched_url")]
    print(f"\nDONE: {len(hits)}/{len(ordered)} English adapted links verified.", flush=True)


if __name__ == "__main__":
    main()
