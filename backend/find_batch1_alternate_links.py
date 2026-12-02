import json
import os
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from difflib import SequenceMatcher
from urllib.parse import urljoin, urlparse

import openpyxl
import zhconv
from bs4 import BeautifulSoup
from curl_cffi import requests as creq

WORKSPACE = r"E:\Internship\PocketFM"
EXCEL_PATH = os.path.join(WORKSPACE, "Romantasy - Batch 1 (Impact Testing Crawling).xlsx")
MANIFEST_PATH = r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch\batch1_books.json"
RESULTS_PATH = r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch\batch1_verified_results.json"

COMMON_WORDS = {
    "the", "a", "an", "and", "of", "to", "in", "my", "his", "her", "for", "by", "with",
    "is", "was", "on", "at", "from", "into", "that", "this", "she", "he", "they", "it",
    "who", "what", "when", "where", "after", "before", "only", "one", "two", "three",
    "alpha", "luna", "mate", "king", "wolf", "pack", "lycan", "wife", "husband", "story",
    "novel", "book", "chapter", "secret", "love", "life", "years", "later", "true", "fated"
}

PLATFORM_PRIORITY = {
    "FreeWebNovel": 1,
    "Ownnovel": 2,
    "NovelPing": 3,
    "NovelFull": 4,
    "NovelCEO": 5,
    "ixdzs": 1,
    "wfxs": 2,
    "biquge": 3,
}

_thread_local = threading.local()
_save_lock = threading.Lock()


def get_session() -> creq.Session:
    if not hasattr(_thread_local, "session"):
        _thread_local.session = creq.Session(impersonate="chrome")
    return _thread_local.session


def fetch_url(url: str, method: str = "GET", params=None, data=None, timeout: int = 20):
    sess = get_session()
    for attempt in range(2):
        try:
            if method == "POST":
                r = sess.post(url, data=data, timeout=timeout, allow_redirects=True)
            else:
                r = sess.get(url, params=params, timeout=timeout, allow_redirects=True)
            return r
        except Exception:
            if attempt == 0:
                time.sleep(1)
    return None


def norm_en(text: str) -> str:
    text = text.lower()
    text = re.sub(r"\[[^\]]*\]|\([^)]*\)", " ", text)
    text = re.sub(r"[^a-z0-9\s]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def norm_cn(text: str) -> str:
    simplified = zhconv.convert(text, "zh-hans")
    return re.sub(r"[：\:\s！!？\?，,、\-\—《》“”\"'（）\(\)0-9a-zA-Z]+", "", simplified)


def en_similarity(a: str, b: str) -> float:
    na, nb = norm_en(a), norm_en(b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    ratio = SequenceMatcher(None, na, nb).ratio()
    if len(na) >= 12 and len(nb) >= 12:
        if na in nb or nb in na:
            ratio = max(ratio, 0.90)
    return ratio


def gen_en_queries(title: str) -> list[str]:
    cleaned = re.sub(r"\[[^\]]*\]|\([^)]*\)", "", title).strip()
    fixed = (
        cleaned.replace("Fatted ", "Fated ")
        .replace("almightly", "almighty")
        .replace("omge", "omega")
        .replace("  ", " ")
        .strip()
    )
    queries = []
    for cand in [fixed, cleaned]:
        cand = cand.strip(" -:")
        if cand and cand not in queries:
            queries.append(cand)
        for sep in [":", " - "]:
            if sep in cand:
                parts = [p.strip() for p in cand.split(sep) if len(p.strip()) >= 5]
                for part in parts:
                    if part not in queries:
                        queries.append(part)
    return queries[:3]


def extract_keywords_from_synopsis(synopsis: str) -> set[str]:
    if not synopsis:
        return set()
    words = re.findall(r"\b[A-Z][a-z]{2,}\b", synopsis)
    return {w.lower() for w in words if w.lower() not in COMMON_WORDS}


def verify_book_and_ch1(url: str, platform: str):
    """Open book landing page and Chapter 1 to confirm live readability for free crawling."""
    r = fetch_url(url, timeout=20)
    if not r or r.status_code != 200:
        return False, "", "", ""
    html = r.content.decode("utf-8", errors="replace")
    if "Just a moment" in html[:1500]:
        return False, "", "", ""
    soup = BeautifulSoup(html, "html.parser")
    h1_el = soup.find("h1")
    page_title = h1_el.get_text(strip=True) if h1_el else (soup.title.get_text(strip=True) if soup.title else "")
    page_text = soup.get_text(" ", strip=True)

    ch1_url = None
    all_links = [a.get("href", "") for a in soup.find_all("a", href=True)]
    if platform == "ixdzs":
        for href in all_links:
            if "/p1.html" in href:
                ch1_url = urljoin(r.url, href)
                break
        if not ch1_url:
            m = re.search(r"/read/(\d+)/?", r.url)
            if m:
                ch1_url = f"https://ixdzs.tw/read/{m.group(1)}/p1.html"
    elif platform == "wfxs":
        m = re.search(r"/xiaoshuo/(\d+)/?", r.url)
        bid = m.group(1) if m else ""
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if bid and f"/xiaoshuo/{bid}/" in href and ("第1章" in a.get_text() or "第一章" in a.get_text() or "0001" in a.get_text()):
                ch1_url = urljoin(r.url, href)
                break
        if not ch1_url:
            chap_hrefs = [h for h in all_links if bid and f"/xiaoshuo/{bid}/" in h and h.rstrip("/") != f"/xiaoshuo/{bid}"]
            if chap_hrefs:
                ch1_url = urljoin(r.url, chap_hrefs[-1] if len(chap_hrefs) > 12 else chap_hrefs[0])
    elif platform == "biquge":
        m = re.search(r"/book/(\d+)\.html", r.url)
        bid = m.group(1) if m else ""
        chap_hrefs = [h for h in all_links if bid and f"/book/{bid}/" in h and "/0.html" not in h]
        if chap_hrefs:
            ch1_url = urljoin(r.url, chap_hrefs[0])
    elif platform == "Ownnovel":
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
    ch_html = rc.content.decode("utf-8", errors="replace")
    if "Just a moment" in ch_html[:1500]:
        return False, page_title, page_text, ""
    sc = BeautifulSoup(ch_html, "html.parser")
    for tag in sc(["script", "style", "nav", "header", "footer"]):
        tag.decompose()
    ch_body = sc.get_text(" ", strip=True)
    if len(ch_body) < 250:
        return False, page_title, page_text, ""
    low = ch_body.lower()
    if "unlock chapter" in low and "download the app" in low and len(ch_body) < 900:
        return False, page_title, page_text, ""

    return True, page_title, page_text, ch1_url


def search_en_site(site: str, query: str) -> list[tuple]:
    cands = []
    if site == "FreeWebNovel":
        r = fetch_url("https://freewebnovel.com/search", method="POST", data={"searchkey": query}, timeout=15)
        if not r or r.status_code != 200:
            return cands
        soup = BeautifulSoup(r.text, "html.parser")
        for a in soup.select(".li-row .tit a, .col-content h3.tit a"):
            t, href = a.get_text(strip=True), urljoin("https://freewebnovel.com", a.get("href", ""))
            if t and "/novel/" in href:
                cands.append((site, t, href))
    elif site == "Ownnovel":
        r = fetch_url("https://www.ownnovel.com/index.php", params={"s": "so", "module": "book", "keyword": query}, timeout=15)
        if not r or r.status_code != 200:
            return cands
        soup = BeautifulSoup(r.text, "html.parser")
        for a in soup.select("a[href]"):
            href = a.get("href", "")
            if re.match(r"^/[^/]+-\d+/?$", href):
                t = a.get_text(strip=True)
                if t:
                    cands.append((site, t, urljoin("https://www.ownnovel.com", href)))
    elif site == "NovelFull":
        r = fetch_url("https://novelfull.net/search", params={"keyword": query}, timeout=15)
        if not r or r.status_code != 200:
            return cands
        soup = BeautifulSoup(r.text, "html.parser")
        for a in soup.select("h3.truyen-title a"):
            t, href = a.get_text(strip=True), urljoin("https://novelfull.net", a.get("href", ""))
            if t:
                cands.append((site, t, href))
    elif site == "NovelPing":
        r = fetch_url("https://novelping.com/search", params={"keyword": query}, timeout=18)
        if not r or r.status_code != 200:
            return cands
        soup = BeautifulSoup(r.text, "html.parser")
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
        soup = BeautifulSoup(r.text, "html.parser")
        for a in soup.select("a[href*='/novel/']"):
            href = a.get("href", "")
            if "/chapter-" not in href:
                t = a.get_text(strip=True)
                if t:
                    cands.append((site, t, href))
    return cands


def process_cn_item(item: dict) -> dict:
    cn_title = item.get("cn_title", "")
    target_norm = norm_cn(cn_title)
    queries = [cn_title]
    if "：" in cn_title or ":" in cn_title:
        part1 = re.split(r"[：:]", cn_title)[0].strip()
        if len(part1) >= 2:
            queries.append(part1)

    cands = []
    for q in queries:
        r = fetch_url("https://ixdzs.tw/bsearch", params={"q": q}, timeout=12)
        if r and r.status_code == 200:
            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.select("a[href*='/read/']"):
                txt, href = a.get_text(strip=True), a.get("href", "")
                if txt and re.match(r"^/read/\d+/?$", href):
                    cn_cand = norm_cn(txt)
                    if cn_cand == target_norm or (len(cn_cand) >= 3 and (target_norm in cn_cand or cn_cand in target_norm)):
                        cands.append(("ixdzs", txt, urljoin("https://ixdzs.tw", href), cn_cand == target_norm))
        if any(c[3] for c in cands):
            break

    if not any(c[3] for c in cands):
        for q in queries:
            r = fetch_url("https://www.wfxs.tw/s.html", params={"type": "title", "s": q}, timeout=12)
            if r and r.status_code == 200:
                r.encoding = "utf-8"
                soup = BeautifulSoup(r.text, "html.parser")
                for a in soup.select("a[href*='/xiaoshuo/']"):
                    txt, href = a.get_text(strip=True), a.get("href", "")
                    if txt and re.match(r"^/xiaoshuo/\d+/?$", href):
                        cn_cand = norm_cn(txt)
                        if cn_cand == target_norm or (len(cn_cand) >= 3 and (target_norm in cn_cand or cn_cand in target_norm)):
                            cands.append(("wfxs", txt, urljoin("https://www.wfxs.tw", href), cn_cand == target_norm))
            if any(c[3] for c in cands):
                break

    if not any(c[3] for c in cands):
        for q in queries:
            r = fetch_url("https://www.biquge.tw/search/", params={"searchkey": q}, timeout=12)
            if r and r.status_code == 200:
                r.encoding = "utf-8"
                soup = BeautifulSoup(r.text, "html.parser")
                for a in soup.select("a[href*='/book/']"):
                    txt, href = a.get_text(strip=True), a.get("href", "")
                    if txt and re.match(r"^/book/\d+\.html$", href):
                        cn_cand = norm_cn(txt)
                        if cn_cand == target_norm or (len(cn_cand) >= 3 and (target_norm in cn_cand or cn_cand in target_norm)):
                            cands.append(("biquge", txt, urljoin("https://www.biquge.tw", href), cn_cand == target_norm))
            if any(c[3] for c in cands):
                break

    cands.sort(key=lambda x: (not x[3], PLATFORM_PRIORITY.get(x[0], 9)))
    for plat, cand_title, url, is_exact in cands:
        ok, page_h1, _, ch1 = verify_book_and_ch1(url, plat)
        if ok:
            return {
                "row": item["row"],
                "title": item["title"],
                "cn_title": cn_title,
                "lang": "Chinese",
                "matched_url": url,
                "platform": plat,
                "matched_title": page_h1 or cand_title,
                "ch1_verified": ch1,
                "score": 1.0 if is_exact else 0.9,
            }

    return {"row": item["row"], "title": item["title"], "cn_title": cn_title, "lang": "Chinese", "matched_url": None}


def verify_candidates_list(candidates, title, queries, syn_names):
    candidates.sort(key=lambda x: (-round(x[3], 2), PLATFORM_PRIORITY.get(x[0], 9)))
    for plat, cand_title, url, sc in candidates[:5]:
        ok, page_h1, page_text, ch1 = verify_book_and_ch1(url, plat)
        if not ok:
            continue
        h1_sc = max(en_similarity(title, page_h1), max((en_similarity(q, page_h1) for q in queries), default=0.0))
        if h1_sc < 0.78:
            continue
        if h1_sc < 0.88 and syn_names:
            pt_low = page_text.lower()
            name_hits = sum(1 for n in syn_names if n in pt_low)
            if name_hits == 0 and h1_sc < 0.85:
                continue
        return {
            "platform": plat,
            "matched_title": page_h1 or cand_title,
            "matched_url": url,
            "ch1_verified": ch1,
            "score": round(h1_sc, 3),
        }
    return None


def process_en_item(item: dict) -> dict:
    title = item["title"]
    queries = gen_en_queries(title)
    syn_names = extract_keywords_from_synopsis(item.get("synopsis", ""))
    fast_sites = ["FreeWebNovel", "Ownnovel", "NovelFull"]
    slow_sites = ["NovelPing", "NovelCEO"]

    seen_urls = set()
    all_candidates = []

    for q in queries:
        batch_cands = []
        for site in fast_sites:
            for s_name, cand_title, href in search_en_site(site, q):
                if href in seen_urls:
                    continue
                seen_urls.add(href)
                sc = max(en_similarity(title, cand_title), en_similarity(q, cand_title))
                if sc >= 0.78:
                    batch_cands.append((s_name, cand_title, href, sc))
        # Check if fast sites already gave a verified match
        if any(c[3] >= 0.88 for c in batch_cands):
            hit = verify_candidates_list(batch_cands, title, queries, syn_names)
            if hit:
                return {"row": item["row"], "title": title, "lang": "English", **hit}
        all_candidates.extend(batch_cands)

    # Now check NovelPing and NovelCEO on primary queries
    for q in queries[:2]:
        batch_cands = []
        for site in slow_sites:
            for s_name, cand_title, href in search_en_site(site, q):
                if href in seen_urls:
                    continue
                seen_urls.add(href)
                sc = max(en_similarity(title, cand_title), en_similarity(q, cand_title))
                if sc >= 0.78:
                    batch_cands.append((s_name, cand_title, href, sc))
        if any(c[3] >= 0.88 for c in batch_cands):
            hit = verify_candidates_list(batch_cands, title, queries, syn_names)
            if hit:
                return {"row": item["row"], "title": title, "lang": "English", **hit}
        all_candidates.extend(batch_cands)

    # Final verification across any remaining candidates >= 0.78
    if all_candidates:
        hit = verify_candidates_list(all_candidates, title, queries, syn_names)
        if hit:
            return {"row": item["row"], "title": title, "lang": "English", **hit}

    return {"row": item["row"], "title": title, "lang": "English", "matched_url": None}


def process_item(item: dict) -> dict:
    if item["lang"].lower() == "chinese":
        return process_cn_item(item)
    return process_en_item(item)


def main():
    with open(MANIFEST_PATH, "r", encoding="utf-8") as f:
        items = json.load(f)

    # Resume support if RESULTS_PATH already has verified entries
    results = {}
    if os.path.exists(RESULTS_PATH):
        try:
            with open(RESULTS_PATH, "r", encoding="utf-8") as f:
                existing = json.load(f)
                for r in existing:
                    if r.get("matched_url"):
                        results[r["row"]] = r
        except Exception:
            pass

    pending = [it for it in items if it["row"] not in results]
    print(f"Loaded {len(items)} books ({len(results)} cached matches, {len(pending)} to process)...", flush=True)

    with ThreadPoolExecutor(max_workers=3) as ex:
        futures = {ex.submit(process_item, it): it for it in pending}
        done_cnt = 0
        for fut in as_completed(futures):
            done_cnt += 1
            res = fut.result()
            results[res["row"]] = res
            status = f"MATCH [{res.get('platform')}] -> {res.get('matched_url')}" if res.get("matched_url") else "NO MATCH"
            print(f"[{done_cnt:3d}/{len(pending)}] R{res['row']:3d} ({res['lang'][:2]}) {res['title'][:32]:<32} | {status}", flush=True)
            with _save_lock:
                ordered = [results[it["row"]] for it in items if it["row"] in results]
                with open(RESULTS_PATH, "w", encoding="utf-8") as f:
                    json.dump(ordered, f, ensure_ascii=False, indent=2)

    ordered = [results[it["row"]] for it in items]
    with open(RESULTS_PATH, "w", encoding="utf-8") as f:
        json.dump(ordered, f, ensure_ascii=False, indent=2)

    matched = [r for r in ordered if r.get("matched_url")]
    cn_matched = [r for r in matched if r["lang"] == "Chinese"]
    en_matched = [r for r in matched if r["lang"] == "English"]
    print("\n" + "=" * 70)
    print(f"PHASE 1 COMPLETE: {len(matched)}/{len(ordered)} verified alternate links found")
    print(f"  Chinese: {len(cn_matched)}/25")
    print(f"  English: {len(en_matched)}/89")
    print("=" * 70, flush=True)


if __name__ == "__main__":
    main()
