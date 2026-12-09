from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import json
from pathlib import Path
import re
import threading
import time
from typing import Any
from urllib.parse import quote_plus, urljoin

from bs4 import BeautifulSoup
from curl_cffi import requests
import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SOURCE_EXCEL = Path(r"E:\Internship\PocketFM\MoboReader novels.xlsx")
OUT_DIR = Path(r"E:\Internship\PocketFM\MoboReader")
SCRATCH = Path(r"C:\Users\noelr\.gemini\antigravity\brain\44d2a176-1b47-4fe7-b08b-b7ba0d341193\scratch")
STAGE1_CACHE = SCRATCH / "moboreader_stage1_cache.jsonl"

_thread_local = threading.local()
_lock = threading.Lock()


def get_session() -> requests.Session:
    s = getattr(_thread_local, "session", None)
    if s is None:
        s = requests.Session(impersonate="chrome")
        _thread_local.session = s
    return s


def norm_str(t: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(t).lower())


def norm_tokens(text: str) -> set[str]:
    stop = {
        "the", "a", "an", "of", "and", "in", "to", "for", "by", "on", "with", "is",
        "my", "his", "her", "she", "he", "they", "was", "that", "this", "from", "but",
        "not", "you", "are", "all", "one", "out", "into", "when", "what", "who", "will",
        "would", "have", "had", "has", "been", "were", "only", "just", "now", "life", "love",
    }
    return {w for w in re.findall(r"[a-z0-9]+", str(text).lower()) if len(w) >= 3 and w not in stop}


def clean_variants(title: str) -> list[str]:
    out = []
    t0 = title.strip()
    if t0:
        out.append(t0)
    t1 = re.split(r"[:(\[]", t0)[0].strip()
    if len(t1) >= 4 and t1 not in out:
        out.append(t1)
    t2 = re.sub(r"[—–\-]+", " ", t0)
    t2 = re.sub(r"\s+", " ", t2).strip()
    if t2 and t2 not in out:
        out.append(t2)
    return out


def verify_detail_page(url: str, title: str, author: str, desc: str, cut_markers: tuple[str, ...] = ()) -> tuple[bool, dict[str, Any]]:
    s = get_session()
    try:
        r = s.get(url, timeout=16, allow_redirects=True)
        if r.status_code != 200:
            return False, {"status": r.status_code}
        soup = BeautifulSoup(r.text[:250000], "html.parser")
        h1 = soup.find("h1")
        pt_tag = soup.find("title")
        h1_t = h1.get_text(" ", strip=True) if h1 else (pt_tag.get_text(" ", strip=True) if pt_tag else "")
        meta_d = soup.find("meta", attrs={"name": "description"}) or soup.find("meta", attrs={"property": "og:description"})
        meta_txt = meta_d.get("content", "") if meta_d else ""
        full_txt = soup.get_text(" ", strip=True)
        for cut in cut_markers:
            pos = full_txt.find(cut)
            if pos != -1:
                full_txt = full_txt[:pos]
        own_txt = (meta_txt + " " + full_txt[:3500]).lower()

        t_exact = norm_str(title) == norm_str(h1_t) or norm_str(title) in norm_str(h1_t)
        tt = norm_tokens(title)
        ht = norm_tokens(h1_t)
        t_ov = len(tt & ht) / max(1, len(tt))

        au_clean = author.strip().lower()
        au_parts = [p for p in re.findall(r"[a-z0-9]+", au_clean) if len(p) >= 3]
        au_match = bool(au_clean and (au_clean in own_txt or (au_parts and all(re.search(r"\b" + re.escape(p) + r"\b", own_txt) for p in au_parts))))

        bt = norm_tokens(desc[:350])
        ot = norm_tokens(own_txt)
        b_ov = len(bt & ot)
        b_ratio = b_ov / max(1, len(bt))

        ok = (
            (t_exact and (au_match or b_ov >= 8 or (len(bt) == 0 and au_match)))
            or (t_ov >= 0.8 and au_match and b_ov >= 6)
            or (t_ov >= 0.8 and b_ov >= 12 and b_ratio >= 0.35)
        )
        return ok, {
            "status": 200,
            "final_url": str(r.url),
            "h1": h1_t[:80],
            "au_match": au_match,
            "b_ov": b_ov,
            "b_ratio": round(b_ratio, 2),
            "t_ov": round(t_ov, 2),
        }
    except Exception as exc:
        return False, {"err": str(exc)[:100]}


def search_ownnovel(title: str, author: str, desc: str) -> dict[str, Any] | None:
    s = get_session()
    tt = norm_tokens(title)
    for q in clean_variants(title)[:2]:
        try:
            r = s.get(f"https://www.ownnovel.com/index.php?s=so&module=book&keyword={quote_plus(q)}", timeout=14)
            if r.status_code != 200:
                continue
            soup = BeautifulSoup(r.text, "html.parser")
            seen = set()
            for a in soup.select('a[href]'):
                href = a["href"]
                if href.endswith(".html") or not re.search(r"-\d+/?$", href):
                    continue
                full = urljoin("https://www.ownnovel.com", href)
                if full in seen:
                    continue
                seen.add(full)
                at = a.get_text(" ", strip=True)
                if not at:
                    continue
                if len(tt & norm_tokens(at)) / max(1, len(tt)) < 0.7:
                    continue
                ok, info = verify_detail_page(full, title, author, desc, cut_markers=("Latest Chapter", "Chapter List"))
                if ok:
                    return {"url": info["final_url"], "platform": "Ownnovel", "tier": 1, "info": info}
        except Exception:
            continue
    return None


def search_novelfull(title: str, author: str, desc: str) -> dict[str, Any] | None:
    s = get_session()
    tt = norm_tokens(title)
    for q in clean_variants(title)[:2]:
        try:
            r = s.get(f"https://novelfull.com/search?keyword={quote_plus(q)}", timeout=14)
            if r.status_code != 200:
                continue
            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.select(".list-novel h3 a[href], h3.truyen-title a[href]")[:5]:
                at = a.get_text(" ", strip=True)
                if len(tt & norm_tokens(at)) / max(1, len(tt)) < 0.7:
                    continue
                full = urljoin("https://novelfull.com", a["href"])
                ok, info = verify_detail_page(full, title, author, desc, cut_markers=("Chapter list", "LATEST CHAPTER"))
                if ok:
                    return {"url": info["final_url"], "platform": "NovelFull", "tier": 1, "info": info}
        except Exception:
            continue
    return None


def search_novelflow(title: str, author: str, desc: str) -> dict[str, Any] | None:
    s = get_session()
    tt = norm_tokens(title)
    for q in clean_variants(title)[:2]:
        try:
            r = s.get(f"https://www.novelflow.app/search?q={quote_plus(q)}", timeout=14)
            if r.status_code != 200:
                continue
            soup = BeautifulSoup(r.text, "html.parser")
            seen = set()
            for a in soup.select('a[href^="/novel/"]'):
                href = a["href"].split("?")[0]
                if "/chapters/" in href or href in seen:
                    continue
                seen.add(href)
                at = a.get_text(" ", strip=True)
                if not at or len(tt & norm_tokens(at)) / max(1, len(tt)) < 0.7:
                    continue
                full = "https://www.novelflow.app" + href
                ok, info = verify_detail_page(
                    full, title, author, desc,
                    cut_markers=("You May Also Like", "Best Free Novels", "New Free Novels", "Related Novels", "Chapter 1 "),
                )
                if ok:
                    return {"url": info["final_url"], "platform": "NovelFlow", "tier": 2, "info": info}
        except Exception:
            continue
    return None


def search_webnovel(title: str, author: str, desc: str) -> dict[str, Any] | None:
    s = get_session()
    tt = norm_tokens(title)
    for q in clean_variants(title)[:1]:
        try:
            r = s.get(f"https://www.webnovel.com/search?keywords={quote_plus(q)}", timeout=14)
            if r.status_code != 200:
                continue
            soup = BeautifulSoup(r.text, "html.parser")
            seen = set()
            for a in soup.select('a[href*="/book/"]')[:6]:
                href = a["href"]
                at = a.get_text(" ", strip=True)
                if not at or len(tt & norm_tokens(at)) / max(1, len(tt)) < 0.7:
                    continue
                full = urljoin("https://www.webnovel.com", href)
                if full in seen:
                    continue
                seen.add(full)
                ok, info = verify_detail_page(full, title, author, desc, cut_markers=("You may also like", "Reviews"))
                if ok:
                    return {"url": info["final_url"], "platform": "WebNovel", "tier": 3, "info": info}
        except Exception:
            continue
    return None


def process_row(row_num: int, title: str, author: str, desc: str, column_d_only: bool = False) -> dict[str, Any]:
    # Check Column D direct HTTP sites first (Ownnovel, NovelFull), then NovelFlow, then WebNovel
    search_fns = (search_ownnovel, search_novelfull) if column_d_only else (search_ownnovel, search_novelfull, search_novelflow, search_webnovel)
    for fn in search_fns:
        hit = fn(title, author, desc)
        if hit:
            return {"row_num": row_num, "title": title, "author": author, "matched": True, **hit}
    return {"row_num": row_num, "title": title, "author": author, "matched": False}


def write_batch_excel(
    batch_rows: list[dict[str, Any]],
    headers: list[str],
    results_map: dict[int, tuple[str, str]],
    start_row: int,
    end_row: int,
    batch_num: int,
    only_with_links: bool = True,
) -> Path:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_path = OUT_DIR / f"MoboReader_batch_{batch_num:02d}_rows_{start_row}_{end_row}.xlsx"

    base_cols = [c for c in headers if c not in ("Alternative Free Link", "Free Link Notes")]
    new_headers = base_cols + ["Alternative Free Link", "Free Link Notes"]

    rows_to_write: list[dict[str, Any]] = []
    for i, row_dict in enumerate(batch_rows):
        global_idx = start_row + i
        alt_url, alt_note = results_map.get(global_idx, ("", "No verified alternative free link found"))
        if only_with_links and not alt_url:
            continue
        row_copy = dict(row_dict)
        row_copy["Alternative Free Link"] = alt_url
        row_copy["Free Link Notes"] = alt_note
        rows_to_write.append(row_copy)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Batch {batch_num:02d}"

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")
    data_font = Font(name="Calibri", size=10.5, color="111827")
    muted_font = Font(name="Calibri", size=10.5, color="6B7280", italic=True)
    link_font = Font(name="Calibri", size=10.5, color="0563C1", underline="single")
    thin_side = Side(style="thin", color="D1D5DB")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.append(new_headers)
    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(new_headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for i, row_copy in enumerate(rows_to_write):
        alt_url = row_copy["Alternative Free Link"]

        row_values = [
            ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v
            for v in (row_copy.get(col) for col in new_headers)
        ]
        ws.append(row_values)

        excel_row = i + 2
        is_zebra = excel_row % 2 == 1
        for col_idx, col_name in enumerate(new_headers, start=1):
            cell = ws.cell(row=excel_row, column=col_idx)
            cell.border = border
            if is_zebra:
                cell.fill = zebra_fill

            if col_name in ("Book Link", "Alternative Free Link"):
                url = str(row_copy.get(col_name) or "").strip()
                if url:
                    cell.hyperlink = url
                    cell.font = link_font
                else:
                    cell.font = muted_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=False)
            elif col_name in ("Rating", "Chapter Count", "View"):
                cell.font = data_font
                cell.alignment = Alignment(horizontal="right", vertical="top")
                if isinstance(cell.value, int):
                    cell.number_format = "#,##0"
            elif col_name == "Free Link Notes" and not alt_url:
                cell.font = muted_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            else:
                cell.font = data_font
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    col_widths = {
        "Title Name": 34,
        "Author Name": 22,
        "Rating": 10,
        "Chapter Count": 14,
        "View": 14,
        "Keywords": 36,
        "Short Description": 58,
        "Book Link": 48,
        "Genre": 16,
        "Alternative Free Link": 56,
        "Free Link Notes": 50,
    }
    for col_idx, col_name in enumerate(new_headers, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(col_name, 20)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(new_headers))}{max(1, len(rows_to_write) + 1)}"
    wb.save(out_path)
    return out_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Search & verify alternative free links for a MoboReader batch.")
    parser.add_argument("--start-row", type=int, default=1)
    parser.add_argument("--end-row", type=int, default=200)
    parser.add_argument("--workers", type=int, default=14)
    parser.add_argument("--batch-num", type=int, default=0)
    parser.add_argument("--column-d-only", action="store_true")
    args = parser.parse_args()

    wb = openpyxl.load_workbook(SOURCE_EXCEL, read_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    headers = list(next(rows_iter))
    all_rows = [dict(zip(headers, r)) for r in rows_iter if any(r)]
    wb.close()

    start_idx = max(1, args.start_row)
    end_idx = min(len(all_rows), args.end_row)
    batch_num = args.batch_num if args.batch_num > 0 else (((start_idx - 1) // 200) + 1)
    batch_rows = all_rows[start_idx - 1 : end_idx]

    cache: dict[int, dict[str, Any]] = {}
    if STAGE1_CACHE.exists():
        for line in STAGE1_CACHE.read_text(encoding="utf-8").splitlines():
            if line.strip():
                try:
                    rec = json.loads(line)
                    cache[int(rec["row_num"])] = rec
                except Exception:
                    pass

    to_run = []
    for i, r in enumerate(batch_rows):
        rn = start_idx + i
        if rn not in cache:
            to_run.append((rn, str(r.get("Title Name") or "").strip(), str(r.get("Author Name") or "").strip(), str(r.get("Short Description") or "").strip()))

    print(f"Batch {batch_num:02d} (rows {start_idx}..{end_idx}): total={len(batch_rows)}, cached={len(batch_rows)-len(to_run)}, to_scan={len(to_run)}", flush=True)

    if to_run:
        done = 0
        hits = sum(1 for rn in range(start_idx, end_idx + 1) if cache.get(rn, {}).get("matched"))
        with ThreadPoolExecutor(max_workers=args.workers) as pool:
            futs = [pool.submit(process_row, rn, t, a, d, args.column_d_only) for rn, t, a, d in to_run]
            for fut in as_completed(futs):
                rec = fut.result()
                done += 1
                if rec["matched"]:
                    hits += 1
                cache[rec["row_num"]] = rec
                with _lock:
                    with STAGE1_CACHE.open("a", encoding="utf-8") as fh:
                        fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
                if done % 25 == 0 or done == len(to_run):
                    print(f"[stage1] {done}/{len(to_run)} | batch_hits={hits}", flush=True)

    # Print unmatched list for Stage 2 web search
    unmatched = []
    results_map: dict[int, tuple[str, str]] = {}
    for i, r in enumerate(batch_rows):
        rn = start_idx + i
        rec = cache.get(rn, {})
        if rec.get("matched"):
            info = rec.get("info", {})
            plat = rec["platform"]
            note = f"Verified on {plat} (HTTP 200, Title+Author({info.get('au_match')})+Blurb({info.get('b_ov')}) matched)"
            if plat == "WebNovel":
                note += "; initial chapters free / freemium"
            results_map[rn] = (rec["url"], note)
        else:
            unmatched.append({
                "row_num": rn,
                "title": str(r.get("Title Name") or "").strip(),
                "author": str(r.get("Author Name") or "").strip(),
                "desc_snippet": str(r.get("Short Description") or "").replace("\n", " ").strip()[:180],
            })

    unmatched_path = SCRATCH / f"mobo_batch_{batch_num:02d}_unmatched.json"
    unmatched_path.write_text(json.dumps(unmatched, ensure_ascii=False, indent=2), encoding="utf-8")

    out_path = write_batch_excel(batch_rows, headers, results_map, start_idx, end_idx, batch_num)
    print(f"Stage 1 Excel saved: {out_path} | matched={len(results_map)}/{len(batch_rows)} | unmatched={len(unmatched)} ({unmatched_path})", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
