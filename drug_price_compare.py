#!/usr/bin/env python3
"""
DrugRegDB Composition → Cheapest-Price Comparison
=============================================

Steps per drug:
  1. Look up the drug on DrugRegDB → get its Komposisi (active ingredients)
  2. Search DrugRegDB for all products with the same Komposisi (substitutes)
  3. For each substitute, query a pharmacy for live prices
  4. Pick the cheapest and compare to what we currently pay

Output: comparison_report.xlsx
Cache:  .cache/ (JSON files, keyed by search query / product ID)

Usage:
  python3 drug_price_compare.py              # top 10 by total spend
  python3 drug_price_compare.py --top 50     # top 50
  python3 drug_price_compare.py --top 0      # all
  python3 drug_price_compare.py --clear-cache
"""
from __future__ import annotations

import argparse
import hashlib
import json
import logging
import os
import re
import time
import zipfile
from pathlib import Path

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from pharmacy_sources import cheapest_price

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
DRUGDB_BASE = "https://cekbpom.pom.go.id"
DRUGDB_LIST_URL = DRUGDB_BASE + "/produk-dt/all"
DRUGDB_DETAIL_URL = DRUGDB_BASE + "/produk/{product_id}/{app_id}/detail"
XLSX_PATH = Path("medicine.xlsx")
REPORT_PATH = Path("comparison_report.xlsx")
CACHE_DIR = Path(".cache")
SLEEP_DRUGDB = 0.6   # seconds between DrugRegDB calls
SLEEP_PHARM = 0.5  # seconds between pharmacy calls

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

UA = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)

# ---------------------------------------------------------------------------
# Cache helpers
# ---------------------------------------------------------------------------
CACHE_DIR.mkdir(exist_ok=True)


def _cache_key(s: str) -> str:
    return hashlib.md5(s.encode()).hexdigest()


_MISS = object()  # sentinel for "not in cache"
_EMPTY_SENTINEL = {"__empty__": True}  # stored when result is None/empty


import threading
_cache_lock = threading.Lock()

def cache_get(key: str):
    """Return cached value, or _MISS if not cached."""
    p = CACHE_DIR / f"{_cache_key(key)}.json"
    with _cache_lock:
        if not p.exists():
            return _MISS
        data = json.loads(p.read_text())
    if data == _EMPTY_SENTINEL:
        return None  # cached "no result"
    return data


def cache_set(key: str, value):
    p = CACHE_DIR / f"{_cache_key(key)}.json"
    stored = _EMPTY_SENTINEL if value is None else value
    with _cache_lock:
        p.write_text(json.dumps(stored, ensure_ascii=False))


# ---------------------------------------------------------------------------
# 1. Load xlsx
# ---------------------------------------------------------------------------

def load_drugs(path: Path, top_n: int) -> list[dict]:
    """Parse medicine.xlsx using openpyxl for robust reading."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
        
    header = rows[0]
    log.info("Columns: %s", header)

    drugs = []
    for row in rows[1:]:
        if not row or len(row) < 4 or not row[0]:
            continue
        try:
            total_str = str(row[3]).replace(",", "")
            avg_str = str(row[2]).replace(",", "")
            total = float(total_str)
            avg = float(avg_str)
            
            pack_size = None
            if len(row) > 4 and row[4] is not None:
                ps_str = str(row[4]).replace(",", "").strip()
                if ps_str:
                    pack_size = float(ps_str)
                    
            drugs.append({
                "name": str(row[0]).strip(), 
                "avg_price": avg, 
                "total_value": total, 
                "pack_size_override": pack_size
            })
        except (ValueError, TypeError):
            continue

    drugs.sort(key=lambda d: d["total_value"], reverse=True)

    if top_n and top_n > 0:
        drugs = drugs[:top_n]
    log.info("Loaded %d drugs (top %s by total value)", len(drugs), top_n or "all")
    return drugs


# ---------------------------------------------------------------------------
# 2. regulatory DB session
# ---------------------------------------------------------------------------

def drugdb_session() -> tuple[requests.Session, str]:
    """GET the all-produk page, return (session_with_cookies, csrf_token)."""
    s = requests.Session()
    adapter = requests.adapters.HTTPAdapter(pool_connections=50, pool_maxsize=50)
    s.mount('https://', adapter)
    s.mount('http://', adapter)
    s.headers.update({"User-Agent": UA})
    resp = s.get(DRUGDB_BASE + "/all-produk", timeout=20)
    resp.raise_for_status()
    m = re.search(r'<meta name="csrf-token" content="([^"]+)"', resp.text)
    if not m:
        raise RuntimeError("Could not find CSRF token on DrugRegDB page")
    token = m.group(1)
    log.info("regulatory DB session ready (CSRF: %s…)", token[:8])
    return s, token


# ---------------------------------------------------------------------------
# 3. Name cleaning
# ---------------------------------------------------------------------------

# Tokens to strip when forming a search query
_STRIP_PAT = re.compile(
    r"\b(?:Rx|Tab(?:let)?|Caps?(?:ule)?|Syr(?:up)?|Inj(?:ection)?|"
    r"Oint|Drops?|Susp|Inf|Amp|Vial|Kapsul|Tablet|Kaplet|Sirup|Tetes|Salep|"
    r"Krim|Gel|Plester|Sachet|Sach|Fls?|Btl|Jr|Neo|"
    r"\d+\s*(?:Mg|Mcg|Ml|G|IU|ME|Iu)|"
    r"\d+[sx]|(?:Isi\s*)?\d+)\b",
    re.I,
)


def clean_name(raw: str) -> str:
    """Strip dosage / form / pack tokens; return the brand/generic core."""
    s = re.sub(r"\bRx\b", "", raw, flags=re.I).strip()
    s = _STRIP_PAT.sub(" ", s)
    s = s.replace("-", "")
    s = re.sub(r"\s{2,}", " ", s).strip()
    # remove trailing punctuation
    s = s.rstrip(" -/,.")
    return s


# ---------------------------------------------------------------------------
# 4. DrugRegDB search helper
# ---------------------------------------------------------------------------

def _drugdb_post(session: requests.Session, token: str, params: dict, page: int = 0, page_size: int = 25) -> dict:
    """POST to DrugRegDB DataTables endpoint. Returns the raw JSON dict."""
    payload = {
        "draw": 1,
        "start": page * page_size,
        "length": page_size,
        "search[value]": "",
        "search[regex]": "false",
        # filter fields
        "product_register": "",
        "product_name": "",
        "product_brand": "",
        "product_package": "",
        "product_form": "",
        "ingredients": "",
        "submit_date_start": "",
        "submit_date_end": "",
        "product_date_start": "",
        "product_date_end": "",
        "expire_date_start": "",
        "expire_date_end": "",
        "manufacturer_name": "",
        "status": "",
        "release_date": "",
        "query": "",
        "manufacturer": "",
        "registrar": "",
    }
    payload.update(params)
    resp = session.post(
        DRUGDB_LIST_URL,
        data=payload,
        headers={
            "X-CSRF-TOKEN": token,
            "X-Requested-With": "XMLHttpRequest",
        },
        timeout=25,
    )
    resp.raise_for_status()
    return resp.json()


# ---------------------------------------------------------------------------
# 5. Resolve drug → composition
# ---------------------------------------------------------------------------

def _detail_composition(session: requests.Session, token: str, product_id: str, app_id: str) -> str:
    """Fetch the DrugRegDB detail page and extract the Komposisi text."""
    cache_key = f"detail:{product_id}:{app_id}"
    cached = cache_get(cache_key)
    if cached is not _MISS:
        return cached

    url = DRUGDB_DETAIL_URL.format(product_id=product_id, app_id=app_id)
    try:
        resp = session.get(
            url,
            headers={"X-CSRF-TOKEN": token, "X-Requested-With": "XMLHttpRequest"},
            timeout=20,
        )
        resp.raise_for_status()
    except Exception as exc:
        log.warning("Detail fetch failed %s/%s: %s", product_id, app_id, exc)
        cache_set(cache_key, "")
        return ""

    html = resp.text
    soup = BeautifulSoup(html, "html.parser")
    komposisi = ""

    # Strategy 1: find the <div> labelled "Komposisi" and take its next sibling div
    for div in soup.find_all("div"):
        if div.get_text(strip=True) == "Komposisi":
            nxt = div.find_next_sibling("div")
            if nxt:
                komposisi = nxt.get_text(separator=" | ", strip=True)
                break

    # Strategy 2: plain-text line after "Komposisi"
    if not komposisi or komposisi in ("-", ""):
        text = soup.get_text(separator="\n")
        m = re.search(r"Komposisi\s*\n+\s*([^\n]{3,})", text)
        if m:
            komposisi = m.group(1).strip()

    # Strategy 3: regex on raw HTML for the pattern that appears in actual pages
    if not komposisi or komposisi in ("-", ""):
        m = re.search(r"Komposisi</div>\s*<div[^>]*>(.*?)</div>", html, re.S)
        if m:
            raw = BeautifulSoup(m.group(1), "html.parser").get_text(separator=" | ", strip=True)
            if raw and raw != "-":
                komposisi = raw

    # Strip the dash-only placeholder
    if komposisi == "-":
        komposisi = ""

    cache_set(cache_key, komposisi)
    return komposisi


def resolve_composition(session: requests.Session, token: str, drug_name: str) -> dict | None:
    """
    Search DrugRegDB for drug_name, pick the best active match, fetch composition.
    Returns {"composition": str, "atc": str, "drugdb_name": str} or None.
    """
    cache_key = f"resolve:{drug_name}"
    cached = cache_get(cache_key)
    if cached is not _MISS:
        return cached or None

    query = clean_name(drug_name)
    log.info("  regulatory DB search: %r  (cleaned: %r)", drug_name, query)

    # Try progressively shorter queries if the full cleaned name returns nothing
    candidates = [query]
    words = query.split()
    if len(words) > 1:
        candidates.append(words[0])  # first word only
    # Try stripping hyphens (e.g. "Becom-Zet" → "Becom Zet")
    unhyphen = re.sub(r"-", " ", query).strip()
    if unhyphen != query:
        candidates.insert(1, unhyphen)
    # Try first hyphen segment (e.g. "Becom-Zet" → "Becom")
    first_segment = query.split("-")[0].strip()
    if first_segment and first_segment not in candidates and len(first_segment) >= 4:
        candidates.append(first_segment)

    rows = []
    for q in candidates:
        if not q:
            continue
        try:
            data = _drugdb_post(session, token, {"product_name": q})
            time.sleep(SLEEP_DRUGDB)
        except Exception as exc:
            log.warning("  regulatory DB list failed for %r: %s", q, exc)
            continue
        rows = data.get("data", [])
        if rows:
            break

    if not rows:
        log.warning("  No regulatory DB results for %r", query)
        cache_set(cache_key, None)
        return None

    # prefer drug class (CLASS_ID "01" = Obat) AND STATUS=Berlaku
    # This prevents cosmetics / food / traditional medicine from matching
    drug_active = [r for r in rows if r.get("CLASS_ID") == "01" and r.get("STATUS") == "Berlaku"]
    drug_rows = [r for r in rows if r.get("CLASS_ID") == "01"]
    if drug_active:
        row = drug_active[0]
    elif drug_rows:
        row = drug_rows[0]
    elif rows:
        row = rows[0]
    else:
        cache_set(cache_key, None)
        return None

    product_id = row.get("PRODUCT_ID", "")
    app_id = row.get("APPLICATION_ID", "05")
    atc = row.get("PRODUCT_ATC", "")
    drugdb_name = row.get("PRODUCT_NAME", "")
    package = row.get("PRODUCT_PACKAGE", "")

    if not product_id:
        cache_set(cache_key, None)
        return None

    time.sleep(SLEEP_DRUGDB)
    composition = _detail_composition(session, token, product_id, app_id)

    result = {"composition": composition, "atc": atc, "drugdb_name": drugdb_name, "product_id": product_id, "package": package}
    cache_set(cache_key, result)
    return result


# ---------------------------------------------------------------------------
# 6. Find substitutes
# ---------------------------------------------------------------------------

def find_substitutes(session: requests.Session, token: str, composition: str) -> list[dict]:
    """
    Search DrugRegDB by ingredients=composition; return list of active products
    (deduplicated by PRODUCT_NAME).
    """
    if not composition:
        return []

    cache_key = f"subs:{composition}"
    cached = cache_get(cache_key)
    if cached is not _MISS:
        return cached

    # use only the first active ingredient for broad search (handles combos)
    first_ingredient = composition.split("|")[0].strip()

    subs = []
    seen_names = set()
    page = 0
    page_size = 50

    while True:
        try:
            data = _drugdb_post(
                session, token,
                {"ingredients": first_ingredient},
                page=page, page_size=page_size,
            )
            time.sleep(SLEEP_DRUGDB)
        except Exception as exc:
            log.warning("  Substitute search failed (page %d): %s", page, exc)
            break

        rows = data.get("data", [])
        total = data.get("recordsFiltered", 0)

        for r in rows:
            if r.get("STATUS") != "Berlaku":
                continue
            name = r.get("PRODUCT_NAME", "").strip()
            if name and name not in seen_names:
                seen_names.add(name)
                subs.append({
                    "name": name,
                    "brand": r.get("PRODUCT_BRANDS", "-"),
                    "form": r.get("PRODUCT_FORM", ""),
                    "package": r.get("PRODUCT_PACKAGE", ""),
                    "manufacturer": r.get("MANUFACTURER_NAME", ""),
                    "registrar": r.get("REGISTRAR", ""),
                    "register_no": r.get("PRODUCT_REGISTER", ""),
                })

        fetched_so_far = page * page_size + len(rows)
        if fetched_so_far >= total or not rows:
            break
        page += 1
        if page >= 6:  # cap at 300 results per composition
            break

    log.info("  Found %d substitutes for %r", len(subs), first_ingredient[:40])
    cache_set(cache_key, subs)
    return subs


# ---------------------------------------------------------------------------
# 7. Pharmacy prices  (ONE query per composition, not per substitute)
# ---------------------------------------------------------------------------

def _pharm_search_cached(session: requests.Session, query: str) -> list[dict]:
    """Run one pharmacy search with caching."""
    cache_key = f"pharmsearch:v2:{query.lower()}"
    cached = cache_get(cache_key)
    if cached is not _MISS:
        return cached or []
    from pharmacy_sources import ALL_SOURCES
    results = []
    for source in ALL_SOURCES:
        results.extend(source.search(session, query))
        time.sleep(SLEEP_PHARM)
    cache_set(cache_key, results)
    return results


def get_pharmacy_prices(
    session: requests.Session,
    drug_name: str,
    substitutes: list[dict],
    composition: str = "",
) -> tuple[list[dict], dict | None]:
    """
    Use TWO targeted pharmacy searches per drug:
      1. Brand search: cleaned drug name (word-filter applied by source) — finds variants of our drug
      2. Ingredient search: first significant word of composition — finds generics

    This avoids the false-positive problem of searching for each DrugRegDB substitute name
    (which can pull in unrelated popular drugs).

    Returns (enriched_substitutes, cheapest_hit_dict_or_None).
    """
    queries = []

    # Collect all queries
    brand_sub_queries = []
    
    # Query 1: cleaned brand name
    brand_query = clean_name(drug_name)
    if brand_query:
        queries.append(brand_query)

    # Query 2: first significant word of the first active ingredient
    if composition and composition not in ("-", ""):
        first_ingredient = composition.split("|")[0].strip()
        first_word = first_ingredient.split()[0].lower() if first_ingredient else ""
        if first_word and len(first_word) >= 5 and first_word.lower() != brand_query.lower():
            queries.append(first_word)
            
    # Sub queries
    for sub in substitutes[:5]:
        brand_sub_queries.append(clean_name(sub["name"]))

    # Gather unique queries
    all_unique_queries = list(set(queries + brand_sub_queries))
    query_results = {}
    
    # Run searches concurrently
    with concurrent.futures.ThreadPoolExecutor(max_workers=5) as executor:
        future_to_q = {executor.submit(_pharm_search_cached, session, q): q for q in all_unique_queries}
        for future in concurrent.futures.as_completed(future_to_q):
            q = future_to_q[future]
            try:
                query_results[q] = future.result()
            except Exception as exc:
                log.warning("Pharmacy query failed for %r: %s", q, exc)
                query_results[q] = []

    all_hits = []
    for q in queries:
        all_hits.extend(query_results.get(q, []))

    # deduplicate by (name, price)
    seen_products: set = set()
    unique_hits = []
    for h in all_hits:
        key = (h["name"].lower(), h["price"])
        if key not in seen_products:
            seen_products.add(key)
            unique_hits.append(h)

    cheapest_hit = min(unique_hits, key=lambda h: h["price"]) if unique_hits else None

    # Fetch specific pharmacy prices for the top 5 DrugRegDB substitutes
    for i, sub in enumerate(substitutes[:5]):
        sub_query = brand_sub_queries[i]
        hits = query_results.get(sub_query, [])
        seen_sub = set()
        uniq_sub = []
        for h in hits:
            key = (h["name"].lower(), h["price"], h["source"])
            if key not in seen_sub:
                seen_sub.add(key)
                uniq_sub.append(h)
        uniq_sub.sort(key=lambda x: x["price"])
        sub["pharmacy_hits"] = uniq_sub

    # Enrich substitutes list (mark cheapest on first entry for the sheet)
    enriched = []
    first = True
    for sub in substitutes:
        sub = dict(sub)
        if first and cheapest_hit:
            sub["pharm_price"] = cheapest_hit["price"]
            sub["pharm_source"] = cheapest_hit["source"]
            sub["pharm_url"] = cheapest_hit["url"]
            sub["pharm_name"] = cheapest_hit["name"]
            first = False
        else:
            sub["pharm_price"] = None
            sub["pharm_source"] = ""
            sub["pharm_url"] = ""
            sub["pharm_name"] = ""
        enriched.append(sub)

    return enriched, cheapest_hit


# ---------------------------------------------------------------------------
# 8. Compare
# ---------------------------------------------------------------------------

def parse_drugdb_package(kemasan: str) -> int:
    """Parse unit count from DrugRegDB Kemasan. 
    If packaged in strips/blisters, returns the inner count (e.g. 10 for '5 STRIP @ 10 TABLET') 
    because hospital prices are usually per strip, not per box.
    Returns 1 if unknown."""
    if not kemasan: return 1
    kemasan = kemasan.upper()
    # "5 STRIP @ 10 TABLET" -> return 10
    m = re.search(r'(\d+)\s*(?:STRIP|BLISTER|CATCH COVER|SACHET|ALU|TUBE)\s*@\s*(\d+)\s*(?:TABLET|KAPSUL|KAPLET|PIL|BUNGKUS|SUPPOSITORIA)', kemasan)
    if m: return int(m.group(2))
    # "100 TABLET" -> return 100
    m2 = re.search(r'(?:DUS,?\s*BOTOL\s*(?:PLASTIK\s*)?@?\s*)?(\d+)\s*(?:TABLET|KAPSUL|KAPLET)', kemasan)
    if m2: return int(m2.group(1))
    return 1


def compare_drug(drug: dict, drugdb_info: dict, substitutes: list[dict], cheapest_hit: dict | None) -> dict:
    """Build a comparison row."""
    pkg_str = drugdb_info.get("package", "")
    drugdb_pack_size = parse_drugdb_package(pkg_str)
    
    pack_size_override = drug.get("pack_size_override")
    if pack_size_override:
        pack_size = pack_size_override
        pack_source = "Provided in Excel"
    else:
        pack_size = drugdb_pack_size
        pack_source = f"Auto-detected from regulatory DB ({pkg_str})" if pkg_str else "Assumed default 1 unit"
        
    our_price = drug["avg_price"]
    our_per_tablet = our_price / pack_size if pack_size else our_price

    if cheapest_hit:
        savings = our_per_tablet - cheapest_hit["price"]
        savings_pct = (savings / our_per_tablet * 100) if our_per_tablet else 0
    else:
        savings = None
        savings_pct = None

    # Get the cheapest pharmacy hit PER STORE for each of the top 5 DrugRegDB substitutes
    top5_substitute_hits = []
    for sub in substitutes[:5]:
        hits = sub.get("pharmacy_hits", [])
        if hits:
            # hits is already sorted by price
            seen_stores = set()
            for h in hits:
                if h["source"] not in seen_stores:
                    seen_stores.add(h["source"])
                    h_copy = dict(h)
                    h_copy["drugdb_sub_name"] = sub["name"]
                    top5_substitute_hits.append(h_copy)
        else:
            # If no hits found, list the substitute name with missing info
            top5_substitute_hits.append({
                "drugdb_sub_name": sub["name"],
                "name": "No pharmacy hits found",
                "source": "-",
                "price": None,
                "url": ""
            })

    return {
        "drug_name": drug["name"],
        "our_avg_price": round(our_price),
        "pack_size": pack_size,
        "pack_source": pack_source,
        "our_per_unit_price": round(our_per_tablet),
        "total_value": round(drug["total_value"]),
        "composition": drugdb_info.get("composition", ""),
        "atc": drugdb_info.get("atc", ""),
        "drugdb_name": drugdb_info.get("drugdb_name", ""),
        "drugdb_substitute_count": len(substitutes),
        "cheapest_pharm_name": cheapest_hit["name"] if cheapest_hit else "",
        "cheapest_price": cheapest_hit["price"] if cheapest_hit else None,
        "cheapest_price_unit": cheapest_hit.get("unit", "") if cheapest_hit else "",
        "cheapest_source": cheapest_hit["source"] if cheapest_hit else "",
        "cheapest_url": cheapest_hit["url"] if cheapest_hit else "",
        "savings_per_unit": round(savings) if savings is not None else None,
        "savings_pct": round(savings_pct, 1) if savings_pct is not None else None,
        "absolute_top5": top5_substitute_hits,
        "top5_substitutes": substitutes[:5],
        "all_substitutes": substitutes,
    }


# ---------------------------------------------------------------------------
# 9. Write Excel report
# ---------------------------------------------------------------------------

GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")   # good savings
RED_FILL   = PatternFill("solid", fgColor="FFC7CE")   # our price is already cheapest
HDR_FILL   = PatternFill("solid", fgColor="1F4E79")
HDR_FONT   = Font(color="FFFFFF", bold=True)


def _header_row(ws, titles: list[str]):
    ws.append(titles)
    for cell in ws[ws.max_row]:
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)


def write_report(rows: list[dict], skipped: list[dict], path: Path):
    wb = Workbook()
    # --- Executive Summary sheet ---
    ws = wb.active
    ws.title = "Executive Summary"
    headers = [
        "Input Drug Name",
        "Pack Size",
        "Our Price / Unit (Rp)",
        "Composition",
        "Alt Generic Name",
        "Pharmacy Product",
        "Store",
        "Price (Rp)",
        "Savings (Rp)",
        "Savings (%)",
        "Source URL"
    ]
    _header_row(ws, headers)
    ws.row_dimensions[1].height = 30

    current_row = 2
    for r in rows:
        hits = r.get("absolute_top5", [])
        num_rows = len(hits) if hits else 1
        
        # Merge input drug info cells
        if num_rows > 1:
            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row + num_rows - 1, end_column=1)
            ws.merge_cells(start_row=current_row, start_column=2, end_row=current_row + num_rows - 1, end_column=2)
            ws.merge_cells(start_row=current_row, start_column=3, end_row=current_row + num_rows - 1, end_column=3)
            ws.merge_cells(start_row=current_row, start_column=4, end_row=current_row + num_rows - 1, end_column=4)

        # Write input drug info in the top-left cell of the merged block
        ws.cell(row=current_row, column=1, value=r["drug_name"])
        ws.cell(row=current_row, column=2, value=r["pack_size"])
        ws.cell(row=current_row, column=3, value=r["our_per_unit_price"])
        ws.cell(row=current_row, column=4, value=r["composition"])
        
        # Apply vertical centering
        for col in range(1, 5):
            ws.cell(row=current_row, column=col).alignment = Alignment(vertical="center", wrap_text=True)

        if not hits:
            ws.cell(row=current_row, column=5, value="No alternatives found")
            current_row += 1
            continue
            
        for i, h in enumerate(hits):
            row_idx = current_row + i
            price = h.get("price")
            
            ws.cell(row=row_idx, column=5, value=h.get("drugdb_sub_name", ""))
            ws.cell(row=row_idx, column=6, value=h["name"])
            ws.cell(row=row_idx, column=7, value=h["source"])
            ws.cell(row=row_idx, column=11, value=h["url"])

            if price is not None:
                savings = r["our_per_unit_price"] - price if r["our_per_unit_price"] else 0
                savings_pct = (savings / r["our_per_unit_price"] * 100) if r["our_per_unit_price"] else 0
                ws.cell(row=row_idx, column=8, value=price)
                ws.cell(row=row_idx, column=9, value=round(savings))
                ws.cell(row=row_idx, column=10, value=round(savings_pct, 1))
                
                # color savings cell
                fill = GREEN_FILL if savings > 0 else RED_FILL
                ws.cell(row=row_idx, column=9).fill = fill
                ws.cell(row=row_idx, column=10).fill = fill
            else:
                ws.cell(row=row_idx, column=8, value="-")
                ws.cell(row=row_idx, column=9, value="-")
                ws.cell(row=row_idx, column=10, value="-")

        current_row += num_rows

    # column widths
    col_widths = [25, 12, 18, 40, 25, 40, 15, 15, 15, 12, 50]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A2"

    # --- Skipped sheet --- Skipped sheet ---
    if skipped:
        ws3 = wb.create_sheet("Skipped")
        _header_row(ws3, ["Drug Name", "Reason"])
        for s in skipped:
            ws3.append([s["name"], s["reason"]])
        ws3.column_dimensions["A"].width = 35
        ws3.column_dimensions["B"].width = 50

    wb.save(path)
    log.info("Report saved: %s", path)


import concurrent.futures

def _process_drug_worker(row, status_callback=None):
    drug_name = row["name"]
    
    if status_callback:
        status_callback(f"Querying drug-regulatory DB for {drug_name}...")
        
    try:
        session, csrf_token = drugdb_session()
    except Exception as e:
        log.error("Failed to init DrugRegDB for %s: %s", drug_name, e)
        return None, {"name": drug_name, "reason": "Failed DrugRegDB init"}

    drugdb_info = resolve_composition(session, csrf_token, drug_name)

    if not drugdb_info:
        return None, {"name": drug_name, "reason": "Not found in DrugRegDB"}

    comp = drugdb_info["composition"]

    if not comp:
        return None, {"name": drug_name, "reason": "No composition"}

    if status_callback:
        status_callback(f"Finding substitutes for {drug_name}...")
        
    subs = find_substitutes(session, csrf_token, comp)

    if not subs:
        return None, {"name": drug_name, "reason": "No regulatory DB substitutes"}

    if status_callback:
        status_callback(f"Fetching pharmacy prices for {drug_name}...")
        
    pharmacy_hits, cheapest_hit = get_pharmacy_prices(session, drug_name, subs, comp)
    comp_row = compare_drug(row, drugdb_info, subs, cheapest_hit)
    
    if cheapest_hit:
        savings = comp_row["savings_per_unit"]
        if savings is not None and savings > 0:
            log.info(
                "  → [%s] Cheapest: %s  Rp %s  (save Rp %s)",
                drug_name[:15],
                comp_row["cheapest_pharm_name"][:30],
                f"{comp_row['cheapest_price']:,}",
                f"{savings:,}",
            )
    return comp_row, None


def run_pipeline(input_path: Path, output_path: Path, top_n: int = 0, progress_callback=None, status_callback=None):
    """Run the entire pipeline using parallel workers, with optional callbacks for Streamlit."""
    rows = load_drugs(input_path, top_n)
    if not rows:
        log.error("No valid data found.")
        return [], []

    if top_n > 0:
        log.info("Loaded %d drugs (top %d by total value)", len(rows), top_n)
    else:
        log.info("Loaded %d drugs", len(rows))

    results = []
    skipped = []
    total = len(rows)
    completed = 0
    progress_lock = threading.Lock()

    with concurrent.futures.ThreadPoolExecutor(max_workers=5) as executor:
        future_to_row = {executor.submit(_process_drug_worker, row, status_callback): row for row in rows}
        
        for future in concurrent.futures.as_completed(future_to_row):
            row = future_to_row[future]
            try:
                comp_row, skip_row = future.result()
                if comp_row:
                    results.append(comp_row)
                if skip_row:
                    skipped.append(skip_row)
            except Exception as exc:
                log.error("%r generated an exception: %s", row["name"], exc)
                skipped.append({"name": row["name"], "reason": "Exception during processing"})
                
            with progress_lock:
                completed += 1
                if progress_callback:
                    progress_callback(completed, total, row["name"])

    if status_callback:
        status_callback("Generating Excel report...")
        
    write_report(results, skipped, output_path)
    log.info("Report saved: %s", output_path)
    log.info("Done. %d drugs compared, %d skipped.", len(results), len(skipped))

    with_savings = sum(1 for r in results if r["savings_per_unit"] and r["savings_per_unit"] > 0)
    log.info("%d drugs have cheaper alternatives.", with_savings)
    
    return results, skipped


def main():
    parser = argparse.ArgumentParser(description="DrugRegDB Price Comparison Tool")
    parser.add_argument("--input", default="medicine.xlsx", help="Input Excel file")
    parser.add_argument("--top", type=int, default=0, help="Only process top N rows (by value)")
    parser.add_argument("--clear-cache", action="store_true", help="Clear disk cache before running")
    args = parser.parse_args()

    if args.clear_cache:
        import shutil
        shutil.rmtree('.cache', ignore_errors=True)
        CACHE_DIR.mkdir(exist_ok=True)
        log.info("Cache cleared.")

    input_path = Path(args.input)
    if not input_path.exists():
        log.error("Input file '%s' not found.", input_path)
        return

    run_pipeline(input_path, REPORT_PATH, top_n=args.top)


if __name__ == "__main__":
    main()
