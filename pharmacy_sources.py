"""
Pharmacy price sources.

Each source implements:
  search(session, query) -> list of {"name": str, "price": int, "url": str}

Add new sources by creating a class with a .search() method and
appending it to ALL_SOURCES.
"""
from __future__ import annotations
import re
import time
import logging
from urllib.parse import quote

log = logging.getLogger(__name__)

_UA = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)


def _parse_price(s: str) -> int | None:
    """Convert 'Rp 10.150' or '10.150' or '10,150' to an integer."""
    clean = re.sub(r"[^\d]", "", s)
    return int(clean) if clean else None


class MediacastoreSource:
    """
    PharmacyB.com – drug category search.
    URL: https://www.pharmacyb.com/search/index?category=obat&q=<query>&page=N

    Parses four parallel sequences from the product cards:
      - <span class="h-100">   → product name
      - <b class="... opacity-75 ...">Per <unit></b> → price unit
      - <span class="title ...">Rp <price></span>     → selling price

    Relevance filter: keeps only items whose name contains at least one
    significant word (≥4 chars) from the query. This avoids unrelated
    popular drugs (e.g. Cetirizine) polluting results for ingredient searches.
    For brand searches ("rhinos") it keeps brand variants; for ingredient
    searches ("methylprednisolone") it keeps generic tablets with that name.
    """

    base = "https://www.pharmacyb.com"
    search_url = base + "/search/index"
    MAX_PAGES = 2  # fetch up to 2 pages (~24 results)

    def search(self, session, query: str, pages: int = MAX_PAGES) -> list[dict]:
        query_words = [w.lower() for w in re.split(r"\s+", query) if len(w) >= 4]
        results: list[dict] = []

        for page in range(1, pages + 1):
            params = {"keyword": query, "page": page}
            try:
                resp = session.get(
                    self.search_url,
                    params=params,
                    headers={"User-Agent": _UA},
                    timeout=20,
                )
                resp.raise_for_status()
            except Exception as exc:
                log.warning("PharmacyB request failed for %r page %d: %s", query, page, exc)
                break

            html = resp.text
            names = re.findall(r'<span class="h-100">\s*(.*?)\s*</span>', html, re.S)
            units_raw = re.findall(
                r'<b[^>]*class="[^"]*opacity-75[^"]*"[^>]*>\s*(Per [^<]+?)\s*</b>', html
            )
            prices_raw = re.findall(
                r'<span class="title[^"]*"[^>]*>Rp\s*([\d.,]+)</span>', html
            )

            # Pad unit list if shorter than names (some items may not have it)
            while len(units_raw) < len(names):
                units_raw.append("Per unit")

            page_results = []
            for name_raw, unit_raw, price_raw in zip(names, units_raw, prices_raw):
                name = re.sub(r"\s+", " ", name_raw).strip()
                unit = re.sub(r"\s+", " ", unit_raw).strip()
                price = _parse_price(price_raw)
                if not name or not price:
                    continue

                # Relevance filter
                if query_words:
                    primary_word = query_words[0]
                    if primary_word not in name.lower():
                        log.debug("Skipping irrelevant %r for query %r", name[:30], query)
                        continue

                page_results.append(
                    {
                        "name": name,
                        "unit": unit,
                        "price": price,
                        "source": "PharmacyB",
                        "url": f"{self.base}/search/index?keyword={query}",
                    }
                )

            if not page_results:
                break  # no more results on this page
            results.extend(page_results)
            time.sleep(0.3)  # brief pause between pages

        return results


class PharmacyASource:
    """
    PharmacyA.com – drug search via /cariObat/<query>.
    URL: https://www.pharmacya.com/cariObat/<query>?halaman=N

    Parses two parallel sequences from the product cards:
      - <span itemprop="name">   → product name
      - <p class="... k24-color-prim ...">Rp <price> / <small>unit</small></p>

    Units vary per product (Tablet, Strip, Botol, etc.) and are read directly
    from the <small> tag, formatted as "Per <unit>" to match PharmacyB's
    "Per …" convention for the report's Price-Unit column.

    Relevance filter: same as PharmacyB — keeps only items whose name
    contains at least one query word ≥ 4 chars.
    """

    base = "https://www.pharmacya.com"
    MAX_PAGES = 2

    def search(self, session, query: str, pages: int = MAX_PAGES) -> list[dict]:
        query_words = [w.lower() for w in re.split(r"\s+", query) if len(w) >= 4]
        results: list[dict] = []

        for page in range(1, pages + 1):
            url = f"{self.base}/cariObat/{quote(query)}"
            params = {"halaman": page} if page > 1 else {}
            try:
                resp = session.get(
                    url,
                    params=params,
                    headers={"User-Agent": _UA},
                    timeout=20,
                )
                resp.raise_for_status()
            except Exception as exc:
                log.warning("PharmacyA request failed for %r page %d: %s", query, page, exc)
                break

            html = resp.text
            names = re.findall(r'<span itemprop="name">\s*(.*?)\s*</span>', html, re.S)
            price_units = re.findall(
                r'k24-color-prim[^"]*"[^>]*>\s*Rp([\d.]+)\s*/\s*(?:<small>([^<]*)</small>)?',
                html,
            )

            page_results = []
            for name_raw, (price_raw, unit_raw) in zip(names, price_units):
                name = re.sub(r"\s+", " ", name_raw).strip()
                unit = f"Per {unit_raw.strip()}" if unit_raw.strip() else "Per unit"
                price = _parse_price(price_raw)
                if not name or not price:
                    continue

                # Relevance filter
                if query_words:
                    primary_word = query_words[0]
                    if primary_word not in name.lower():
                        log.debug("PharmacyA: skipping irrelevant %r for query %r", name[:30], query)
                        continue

                page_results.append(
                    {
                        "name": name,
                        "unit": unit,
                        "price": price,
                        "source": "PharmacyA",
                        "url": f"{self.base}/cariObat/{quote(query)}",
                    }
                )

            if not page_results:
                break  # no more results on this page
            results.extend(page_results)
            time.sleep(0.3)

        return results


class PharmacyCSource:
    """
    PharmacyC PharmacyC – JSON API, no auth required.
    Endpoint: GET /api/pharmacyc/products?term=<query>&page=N&per=50&category=
    Referer must be set to /pharmacyc/search/<query> (same-origin CORS check).

    Price is per strip/pack (price.amount). Unit count is in unit_in_pack
    e.g. "10 Tablet", "60 Ml". Per-unit price = amount // count.
    Only items with stock > 0 are included.

    Relevance filter: same as other sources — at least one query word ≥4 chars
    must appear in the product name.
    """

    base = "https://www.pharmacyc.com"
    MAX_PAGES = 2  # 50 results/page → up to 100 results

    _headers = {
        "Accept": "application/json",
        "Content-Type": "application/json",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-origin",
        "sec-fetch-dest": "empty",
    }

    def search(self, session, query: str, pages: int = MAX_PAGES) -> list[dict]:
        query_words = [w.lower() for w in re.split(r"\s+", query) if len(w) >= 4]
        results: list[dict] = []

        for page in range(1, pages + 1):
            try:
                resp = session.get(
                    f"{self.base}/api/pharmacyc/products",
                    params={"term": query, "page": page, "per": 50, "category": ""},
                    headers={
                        **self._headers,
                        "User-Agent": _UA,
                        "Referer": f"{self.base}/pharmacyc/search/{quote(query)}",
                    },
                    timeout=20,
                )
                resp.raise_for_status()
            except Exception as exc:
                log.warning("PharmacyC request failed for %r page %d: %s", query, page, exc)
                break

            d = resp.json()
            result = d.get("result", {})
            items = result.get("data", [])

            page_results = []
            for item in items:
                if not item.get("stock"):  # skip out-of-stock
                    continue

                name = item.get("name", "").strip()
                price_obj = item.get("price") or {}
                total_price = price_obj.get("amount")
                unit_str = item.get("unit_in_pack", "")

                if not name or not total_price:
                    continue

                # Relevance filter
                if query_words:
                    primary_word = query_words[0]
                    if primary_word not in name.lower():
                        log.debug("PharmacyC: skipping irrelevant %r for query %r", name[:30], query)
                        continue

                # Calculate per-unit price from total strip price
                nums = re.findall(r'\d+', unit_str)
                count = int(nums[0]) if nums else 1
                per_unit_price = total_price // count if count > 0 else total_price

                # Normalise unit label: "10 Tablet" → "Per Tablet", "60 Ml" → "Per Ml"
                words = unit_str.split()
                unit_label = f"Per {words[1]}" if len(words) >= 2 else "Per unit"

                page_results.append(
                    {
                        "name": name,
                        "unit": unit_label,
                        "price": per_unit_price,
                        "source": "PharmacyC",
                        "url": f"{self.base}/pharmacyc/search/{quote(query)}",
                    }
                )

            if not page_results:
                break
            results.extend(page_results)
            time.sleep(0.3)

        return results


# Registry – all active sources, tried in order.
ALL_SOURCES: list = [MediacastoreSource(), PharmacyASource(), PharmacyCSource()]


def all_prices(session, query: str, delay: float = 0.5) -> list[dict]:
    """
    Search all sources for `query` and return all found results.
    Each result dict has: name, unit, price, source, url.
    """
    results = []
    for source in ALL_SOURCES:
        results.extend(source.search(session, query))
        time.sleep(delay)
    return results


def cheapest_price(session, query: str, delay: float = 0.5) -> dict | None:
    """Return the cheapest result across all sources, or None."""
    found = all_prices(session, query, delay)
    return min(found, key=lambda r: r["price"]) if found else None
