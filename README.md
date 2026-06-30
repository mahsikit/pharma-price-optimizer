# Generic Drug Price Optimizer

An automated pipeline and Streamlit dashboard that helps healthcare procurement teams reduce pharmaceutical costs by finding cheaper, regulatory-approved generic alternatives — sourced live from multiple online pharmacies.

## Problem

Procurement teams manually cross-check drug prices across pharmacies — a slow, error-prone process that misses generic alternatives already approved by the national drug-regulatory authority. This tool automates the full workflow: given a list of currently purchased medicines (brand name + unit cost), it returns the cheapest equivalent generics available to buy today.

## How It Works

1. **Regulatory DB lookup** — Resolves each branded drug's active ingredients via the national drug-regulatory database API.
2. **Generic discovery** — Searches the same database for all approved products with matching ingredients.
3. **Live pharmacy pricing** — Fires concurrent requests (via `ThreadPoolExecutor`) to three major online pharmacy APIs, collecting real-time prices in parallel.
4. **Relevance filtering** — A primary-word validation algorithm filters out irrelevant products (e.g., unrelated drugs sharing partial name matches like "PLUS").
5. **Cost comparison** — Calculates per-unit savings against the current purchase price and ranks results by savings potential.

## Features

- Upload your own medicine list (`.xlsx`) or use the included sample data
- Per-unit price normalisation across different pack sizes (strips → tablets handled automatically)
- Savings highlighted green in the dashboard; clickable purchase links per pharmacy
- Downloadable Excel comparison report
- Local response cache (`.cache/`) — avoids re-hitting APIs on repeat runs, prevents rate-limiting
- Docker-ready; deployable via Portainer with one `docker-compose up`

## Tech Stack

Python 3.11 · Streamlit · `requests` · `concurrent.futures` · `openpyxl` · Docker · Portainer

## Project Structure

```
app.py                — Streamlit frontend (file upload, executive dashboard, download)
drug_price_compare.py — Core pipeline (regulatory DB queries, threading, Excel output)
pharmacy_sources.py   — Per-pharmacy scraper classes
medicine.xlsx         — Sample medicine list (5 rows for demo)
```

## Running Locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Running with Docker

```bash
docker-compose up -d --build
# Open http://localhost:8504
```

## Input Format

Upload an Excel file with columns: `Nama Obat` (drug name), `Jumlah` (quantity), `Harga Satuan` (unit price), `Total`. See `medicine.xlsx` for a minimal working example.

## Output

An `.xlsx` report per drug showing active ingredients, detected generic substitutes, cheapest pharmacy price found, and calculated per-unit savings vs. current purchase cost.
