[github_readme.md](https://github.com/user-attachments/files/35592139/github_readme.md)
# STW Automated Daily Pricing & iNAV Model

An automated, keyless Python pipeline that downloads daily fund holdings for the **SPDR S&P/ASX 200 Fund (STW)** directly from State Street Global Advisors (SSGA), fetches live ASX equity prices and FX rates via Yahoo Finance (`yfinance`), and updates an institutional-grade Excel iNAV model (`STW_iNAV_Model.xlsx`).

---

## Key Features

* **Automated SSGA Ingestion:** Downloads the latest daily holdings, weights, cash balances, and units on issue directly from State Street's official Excel feed.
* **Smart ASX Ticker Normalization:** Automatically cleans State Street ticker formatting by stripping `-AU` and ` AU` suffixes (e.g., mapping `CBA-AU` $\rightarrow$ `CBA.AX`, `BHP AU` $\rightarrow$ `BHP.AX`).
* **Keyless Market Data & FX Conversion:** Retrieves live ASX closing/intraday prices, benchmark indices (`STW.AX`, `^AXJO`), and multi-currency FX rates (`NZDAUD=X`, `USDAUD=X`) without requiring paid API keys.
* **Special Security & Derivative Handling:** Identifies and flags non-standard, suspended, or derivative positions so they do not break equity pricing lookups:
  * `954FAV004` — Avz Minerals Limited (`DELISTED_OR_SUSPENDED`)
  * `AETDHN1` — AET&D Holdings No 1 Ltd (`UNLISTED_NON_STANDARD`)
  * `YAPZ6` — SPI 200 Futures (`DERIVATIVE_FUTURES_CONTRACT`)
* **Excel Workbook Automation:** Populates and formats `STW_iNAV_Model.xlsx` across four structured tabs (`Market Prices`, `Holdings`, `Dashboard`, and `Historical_Log`).

---

## Prerequisites & Installation

Ensure you have **Python 3.10+** installed. Install the required dependencies using `pip`:

```bash
pip install pandas requests yfinance openpyxl
```

*(Note: `openpyxl` is required both for reading State Street's `.xlsx` file via `pandas` and for writing/formatting the output workbook.)*

---

## Project Structure

```text
├── code.py                 # Main ETL, pricing, and Excel update script
├── STW_iNAV_Model.xlsx     # Target Excel workbook (auto-updated on run)
└── README.md               # Project documentation
```

---

## Usage

1. Place `STW_iNAV_Model.xlsx` in the root directory alongside `code.py` (or update `WORKBOOK_PATH` in the configuration section).
2. Run the script from your terminal:

```bash
python code.py
```

### Configuration Options
You can adjust core parameters at the top of `code.py`:
* `WORKBOOK_PATH`: Path to the output Excel model (default: `"STW_iNAV_Model.xlsx"`).
* `STALE_PRICE_HOURS`: Threshold in hours before a fetched price timestamp is flagged as stale (default: `24`).
* `SPECIAL_SECURITIES`: Dictionary mapping non-standard identifiers or futures contracts to custom status flags.

---

## Data Pipeline Overview

1. **Fetch & Parse (`fetch_ssga_holdings`):** Downloads the raw Excel sheet from SSGA, dynamically locates the header row, extracts fund-level metadata (`As-Of Date`, `Units on Issue`, `Official NAV`), and separates cash lines from equity holdings.
2. **Price & FX Retrieval (`fetch_all_prices`):** Batch-downloads 5-day historical market data via `yfinance` for all normalized `.AX` tickers, FX pairs, and index benchmarks.
3. **Model Update:** Writes refreshed market prices, cash valuations, and iNAV calculations into `STW_iNAV_Model.xlsx`.

---

## Disclaimer

*This tool relies on publicly available State Street holdings files and Yahoo Finance market data. Market data from `yfinance` may be delayed by 15–20 minutes during ASX trading hours. Use for informational and analytical purposes only.*
