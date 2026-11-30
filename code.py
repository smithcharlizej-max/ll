# -*- coding: utf-8 -*-
# STW Automated Daily Pricing & iNAV Model (Fixed State Street -AU Parser)
# 1. Downloads official daily holdings, weights, cash & units from State Street (STW).
# 2. Strips '-AU' / ' AU' suffixes so ASX tickers map cleanly to 'CBA.AX', 'BHP.AX', etc.
# 3. Converts multi-currency cash (AUD, NZD, USD) using live FX rates via yfinance.
# 4. Flags non-standard/delisted IDs (954FAV004, AETDHN1) and SPI futures (YAPZ6).
# 5. Updates STW_iNAV_Model.xlsx (Market Prices, Holdings, Dashboard, Historical_Log).

import io
import os
import re
import logging
from datetime import datetime, timezone
import requests
import pandas as pd
import yfinance as yf
import openpyxl
from openpyxl.styles import Font, PatternFill

# ==============================================================================
# 1. CONFIGURATION
# ==============================================================================
WORKBOOK_PATH = "STW_iNAV_Model.xlsx"
STALE_PRICE_HOURS = 24

SSGA_HOLDINGS_URL = (
    "https://www.ssga.com/au/en_gb/intermediary/etfs/library-content/"
    "products/fund-data/etfs/apac/holdings-daily-au-en-stw.xlsx"
)

SPECIAL_SECURITIES = {
    "954FAV004": {
        "name": "Avz Minerals Limited",
        "status": "DELISTED_OR_SUSPENDED",
    },
    "AETDHN1": {
        "name": "AET&D Holdings No 1 Ltd",
        "status": "UNLISTED_NON_STANDARD",
    },
    "YAPZ6": {
        "name": "SPI 200 Futures",
        "status": "DERIVATIVE_FUTURES_CONTRACT",
    },
}

VERIFIED_MINERALS_TICKERS = {"GMD", "MIN", "MI6"}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("STW_iNAV_Keyless")


# ==============================================================================
# 2. STATE STREET HOLDINGS & FUND METADATA INGESTION
# ==============================================================================
def _to_float(val) -> float | None:
    try:
        cleaned = re.sub(r"[^\d.\-]", "", str(val))
        return float(cleaned) if cleaned else None
    except (ValueError, TypeError):
        return None


def _find_header_row(df: pd.DataFrame) -> int:
    for idx, row in df.iterrows():
        row_str = " ".join(row.dropna().astype(str)).lower()
        if "ticker" in row_str and ("shares" in row_str or "weight" in row_str):
            return int(idx)
    return 4


def _extract_metadata(meta_df: pd.DataFrame) -> dict:
    meta = {
        "as_of_date": None,
        "cash_component": 0.0,
        "units_on_issue": None,
        "official_nav": None,
    }
    for _, row in meta_df.iterrows():
        cells = [str(c).strip() for c in row.dropna()]
        joined = " | ".join(cells)

        date_match = re.search(r"as of[:\s]+([0-9A-Za-z\-/ ,]+)", joined, re.IGNORECASE)
        if date_match and not meta["as_of_date"]:
            meta["as_of_date"] = date_match.group(1).split("|")[0].strip()

        for i, cell in enumerate(cells):
            lower = cell.lower()
            if ("shares outstanding" in lower or "units on issue" in lower) and i + 1 < len(cells):
                meta["units_on_issue"] = _to_float(cells[i + 1])
            elif ("fund nav" in lower or lower == "nav" or "net asset value" in lower) and i + 1 < len(cells):
                meta["official_nav"] = _to_float(cells[i + 1])
    return meta


def fetch_ssga_holdings() -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    logger.info("Downloading latest STW holdings from State Street...")
    headers = {"User-Agent": "Mozilla/5.0 (Institutional-iNAV-Model/1.0)"}
    response = requests.get(SSGA_HOLDINGS_URL, headers=headers, timeout=30)
    response.raise_for_status()

    raw_excel = io.BytesIO(response.content)
    meta_df = pd.read_excel(raw_excel, nrows=15, header=None)
    fund_meta = _extract_metadata(meta_df)

    header_row_idx = _find_header_row(meta_df)
    raw_excel.seek(0)
    holdings_df = pd.read_excel(raw_excel, skiprows=header_row_idx)
    holdings_df.columns = [str(c).strip() for c in holdings_df.columns]
    holdings_df = holdings_df.dropna(subset=["Name", "Ticker"]).copy()

    holdings_df["Clean_Ticker"] = (
        holdings_df["Ticker"]
        .astype(str)
        .str.replace(r"[\-\s]+AU$", "", regex=True)
        .str.replace(r"\.AX$", "", regex=True)
        .str.strip()
    )

    is_cash = holdings_df["Clean_Ticker"].str.upper().str.startswith("CASH") | (
        holdings_df["Clean_Ticker"].str.upper().isin(["AUD", "USD", "NZD"])
    )
    cash_df = holdings_df[is_cash].copy()
    equities_df = holdings_df[~is_cash].copy()

    logger.info(
        "Loaded %d non-cash holdings & %d cash lines | As-Of: %s",
        len(equities_df),
        len(cash_df),
        fund_meta.get("as_of_date"),
    )
    return equities_df, cash_df, fund_meta


# ==============================================================================
# 3. KEYLESS MARKET PRICE & FX RETRIEVAL (YFINANCE)
# ==============================================================================
def fetch_all_prices(
    holdings_df: pd.DataFrame, cash_df: pd.DataFrame
) -> tuple[pd.DataFrame, float, dict]:
    logger.info("Fetching live ASX prices & FX rates via yfinance...")
    now_utc = datetime.now(timezone.utc)

    standard_tickers = [
        f"{t}.AX"
        for t in holdings_df["Clean_Ticker"].astype(str).str.strip()
        if t not in SPECIAL_SECURITIES
    ]

    fx_symbols = ["NZDAUD=X", "USDAUD=X"]
    query_symbols = list(set(standard_tickers + ["STW.AX", "^AXJO"] + fx_symbols))

    hist = yf.download(
        tickers=query_symbols,
        period="5d",
        interval="1d",
        group_by="ticker",
        auto_adjust=False,
        progress=False,
        threads=True,
    )

def _extract_latest(symbol: str) -> tuple[float | None, datetime | None]:
    try:
        if symbol not in hist.columns.get_level_values(0):
            return None, None
        df_sym = hist[symbol].dropna(subset=["Close"])
        if df_sym.empty:
            return None, None
        price = float(df_sym["Close"].iloc[-1])
        ts = pd.Timestamp(df_sym.index[-1]).to_pydatetime()
        if ts.tzinfo is None:
            ts = ts.replace(tzinfo=timezone.utc)
        return (price, ts) if price > 0 else (None, None)
    except Exception:
        return None, None