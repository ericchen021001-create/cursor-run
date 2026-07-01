#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Fetch live market data (yfinance) for MiniMax (0100.HK) and listed comparables.

Output: data/market_data.json — consumed by build_pitchbook.py for the
valuation / comps pages. All numbers in the pitchbook that come from public
markets trace back to this file, not model memory.
"""
import json
import time
import datetime as dt
from pathlib import Path

import yfinance as yf

HERE = Path(__file__).resolve().parent

# Peer set for an AI foundation-model / AI-application-layer comp table.
# label -> ticker. Grouped: MiniMax itself, HK/China AI+platform, global AI.
TICKERS = {
    "MiniMax (0100.HK)": "0100.HK",
    "SenseTime 商汤 (0020.HK)": "0020.HK",
    "4Paradigm 第四范式 (6682.HK)": "6682.HK",
    "Kingsoft Cloud 金山云 (3896.HK)": "3896.HK",
    "Baidu 百度 (9888.HK)": "9888.HK",
    "Kuaishou 快手 (1024.HK)": "1024.HK",
    "Tencent 腾讯 (0700.HK)": "0700.HK",
    "Alibaba 阿里 (9988.HK)": "9988.HK",
    "NVIDIA (NVDA)": "NVDA",
    "Microsoft (MSFT)": "MSFT",
    "Alphabet (GOOGL)": "GOOGL",
    "Meta (META)": "META",
    "Palantir (PLTR)": "PLTR",
}

FIELDS = [
    "shortName", "currency", "financialCurrency", "quoteType", "exchange",
    "marketCap", "enterpriseValue", "currentPrice", "regularMarketPrice",
    "fiftyTwoWeekHigh", "fiftyTwoWeekLow",
    "trailingPE", "forwardPE", "priceToSalesTrailing12Months", "enterpriseToRevenue",
    "totalRevenue", "revenueGrowth", "grossMargins", "profitMargins",
    "revenuePerShare", "sharesOutstanding",
]


def fetch_one(ticker: str) -> dict:
    rec: dict = {"ticker": ticker, "ok": False, "error": None}
    for attempt in range(3):
        try:
            tk = yf.Ticker(ticker)
            info = {}
            try:
                info = tk.info or {}
            except Exception as e:  # info can raise on rate limit
                rec["info_error"] = str(e)
            fast = {}
            try:
                fi = tk.fast_info
                for k in ("last_price", "market_cap", "currency",
                          "year_high", "year_low", "shares"):
                    try:
                        fast[k] = fi[k]
                    except Exception:
                        pass
            except Exception:
                pass

            data = {f: info.get(f) for f in FIELDS}
            # fast_info fallbacks
            if not data.get("currentPrice"):
                data["currentPrice"] = fast.get("last_price") or data.get("regularMarketPrice")
            if not data.get("marketCap"):
                data["marketCap"] = fast.get("market_cap")
            if not data.get("currency"):
                data["currency"] = fast.get("currency")
            if not data.get("fiftyTwoWeekHigh"):
                data["fiftyTwoWeekHigh"] = fast.get("year_high")
            if not data.get("fiftyTwoWeekLow"):
                data["fiftyTwoWeekLow"] = fast.get("year_low")

            rec.update(data)
            rec["fast_info"] = fast
            rec["ok"] = data.get("currentPrice") is not None or data.get("marketCap") is not None
            if rec["ok"]:
                return rec
        except Exception as e:
            rec["error"] = str(e)
        time.sleep(2 * (attempt + 1))
    return rec


def main() -> None:
    out = {
        "generated_at_utc": dt.datetime.utcnow().isoformat() + "Z",
        "source": "Yahoo Finance via yfinance (research/educational; not affiliated with Yahoo)",
        "note": ("Live snapshot. MiniMax (0100.HK) listed on HKEX 2026-01-09. "
                 "Field availability varies by exchange; some HK small caps may "
                 "return partial data."),
        "companies": {},
    }
    for label, ticker in TICKERS.items():
        print(f"Fetching {label} [{ticker}] ...", flush=True)
        rec = fetch_one(ticker)
        out["companies"][label] = rec
        status = "OK" if rec.get("ok") else f"PARTIAL/FAIL ({rec.get('error') or rec.get('info_error')})"
        mc = rec.get("marketCap")
        print(f"   -> {status}; price={rec.get('currentPrice')} mktcap={mc}", flush=True)
        time.sleep(1.0)

    dest = HERE / "market_data.json"
    dest.write_text(json.dumps(out, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"\nWrote {dest} ({dest.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
