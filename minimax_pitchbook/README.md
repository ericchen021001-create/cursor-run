# MiniMax (0100.HK) — CITIC-style IB Pitchbook

A dense, editable investment-banking pitchbook on **MiniMax Group Inc. (0100.HK)**,
built to the CITIC IB visual standard (ppt43 4:3 canvas, primary `#C01C20`,
楷体_GB2312 display + 宋体/Arial body, dense multi-column IB layout).

## Why native PPTX (not the SVG toolchain)
This runs in a headless cloud Linux VM. The local `ppt-master` scripts, the
`citic_ib_chenm_default_43` template deck, and `素材合集.pptx` are **not present
here** — only the skill instructions were available. So the deck is generated as a
fully **editable native `.pptx`** via `python-pptx`, replicating the CITIC design
language. Font *names* (楷体_GB2312 / 宋体 / Arial) are written into the file, so it
renders with the template's signature look when opened on your Windows machine.

## Files
- `citic_theme.py` — CITIC IB design system (palette, fonts, chrome, cards, tables, native charts)
- `build_pitchbook.py` — page builder. `python3 build_pitchbook.py [n_pages]`
- `data/fetch_market_data.py` — pulls live market data (yfinance) for MiniMax + comps
- `data/market_data.json` — the fetched snapshot (all market figures trace here)
- `exports/` — generated decks (`*_latest.pptx` is the newest)

## Data sources
Public disclosure (HKEX prospectus / company announcements / press) for company
facts; Yahoo Finance via `yfinance` for live market/comps data. Illustrative
teaching pitchbook using public data only — not investment advice.
