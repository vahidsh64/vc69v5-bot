#!/usr/bin/env python3
"""
VC69V5 - desktop app (Python port of the TradingView indicator by kheirandish_v)

* A settings window with the same inputs as the indicator.
* The coins are BTC, PEPE, ZEC and XAU. GOLD IS ONE COIN ("XAU", 2026-11-24):
  selecting XAU scans EVERY gold market there is, in history AND in live -
    XAUUSD     on the 28 XAUUSD CFD brokers (the session market),
    XAUUSDT.P  the 24/7 gold perpetual: XAU/USDT:USDT on ccxt + 20 TV perp feeds,
    PAXGUSDT   tokenized gold: PAXG/USDT on ccxt + 14 TV spot feeds,
    plus every OTHER USDT gold market the selected ccxt exchanges list
    (XAUT Tether Gold, XAUM, ...) - discovered live from each exchange's own
    market list, spot and/or USDT perpetual as the settings toggles allow.
  Leveraged gold tokens (XAU3L / XAU3S / XAU5L / ...) are excluded - they are
  leveraged derivatives, not gold itself.
* "Check history": scans the past N days of ONE coin (BTC / PEPE / ZEC / XAU)
  or, with the dropdown option "ALL", of every coin (ALL saves ONE Excel file
  with one sheet per coin). Lists every signal in a table,
  saves Excel file(s) (.xlsx) and (optionally) sends a summary to Telegram.
* "Start live": runs the indicator on BTC, PEPE, ZEC and XAU (the whole gold
  basket) at the same time, using the same settings; signals go to Telegram
  and the log.
* Every crypto exchange contributes two sources: spot and USDT-perpetual futures.
* SEPARATE CFD broker list per asset (user request 2026-11-27), each ranked by
  24h volume (TradingView reports of 2026-11-27): BTC scans 23 BTCUSD brokers,
  XAU scans 28 XAUUSD brokers (PEPPERSTONE, FXPRO, OANDA, ... - most brokers
  are in both lists and are then two independent sources, each with its own
  volume and its own removal). The feeds come from TradingView via the
  optional tvDatafeed package; their sources are labelled BROKER-C and
  counted as "CFD: x/y". XAUUSD is one
  family of the gold basket - the 24/7 gold markets belong to the same coin.
  Anonymous feeds hold ~4900 bars per request, so history depth depends on the lower
  timeframe: ~3.4 days at 1m, ~10 days at 3m, ~17 days at 5m, ~51 days at 15m (a free
  TradingView login raises the limits). Live CFD signals work with chart timeframes
  up to ~3h at LTF 1m and ~11h at LTF 3m.
* The XAUUSD CFD session closes over the weekend, from Friday 17:00 New York
  (21:00 UTC in the US summer, 22:00 UTC in the US winter) until Sunday 18:00
  New York (22:00 UTC summer / 23:00 UTC winter). The app knows the closure:
  only the CFD gold sources pause (the log shows the exact reopen time in Iran
  time) while the 24/7 gold markets (perpetual, PAXG, XAUT, ...) keep scanning
  - gold signals continue around the clock, the CFD family just disappears
  from the triples until Monday. The volume SMA only averages really traded
  bars - like TradingView, whose XAU chart simply has no weekend bars - so the
  first bars after the reopen are not distorted by empty weekend bars.
  BTC CFDs: measured on Saturday 2026-11-07, CXM, FPMARKETS and OANDA (3 of
  the current 23 BTCUSD feeds) close their crypto CFD at Fri 17:00 New York
  - the engine drops such a stale source automatically, so weekend BTC
  signals simply use the remaining feeds.
* TradingView crypto exchange feeds (also via tvDatafeed): the volume-ranked
  exchange lists measured with the TV scanner (BTC/PEPE/ZEC 2026-11-08, gold
  2026-11-24, TRX/BNB 2026-11-30). Spot feeds serve BTCUSDT (18 exchanges),
  PEPEUSDT (15), ZECUSDT (14), PAXGUSDT (14), TRXUSDT (16) and BNBUSDT (16);
  perpetual feeds serve XAUUSDT.P (20), BTCUSDT.P (18), PEPEUSDT.P (11),
  ZECUSDT.P (21), TRXUSDT.P (20) and BNBUSDT.P (20). They form their OWN source
  families (labels EXCH-TVS / EXCH-TVP, counted as "TV-Spot"/"TV-Perp"), fully
  separate from the ccxt exchange list above - an exchange that appears in both
  stays two independent sources. Every symbol keeps its own list; lists are
  never merged. The Exchange menu in the menu bar shows each symbol's ranked
  list, and selecting an asset scans ALL of its symbols automatically:
  BTC -> BTC/USDT (ccxt) + BTCUSD (CFD) + BTCUSDT (TV spot) + BTCUSDT.P (TV perp),
  TRX -> TRX/USDT (ccxt) + TRXUSDT (TV spot) + TRXUSDT.P (TV perp),
  BNB -> BNB/USDT (ccxt) + BNBUSDT (TV spot) + BNBUSDT.P (TV perp),
  XAU -> XAUUSD (CFD) + every ccxt gold market (XAU/USDT:USDT, XAUT/USDT,
  PAXG/USDT, ...) + XAUUSDT.P (TV perp) + PAXGUSDT (TV spot).
* The Exchange lists are LIVE (user request 2026-11-27): every list in the
  Exchange menu - the BTCUSD / XAUUSD CFD broker lists (one per asset), the
  TV spot / TV perpetual feeds and the ccxt exchanges - is re-ranked by its
  CURRENT 24h volume at
  every program start (TradingView scanner + tvDatafeed measurement; the ccxt
  volumes are measured automatically at every history/live run). Exchanges
  with zero / very low volume can be removed in the same dialogs, and every
  removal plus the last measured volumes persist in vc69v5_exchanges.json
  next to the app - the lists survive closing and re-opening the program.
  TV perpetual volume is normalized per source, because every exchange reports
  contracts in its own unit (OKX != Binance != Bybit).
* Every signal reports the confirmation triple x/y/z PER SYMBOL FAMILY:
  'BTCUSDT 2/15/40' = 2 exchanges confirmed, out of 15 checked (that really
  traded on the bar), and the confirming exchanges hold 40% of the checked
  volume. Families: BTCUSDT (ccxt spot + TV spot), BTCUSDT.P (ccxt futures
  + TV perpetual), BTCUSD (the 23 BTCUSD CFD brokers) and - inside the gold
  basket - XAUUSD (the 28 XAUUSD CFD brokers), GOLDUSDT.P (every gold
  perpetual) and GOLDUSDT (every gold spot). The triple also appears in the
  Excel history file and Telegram text.
* The gold output names the EXACT COIN (user request 2026-11-24): every gold
  source knows its exact symbol (XAUUSD, XAUUSDT.P, XAUTUSDT, XAUTUSDT.P,
  PAXGUSDT, PAXGUSDT.P, ...), and every signal adds an "exact coin" column
  (Excel + GUI) / a "Coins:" line (Telegram) with the exact coins that
  confirmed it - each exact coin also gets its own x/y/z triple in the pairs
  column, e.g. 'XAUUSD 2/15/40, XAUUSDT.P 3/20/55, PAXGUSDT 1/5/40'. The
  pooled families stay the SIGNAL rule - the exact coin is pure reporting.
  Unknown gold contracts (bingx NCC/NCF crosses) are shown under their own
  symbol so they are never mixed into a real gold token.
* Trade simulation of every history signal (user request 2026-11-30): the
  Excel history file adds four columns after "weight" - "close" (close price
  of the signal candle on the price-reference source = the market whose
  downloaded candle data reaches furthest back, user request 2026-12-01), "max profit %" / "max drawdown %"
  (best/worst price excursion of the next "Trade window (candles)" chart
  candles, measured with the candle highs/lows against that close and
  following the trade direction - SELL profits when price falls) and
  "result": WIN = the trade never reached the drawdown limit AND gained at
  least the minimum profit, LOSS = it touched/exceeded the drawdown limit,
  blank = in between. Both thresholds are settings: "Max drawdown % (LOSS)"
  (default -10) and "Min profit % (WIN)" (default 1).
* Headless mode for a free 24/7 server (vc69v5_headless.py, shipped ready for
  GitHub Actions): every 15 minutes it checks ALL chart bars closed since the
  previous run and pushes every new signal to Telegram - see gh_bot/README_fa.md.
* The lower timeframe (1m/3m/5m/15m) is fetched NATIVELY from every exchange that
  serves it; exchanges without native candles of that size fall back to 1m candles
  aggregated in-app, so any exchange works either way. Native candles multiply the
  history depth (3m = 3x the days of 1m per request). Native support is taken from
  ccxt's published timeframes plus a tiny live probe for unlisted sizes. Measured
  2026-11: MEXC, Deepcoin, HTX, LBank, BigOne and Poloniex have no native 3m
  candles; all 20 exchanges serve 1m/5m/15m.
* All signal times show the START (open) of the chart bar, in Iran time (UTC+3:30)
  - matching the bar labels of TradingView.

Install:   pip install ccxt aiohttp openpyxl
Optional:  pip install tvdatafeed        (enables the CFD broker lists - 23 BTCUSD
           + 28 XAUUSD = 51 feeds - plus 131 crypto exchange feeds; a free
           TradingView account can be entered in the GUI for higher limits)
Run:       python vc69v5_app.py
(openpyxl is only needed for the .xlsx history file - without it a CSV is saved)
"""

import asyncio
import copy
import csv
import json
import logging
import math
import os
import queue
import re
import threading
import time
import urllib.request
from array import array
from bisect import bisect_left
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone

try:
    import tkinter as tk
    from tkinter import messagebox, ttk
except Exception:  # headless / tkinter missing: core logic still importable
    tk = ttk = messagebox = None

# =====================================================================
# CONSTANTS
# =====================================================================
# TRX / BNB added 2026-11-30 (user request): full coins like BTC/PEPE/ZEC -
# ccxt spot + USDT swap, TV spot + TV perpetual feeds, and ALL-mode coins.
ASSETS = ["BTC", "PEPE", "ZEC", "XAU", "TRX", "BNB"]
# GOLD IS ONE COIN ("XAU", user request 2026-11-24): the XAU coin is the whole
# gold basket - XAUUSD on the CFD brokers (session market), the 24/7 gold
# perpetual (ccxt XAU/USDT:USDT + TV perp feeds), tokenized gold (PAXG/USDT on
# ccxt + TV spot feeds) and every OTHER USDT gold market the exchanges list
# (XAUT Tether Gold, ...) - discovered live from each exchange's markets.
# There are no separate XAUUSDT.P / PAXG coins anymore: both are INSIDE XAU.
QUOTE = "USDT"
# A gold market = a base token containing "XAU" (XAU, XAUT, XAUM, ...) or
# starting with "PAXG". Leveraged gold tokens (XAU3L / XAU3S / XAU5L / PAXG3S,
# ...) are excluded - they are leveraged derivatives, not gold itself.
GOLD_LEVER_RE = re.compile(r"\d[LS]$")
SOURCES = ["close", "open", "high", "low", "hl2", "hlc3", "ohlc4", "hlcc4"]
LOWER_TFS = ["1m", "3m", "5m", "15m"]
MIN_CHART_TF_MIN = 3

# Live-checked with ccxt on 2026-11-09 (see ccxt_exchange_rank.xlsx):
# TOKOCRYPTO removed - its spot candles are a 1:1 BINANCE mirror and it has
#   no futures at all (it just double-weighted BINANCE);
# BIGONE removed - near-dead (PEPE 210 / ZEC 648 USDT per 5 minutes, futures
#   fetch broken in ccxt);
# CRYPTOCOM added - independent top-10 venue (BTC/PEPE spot via ccxt, no ZEC
#   spot, no USDT swaps) - contributes spot votes only.
# Regional twins that just mirror the same market (binanceusdm, myokx, okxus,
# bybitid) are covered by their parent entry below, so they are not listed
# again. DIGIFINEX stays out on request: its futures volume is base*last-
# derived and looks inflated; POLONIEX takes its place.
CCXT_SCAN_DATE = "2026-11-08"   # volume-rank scan date of this list
EXCHANGES = [
    ("BINANCE", ["binance"]),          # 1  spot + USDM futures (one id serves both)
    ("OKX", ["okx"]),                  # 2
    ("GATE", ["gate", "gateio"]),      # 3
    ("BYBIT", ["bybit"]),              # 4
    ("TOOBIT", ["toobit"]),            # 5
    ("MEXC", ["mexc"]),                # 6
    ("BITGET", ["bitget"]),            # 7
    ("WHITEBIT", ["whitebit"]),        # 8
    ("XT", ["xt"]),                    # 9
    ("DEEPCOIN", ["deepcoin"]),        # 10
    ("BINGX", ["bingx"]),              # 11
    ("BITRUE", ["bitrue"]),            # 12
    ("HTX", ["htx", "huobi"]),         # 13
    # LBANK removed from ccxt (user request 2026-12): its futures pairs return
    # "Invalid Trading Pair"; the TradingView LBANK feeds are unaffected
    ("ASTER", ["aster"]),              # 15
    ("KUCOIN", ["kucoin"]),            # 16 (current ccxt serves spot AND futures)
    ("BLOFIN", ["blofin"]),            # 17
    ("POLONIEX", ["poloniex"]),        # 18
    ("CRYPTOCOM", ["cryptocom"]),      # 19 added 2026-11-09 (BTC/PEPE spot)
]

# ---------------------------------------------------------------------
# TradingView CFD broker feeds (via the optional tvDatafeed package)
# ---------------------------------------------------------------------
# SEPARATE broker list per asset (user request 2026-11-27): the BTCUSD and
# XAUUSD lists are shown / re-ranked / edited / removed independently in the
# Exchange menu - a broker that appears in both lists is TWO independent
# sources (one per asset), each with its own volume and its own removal.
#   BTC = ranks 1-24 of btcusd_tv_report_20261127.xlsx EXCEPT IG (user
#         request; IG's BTC feed is named BITCOIN) = 23 brokers, report
#         order (highest 24h volume first), plus DARWINEX appended on user
#         request 2026-11-27 (not part of the report scan; feed verified
#         2026-11-27: DARWINEX:BTCUSD, last 24 hourly candles = 1.79M
#         contracts ~= $109B, active at request time).
#   XAU = ranks 1-28 of xauusd_tv_report_20261127.xlsx = 28 brokers, report
#         order. "FX" is TradingView's reference forex feed (report rank 6).
# ICMARKETS is the feed the older code called "IC" - identical data, verified
# 2026-11-27 (both feeds return the same XAUUSD/BTCUSD bars); the persisted
# state file migrates IC -> ICMARKETS automatically (exchange_state_load).
# CFD sources are labelled BROKER-C; tick volume is rescaled so one CFD
# source weighs about as much as one average crypto source.
TV_BROKERS = {
    "BTC": ["FUSIONMARKETS", "ERRANTE", "ACTIVTRADES", "FXPRO", "OPO",
            "PRIMEXBT", "FPMARKETS", "SKILLING", "DERIV", "PEPPERSTONE",
            "CXM", "CAPITALCOM", "BLACKBULL", "GOMARKETS", "BLUEBERRY",
            "VANTAGE", "TICKMILL", "GBEBROKERS", "CFI", "EIGHTCAP",
            "THINKMARKETS", "OANDA", "TRADENATION", "DARWINEX"],
    "XAU": ["CXM", "DARWINEX", "THINKMARKETS", "EQUITI", "ERRANTE", "FX",
            "PRIMEXBT", "FXPRO", "OANDA", "VANTAGE", "PURPLETRADING", "CFI",
            "FUSIONMARKETS", "BLACKBULL", "OPO", "TRADENATION", "ICMARKETS",
            "DERIV", "FPMARKETS", "GOMARKETS", "PEPPERSTONE", "SKILLING",
            "CAPITALCOM", "BLUEBERRY", "TICKMILL", "OSMANLIFX", "GBEBROKERS",
            "EIGHTCAP"],
}
TV_BROKERS_ALL = sorted(set(TV_BROKERS["BTC"]) | set(TV_BROKERS["XAU"]))
TV_SYMBOLS = {"BTC": "BTCUSD", "XAU": "XAUUSD"}   # CFD symbol of each asset
TV_CFD_SUFFIX = "-C"     # source label suffix, e.g. PEPPERSTONE-C
TV_REFRESH_MIN = 5       # live: refresh CFD candles every N minutes
TV_MAX_BARS = 4900       # anonymous TradingView cap per request (in BARS)
TV_FETCH_DELAY = 0.3     # pause between two TradingView requests (seconds)

# ---------------------------------------------------------------------
# TradingView crypto exchange feeds (spot + USDT perpetuals, tvDatafeed)
# ---------------------------------------------------------------------
# Measured with the TradingView scanner on 2026-11-08 (tv_usdt_pairs_rank.xlsx).
# Every symbol has its OWN exchange list, ranked by 24h volume; the lists are
# never merged with each other or with the ccxt EXCHANGES list above. Spot
# volumes = 24h traded value in USDT. Perpetual volumes = the raw figures
# TradingView reports (contract units that differ per exchange) - the engine
# normalizes each of those sources individually, see rescale_tv().
TV_CRYPTO_SPOT = {
    "BTCUSDT": [
        ("WOONETWORK", 539065301),
        ("BINANCE", 320821345),
        ("WHITEBIT", 210516237),
        ("KCEX", 189871144),
        ("COINW", 185126105),
        ("POLONIEX", 172961638),
        ("PHEMEX", 160445239),
        ("BYBIT", 159343824),
        ("BLOFIN", 148022342),
        ("OKX", 133795452),
        ("GATE", 121163688),
        ("MEXC", 99593277),
        ("BITGET", 52100038),
        ("KUCOIN", 42190251),
        ("BITRUE", 41376442),
        ("BITUNIX", 39672220),
        ("BINGX", 35644288),
        ("HTX", 35595686),
    ],
    "PEPEUSDT": [
        ("BINANCE", 15210906),
        ("OKX", 8481719),
        ("BLOFIN", 6835348),
        ("KUCOIN", 6259983),
        ("WHITEBIT", 5609196),
        ("POLONIEX", 5370328),
        ("GATE", 4580006),
        ("BYBIT", 3421520),
        ("PHEMEX", 2645496),
        ("COINW", 2109017),
        ("HTX", 813588),
        ("BITGET", 769958),
        ("WOONETWORK", 764854),
        ("MEXC", 473749),
        ("BINGX", 449868),
    ],
    "ZECUSDT": [
        ("BINANCE", 110508240),
        ("POLONIEX", 38837324),
        ("OKX", 38536327),
        ("WHITEBIT", 19433517),
        ("BITGET", 17349092),
        ("KUCOIN", 14556505),
        ("PHEMEX", 6852538),
        ("BLOFIN", 4827046),
        ("BINGX", 3428820),
        ("KCEX", 2962389),
        ("WEEX", 2473993),
        ("MEXC", 2387996),
        ("COINW", 2282626),
        ("HTX", 1066651),
    ],
    # tokenized gold (Paxos Gold), measured 2026-11-24 with the TV scanner
    # (scan_gold_tv.py): 24h traded value in USDT - ranked, highest first.
    # BINANCEUS/UPBIT dropped (nearly dead feeds, < 1K USDT/day)
    "PAXGUSDT": [
        ("WHITEBIT", 8957099),
        ("BITRUE", 8533074),
        ("BINANCE", 8407153),
        ("OKX", 1203751),
        ("PHEMEX", 1144130),
        ("COINW", 1100934),
        ("GATE", 1098705),
        ("KUCOIN", 626558),
        ("BITGET", 440740),
        ("BITUNIX", 313053),
        ("KCEX", 255541),
        ("BINGX", 223098),
        ("BITAZZA", 155916),
        ("CRYPTOCOM", 141643),
    ],
    # TRX / BNB, measured 2026-11-30 with the TV scanner (scan_trx_bnb_tv.py):
    # 24h traded value in USDT - ranked, highest first (top 16 each; the
    # zero-volume search-only feeds are left out, the app re-ranks live).
    # Full report: trx_bnb_exchange_report_20261130.xlsx
    "TRXUSDT": [
        ("BINANCE", 16241297), ("POLONIEX", 8024336),
        ("PHEMEX", 5163118), ("MEXC", 5120672),
        ("WHITEBIT", 5044533), ("OKX", 4175922),
        ("COINW", 3446015), ("GATE", 2636871),
        ("BITGET", 2151350), ("BYBIT", 2078034),
        ("KUCOIN", 1964968), ("BITUNIX", 962263),
        ("WOONETWORK", 286284), ("BINGX", 252162),
        ("KCEX", 196383), ("BITAZZA", 173205),
    ],
    "BNBUSDT": [
        ("WOONETWORK", 84064355), ("BINANCE", 39820871),
        ("POLONIEX", 8906736), ("MEXC", 7943455),
        ("GATE", 6505441), ("BLOFIN", 6264064),
        ("COINW", 6217010), ("KUCOIN", 3661300),
        ("BYBIT", 3094460), ("OKX", 2252527),
        ("BITGET", 1997476), ("WHITEBIT", 999540),
        ("PHEMEX", 829583), ("BITUNIX", 707047),
        ("BINGX", 391060), ("KCEX", 376320),
    ],
}
TV_CRYPTO_PERP = {
    # gold perpetual, measured 2026-11-24 with the TV scanner (scan_gold_tv.py):
    # raw 24h volume in contract units (units differ per exchange, rescale_tv()
    # normalizes each source individually) - ranked, highest first
    "XAUUSDT.P": [
        ("OKX", 282391334),
        ("GATE", 251152115),
        ("MEXC", 94766993),
        ("XTCOM", 49822108),
        ("BYDFI", 5895263),
        ("BLOFIN", 5392948),
        ("HTX", 3803104),
        ("BINANCE", 552660),
        ("COINW", 285812),
        ("TOOBIT", 116357),
        ("KCEX", 60410),
        ("BITGET", 51627),
        ("COINSWITCH", 29345),
        ("BYBIT", 29339),
        ("ZOOMEX", 29256),
        ("BITUNIX", 13389),
        ("WHITEBIT", 11593),
        ("WEEX", 4945),
        ("PIONEX", 1774),
        ("PHEMEX", 193),
    ],
    "BTCUSDT.P": [
        ("OKX", 1205079862),
        ("GATE", 100117719),
        ("MEXC", 73486599),
        ("BLOFIN", 35108239),
        ("XTCOM", 33489189),
        ("BYDFI", 19764021),
        ("DEEPCOIN", 5606700),
        ("KUCOIN", 770136),
        ("HTX", 191670),
        ("WHITEBIT", 79120),
        ("BTCC", 78685),
        ("BINANCE", 27432),
        ("COINW", 19645),
        ("TOOBIT", 17951),
        ("KCEX", 17826),
        ("WOONETWORK", 13281),
        ("PIONEX", 12982),
        ("BYBIT", 9378),
    ],
    "PEPEUSDT.P": [
        ("WHITEBIT", 4782976000000),
        ("KCEX", 2546850800000),
        ("BITGET", 2217005681000),
        ("LBANK", 1417590329971),
        ("PIONEX", 140097609794),
        ("OKX", 78896806),
        ("KUCOIN", 23258412),
        ("BLOFIN", 3554263),
        ("MEXC", 646717),
        ("GATE", 165229),
        ("HTX", 12240),
    ],
    "ZECUSDT.P": [
        ("OKX", 772964674),
        ("MEXC", 116016105),
        ("BLOFIN", 57205593),
        ("GATE", 12767465),
        ("KUCOIN", 7218864),
        ("XTCOM", 947905),
        ("BINANCE", 938060),
        ("COINW", 853968),
        ("BYDFI", 477099),
        ("BYBIT", 174309),
        ("COINSWITCH", 174302),
        ("ZOOMEX", 173634),
        ("WOONETWORK", 148138),
        ("LBANK", 121395),
        ("HTX", 102748),
        ("KCEX", 96534),
        ("WEEX", 80695),
        ("BITGET", 78565),
        ("BINGX", 75181),
        ("WHITEBIT", 54980),
        ("BITUNIX", 48272),
    ],
    # TRX / BNB perpetuals, measured 2026-11-30 with the TV scanner
    # (scan_trx_bnb_tv.py): raw 24h volume in contract units (rescale_tv()
    # normalizes each source individually) - ranked, top 20 each.
    "TRXUSDT.P": [
        ("BTCC", 2607564000), ("COINW", 85581700),
        ("BINANCE", 83126471), ("WEEX", 66716100),
        ("WHITEBIT", 24214712), ("BINGX", 19300363),
        ("BYBIT", 17539933), ("COINSWITCH", 17530723),
        ("ZOOMEX", 17190373), ("DEEPCOIN", 13816734),
        ("LBANK", 13396817), ("TOOBIT", 10496495),
        ("OKX", 6419976), ("KCEX", 4752520),
        ("BITUNIX", 3228199), ("KUCOIN", 3223665),
        ("BLOFIN", 2966000), ("BITGET", 2861735),
        ("PHEMEX", 1965983), ("WOONETWORK", 936560),
    ],
    "BNBUSDT.P": [
        ("OKX", 15559227), ("GATE", 14884813),
        ("KUCOIN", 6525258), ("BTCC", 4489976),
        ("DEEPCOIN", 3469498), ("XTCOM", 1746344),
        ("BLOFIN", 819229), ("BYDFI", 726966),
        ("MEXC", 435386), ("BINANCE", 280558),
        ("COINW", 150265), ("KCEX", 144285),
        ("WOONETWORK", 127212), ("TOOBIT", 85626),
        ("BINGX", 52598), ("PHEMEX", 22859),
        ("WEEX", 21663), ("BYBIT", 19886),
        ("COINSWITCH", 19884), ("ZOOMEX", 19780),
    ],
}
TV_CRYPTO_SUFFIX_S = "-TVS"   # source label suffix, e.g. BINANCE-TVS
TV_CRYPTO_SUFFIX_P = "-TVP"   # source label suffix, e.g. OKX-TVP
# One asset = ALL of its symbols scanned together (never merged lists:
# each symbol below keeps the exchange list it was measured with).
TV_CRYPTO_SYMBOLS = {"BTC": ["BTCUSDT", "BTCUSDT.P"],
                     "PEPE": ["PEPEUSDT", "PEPEUSDT.P"],
                     "ZEC": ["ZECUSDT", "ZECUSDT.P"],
                     "TRX": ["TRXUSDT", "TRXUSDT.P"],
                     "BNB": ["BNBUSDT", "BNBUSDT.P"],
                     # gold basket (user request 2026-12): ONLY the gold perpetual
                     # here (XAUUSDT.P); PAXGUSDT spot feeds were removed. The
                     # XAUT / PAXG perpetuals come from the ccxt swap markets.
                     "XAU": ["XAUUSDT.P"]}
TV_SCAN_DATE = "2026-11-08"   # scanner date of the BTC/PEPE/ZEC lists
TV_SCAN_DATES = {"XAUUSDT.P": "2026-11-24",   # gold lists (scan_gold_tv.py)
                 "PAXGUSDT": "2026-11-24",
                 "TRXUSDT": "2026-11-30",      # TRX/BNB (scan_trx_bnb_tv.py)
                 "TRXUSDT.P": "2026-11-30",
                 "BNBUSDT": "2026-11-30",
                 "BNBUSDT.P": "2026-11-30"}

# ---------------------------------------------------------------------
# EXCHANGE-LIST STATE (user request 2026-11-27)
# ---------------------------------------------------------------------
# Every list in the Exchange menu is re-ranked by its CURRENT 24h volume at
# every program start, and every exchange the user removes (zero / very low
# volume) stays removed:
#   * TV crypto spot / TV perpetual lists - fresh 24h volume from the
#     TradingView scanner (the same source the static lists were built with);
#   * XAUUSD / BTCUSD CFD brokers (SEPARATE list per asset) - fresh 24h tick
#     volume from the TradingView CFD scanner, with a tvDatafeed fallback for
#     brokers the scanner does not report (one full measurement pass per
#     CFD_REFRESH_HOURS); the per-asset removals are stored separately
#     (BTCUSD removal does not touch the XAUUSD list and vice versa);
#   * ccxt exchanges - BTC spot + swap quote volume, measured automatically at
#     every history / live run (right after the markets are loaded).
# Removals and the last measured volumes persist in vc69v5_exchanges.json
# next to this file, so they survive closing and re-opening the program.
# all settings-window values (incl. TradingView / Telegram credentials, PLAIN
# TEXT) are kept here between runs (user request 2026-12-02)
SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "vc69v5_settings.json")
SETTINGS_VARS = (
    "v_chart", "v_lower", "v_source", "v_diff", "v_minvol", "v_sma", "v_conf",
    "v_cnt", "v_tbars", "v_maxdd", "v_minprof", "v_global", "v_spot", "v_fut",
    "v_cfd", "v_tvs", "v_tvp", "v_hcoin", "v_hdays", "v_hsend", "v_coins",
    "v_tok", "v_chat", "v_proxy", "v_tvuser", "v_tvpass",
)
EX_STATE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "vc69v5_exchanges.json")
EX_STATE = {
    # per-asset CFD removals: {"BTC": [...], "XAU": [...]} (2026-11-27)
    "cfd":  {"vol": {}, "ts": "", "full_ts": "", "removed": {"BTC": [], "XAU": []}},
    "tvs":  {sym: {"vol": {}, "ts": "", "removed": []} for sym in TV_CRYPTO_SPOT},
    "tvp":  {sym: {"vol": {}, "ts": "", "removed": []} for sym in TV_CRYPTO_PERP},
    "ccxt": {"vol": {}, "ts": "", "disabled": []},
}
_EX_SAVE_LOCK = threading.Lock()
CFD_REFRESH_HOURS = 6       # tvDatafeed CFD fallback re-measured at most this often
CFD_FALLBACK_DELAY = 1.0    # pause between two tvDatafeed volume requests (s)
TV_SCAN_GAP = 4             # pause between two TradingView scanner requests (s)


def exchange_state_load():
    """Load the persisted exchange-list state (best-effort, never raises)."""
    try:
        with open(EX_STATE_FILE, encoding="utf-8") as f:
            saved = json.load(f)
        if not isinstance(saved, dict):
            return False
        cfd = saved.get("cfd") or {}
        if isinstance(cfd.get("vol"), dict):
            vols = {}
            for k, v in cfd["vol"].items():
                k = "ICMARKETS" if k == "IC" else k   # feed renamed, same data
                if k in TV_BROKERS_ALL and isinstance(v, dict):
                    vols[k] = v
            EX_STATE["cfd"]["vol"] = vols
        EX_STATE["cfd"]["ts"] = str(cfd.get("ts") or "")
        EX_STATE["cfd"]["full_ts"] = str(cfd.get("full_ts") or "")

        def _cfd_removed(raw):
            """Validate one removal list (IC renamed to ICMARKETS)."""
            mapped = ("ICMARKETS" if b == "IC" else b for b in (raw or []))
            return sorted({b for b in mapped if b in TV_BROKERS_ALL})

        rem = cfd.get("removed")
        if isinstance(rem, dict):                  # new per-asset format
            EX_STATE["cfd"]["removed"] = {a: _cfd_removed(rem.get(a))
                                          for a in ("BTC", "XAU")}
        else:                                      # old flat list: BOTH assets
            both = _cfd_removed(rem)
            EX_STATE["cfd"]["removed"] = {"BTC": both, "XAU": both}
        for bucket, table in (("tvs", TV_CRYPTO_SPOT), ("tvp", TV_CRYPTO_PERP)):
            for sym, st in (saved.get(bucket) or {}).items():
                if sym not in table or not isinstance(st, dict):
                    continue
                known = {e for e, _v in table[sym]}
                tgt = EX_STATE[bucket][sym]
                if isinstance(st.get("vol"), dict):
                    tgt["vol"] = {k: float(v) for k, v in st["vol"].items()
                                  if k in known and isinstance(v, (int, float))}
                tgt["ts"] = str(st.get("ts") or "")
                tgt["removed"] = [e for e in (st.get("removed") or [])
                                  if e in known]
        ccxt = saved.get("ccxt") or {}
        labels = {l for l, _ in EXCHANGES}
        if isinstance(ccxt.get("vol"), dict):
            EX_STATE["ccxt"]["vol"] = {k: float(v) for k, v in ccxt["vol"].items()
                                       if k in labels
                                       and isinstance(v, (int, float))}
        EX_STATE["ccxt"]["ts"] = str(ccxt.get("ts") or "")
        EX_STATE["ccxt"]["disabled"] = [l for l in (ccxt.get("disabled") or [])
                                        if l in labels]
        return True
    except Exception:  # noqa: BLE001  missing/corrupt file: defaults stay
        return False


def exchange_state_save():
    """Persist the exchange-list state (removals + last measured volumes)."""
    with _EX_SAVE_LOCK:
        try:
            with open(EX_STATE_FILE, "w", encoding="utf-8") as f:
                json.dump(EX_STATE, f, ensure_ascii=False, indent=1)
            return True
        except Exception as e:  # noqa: BLE001
            log.warning("cannot save %s: %s", EX_STATE_FILE, e)
            return False


def _tv_bucket(sym):
    """Which EX_STATE bucket a TradingView symbol lives in (perp names end .P)."""
    return "tvp" if sym.endswith(".P") else "tvs"


def excluded_cfd(asset):
    """CFD brokers the user removed for ONE asset in the Exchange menu (the
    BTCUSD / XAUUSD broker lists are separate, user request 2026-11-27)."""
    return {b for b in EX_STATE["cfd"]["removed"].get(asset, [])
            if b in TV_BROKERS[asset]}


def excluded_tv(sym):
    """TV exchange feeds of one symbol the user removed in the Exchange menu."""
    return set(EX_STATE[_tv_bucket(sym)][sym]["removed"])


def merged_tvs(sym):
    """[(exch, volume, live)] of one TV spot list ranked by 24h value (USDT)
    descending. Fresh scanner values win; while live values exist, exchanges
    the scanner did not report count as zero (dead feed). Without any live
    value the static scan (TV_SCAN_DATES) is used."""
    live = EX_STATE["tvs"][sym]["vol"]
    if live:
        out = [(e, float(live.get(e, 0.0))) for e, _v in TV_CRYPTO_SPOT[sym]]
    else:
        out = [(e, float(v)) for e, v in TV_CRYPTO_SPOT[sym]]
    out.sort(key=lambda x: (-x[1], x[0]))
    return [(e, v, bool(live)) for e, v in out]


def merged_tvp(sym):
    """Same as merged_tvs() for one TV perpetual list (raw contract units)."""
    live = EX_STATE["tvp"][sym]["vol"]
    if live:
        out = [(e, float(live.get(e, 0.0))) for e, _v in TV_CRYPTO_PERP[sym]]
    else:
        out = [(e, float(v)) for e, v in TV_CRYPTO_PERP[sym]]
    out.sort(key=lambda x: (-x[1], x[0]))
    return [(e, v, bool(live)) for e, v in out]


def merged_cfd(asset):
    """[(broker, vols)] of ONE asset's CFD brokers ranked by the 24h tick
    volume of THAT asset's symbol (XAUUSD for XAU, BTCUSD for BTC)
    descending; brokers never measured keep the static report order after
    the measured ones. vols = None when unmeasured."""
    sym = TV_SYMBOLS[asset]
    vol = EX_STATE["cfd"]["vol"]
    meas = [b for b in TV_BROKERS[asset] if b in vol]
    rest = [b for b in TV_BROKERS[asset] if b not in vol]
    meas.sort(key=lambda b: -(float(vol[b].get(sym) or 0)))
    return [(b, vol[b]) for b in meas] + [(b, None) for b in rest]


def merged_ccxt():
    """[(label, vol)] of the ccxt exchanges ranked by the last measured 24h
    volume (BTC spot + swap) descending; never-measured ones keep the static
    rank order after the measured ones."""
    vol = EX_STATE["ccxt"]["vol"]
    meas = [l for l, _ in EXCHANGES if l in vol]
    rest = [l for l, _ in EXCHANGES if l not in vol]
    meas.sort(key=lambda l: -(float(vol[l] or 0)))
    return [(l, vol[l]) for l in meas] + [(l, None) for l in rest]


def _now_label():
    return datetime.now(TZ).strftime("%Y-%m-%d %H:%M")


def _parse_ts(label):
    try:
        return datetime.strptime(str(label), "%Y-%m-%d %H:%M").replace(tzinfo=TZ)
    except Exception:  # noqa: BLE001
        return None


_TV_SCAN_HDR = {
    "Content-Type": "application/json", "Accept": "application/json",
    "Origin": "https://www.tradingview.com",
    "Referer": "https://www.tradingview.com/screener/",
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"),
}


def _tv_scan(market, name):
    """One TradingView scanner request: every feed of `name` in one market.
    Returns [(exchange, volume, close)]; [] on any error (best-effort)."""
    body = json.dumps({"filter": [{"left": "name", "operation": "equal",
                                   "right": name}],
                       "columns": ["name", "exchange", "close", "volume"],
                       "range": [0, 400]}).encode()
    proxy = os.getenv("PROXY", "").strip()
    opener = urllib.request.build_opener(urllib.request.ProxyHandler(
        {"http": proxy, "https": proxy} if proxy else None))
    for attempt in range(2):
        try:
            req = urllib.request.Request(
                f"https://scanner.tradingview.com/{market}/scan",
                data=body, headers=_TV_SCAN_HDR)
            with opener.open(req, timeout=25) as r:
                data = json.loads(r.read().decode()).get("data", [])
            out = []
            for it in data:
                d = it.get("d") or []
                if len(d) >= 4:
                    out.append((str(d[1] or ""), d[3], d[2]))
            return out
        except Exception as e:  # noqa: BLE001
            log.debug("TV scanner %s %s failed: %s", market, name, str(e)[:80])
            if attempt == 0:
                time.sleep(10)
    return []


def _new_tv_session():
    """Anonymous tvDatafeed session for the CFD volume fallback thread."""
    from io import StringIO
    from contextlib import redirect_stdout
    logging.getLogger().setLevel(logging.ERROR)
    buf = StringIO()
    with redirect_stdout(buf):
        from tvDatafeed import TvDatafeed
        return TvDatafeed()


def _tv_hour_interval():
    from tvDatafeed import Interval
    return Interval.in_1_hour


def refresh_tv_volumes(force=False, ui=None):
    """Re-rank every TradingView list by the CURRENT 24h volume. Runs in a
    background thread at every program start (user request 2026-11-27):
      1. crypto scanner: fresh 24h volume of every TV spot / TV perp symbol,
      2. CFD scanner: 24h tick volume of XAUUSD / BTCUSD per broker,
      3. tvDatafeed fallback for the brokers the scanner does not report
         (throttled to one full pass per CFD_REFRESH_HOURS; force=True
         bypasses the throttle and re-measures ALL brokers).
    Best-effort: on any failure the last measured ranking stays in place."""
    def emit(kind, payload):
        if ui:
            try:
                ui(kind, payload)
            except Exception:  # noqa: BLE001
                pass

    def apply_crypto_scan(sym, rows):
        """Fold one scanner result into EX_STATE (spot = vol*close USDT,
        perp = raw contract units - same metrics as the static lists)."""
        perp = sym.endswith(".P")
        known = {e for e, _v in (TV_CRYPTO_PERP if perp else TV_CRYPTO_SPOT)[sym]}
        fresh = {}
        for exch, v, close in rows:
            if exch not in known:
                continue
            try:
                v = float(v or 0)
            except (TypeError, ValueError):
                v = 0.0
            if not perp:
                try:
                    v = v * float(close or 0)   # 24h traded value in USDT
                except (TypeError, ValueError):
                    continue                    # no price -> keep the static value
            fresh[exch] = v
        if fresh:
            EX_STATE[_tv_bucket(sym)][sym]["vol"] = fresh
            EX_STATE[_tv_bucket(sym)][sym]["ts"] = _now_label()

    def apply_cfd_rows(name, rows, scan_cfd):
        for exch, v, _close in rows:
            if exch not in TV_BROKERS_ALL:
                continue
            try:
                v = float(v or 0)
            except (TypeError, ValueError):
                continue
            scan_cfd.setdefault(exch, {})[name] = v

    t0 = time.time()

    # ---- 1. TV crypto spot + perpetual ---------------------------------
    # two rounds: a scanner 429 / timeout on one symbol must not cost the
    # whole ranking - failed symbols are retried once at the end
    todo = list(TV_CRYPTO_SPOT) + list(TV_CRYPTO_PERP)
    for rnd in (0, 1):
        retry = []
        for sym in todo:
            rows = _tv_scan("crypto", sym)
            if rows:
                apply_crypto_scan(sym, rows)
                time.sleep(TV_SCAN_GAP)
            else:
                retry.append(sym)
                time.sleep(5)
        todo = retry
        if retry and rnd == 0:
            log.info("TV volume scan: retrying %d symbol(s): %s", len(retry),
                     ", ".join(retry))
            time.sleep(20)
        elif retry:
            log.info("TV volume scan: %s - no scanner data, these lists keep "
                     "their last ranking", ", ".join(retry))

    # ---- 2. CFD scanner (XAUUSD / BTCUSD tick volume per broker) --------
    scan_cfd = {}
    cfd_names = ["XAUUSD", "BTCUSD"]
    for rnd in (0, 1):
        retry = []
        for name in cfd_names:
            rows = _tv_scan("cfd", name)
            if rows:
                apply_cfd_rows(name, rows, scan_cfd)
                time.sleep(TV_SCAN_GAP)
            else:
                retry.append(name)
                time.sleep(5)
        cfd_names = retry
        if retry and rnd == 0:
            time.sleep(20)
    vol = EX_STATE["cfd"]["vol"]
    for b, parts in scan_cfd.items():
        if len(parts) == 2:               # both symbols measured -> complete
            vol[b] = {"XAUUSD": parts["XAUUSD"], "BTCUSD": parts["BTCUSD"],
                      "sum": parts["XAUUSD"] + parts["BTCUSD"]}
        elif parts and b in vol and {"XAUUSD", "BTCUSD"} <= set(vol[b]):
            # the CFD scanner only reports XAUUSD (crypto CFDs are not in it):
            # refresh that one value inside a complete entry
            merged = dict(vol[b])
            merged.update(parts)
            merged["sum"] = merged["XAUUSD"] + merged["BTCUSD"]
            vol[b] = merged
    if scan_cfd:
        EX_STATE["cfd"]["ts"] = _now_label()

    # ---- 3. tvDatafeed fallback for the broker tick volumes -------------
    # (the scanner market 'cfd' covers only ~6 brokers' XAUUSD - the real
    #  XAUUSD + BTCUSD tick volumes come from hourly tvDatafeed bars, one
    #  full pass per CFD_REFRESH_HOURS)
    complete = {b for b, v in vol.items() if {"XAUUSD", "BTCUSD"} <= set(v)}
    if force:
        need = list(TV_BROKERS_ALL)
    else:
        last = _parse_ts(EX_STATE["cfd"]["full_ts"])
        stale = (last is None
                 or (datetime.now(TZ) - last) >= timedelta(hours=CFD_REFRESH_HOURS))
        if stale:
            need = list(TV_BROKERS_ALL)
        else:
            need = [b for b in TV_BROKERS_ALL if b not in complete]
            if need:
                log.info("CFD volumes: %d broker(s) still unmeasured", len(need))
            else:
                log.info("CFD volumes: full tvDatafeed pass skipped (last one %s, "
                         "one pass per %dh) - 'Refresh 24h volumes' forces it",
                         EX_STATE["cfd"]["full_ts"], CFD_REFRESH_HOURS)
    if need and tv_available():
        log.info("CFD volume fallback: measuring 24h tick volume of %d broker(s) "
                 "via tvDatafeed (XAUUSD + BTCUSD, ~%.0f s)...", len(need),
                 len(need) * 2 * (CFD_FALLBACK_DELAY + 0.6))
        try:
            tv = _new_tv_session()
        except Exception as e:  # noqa: BLE001
            tv = None
            log.info("tvDatafeed session failed (%s) - CFD volumes keep their "
                     "last values", str(e)[:80])
        if tv is not None:
            for b in need:
                got = {}
                for name in ("XAUUSD", "BTCUSD"):
                    try:
                        df = tv.get_hist(symbol=name, exchange=b,
                                         interval=_tv_hour_interval(), n_bars=27)
                        if df is not None and len(df):
                            got[name] = float(df["volume"].fillna(0).tail(24).sum())
                    except Exception:  # noqa: BLE001
                        pass
                    time.sleep(CFD_FALLBACK_DELAY)
                if len(got) == 2:
                    vol[b] = {"XAUUSD": got["XAUUSD"], "BTCUSD": got["BTCUSD"],
                              "sum": got["XAUUSD"] + got["BTCUSD"]}
                elif not got and b in vol:
                    vol.pop(b, None)      # feed died -> re-rank it to the bottom
            EX_STATE["cfd"]["ts"] = _now_label()
            EX_STATE["cfd"]["full_ts"] = _now_label()
    elif need and not tv_available():
        log.info("tvDatafeed not installed - CFD volumes keep their last values")

    exchange_state_save()
    n_s = sum(len(EX_STATE["tvs"][s]["vol"]) for s in TV_CRYPTO_SPOT)
    n_p = sum(len(EX_STATE["tvp"][s]["vol"]) for s in TV_CRYPTO_PERP)
    n_c = len(EX_STATE["cfd"]["vol"])
    msg = (f"Exchange lists re-ranked by current 24h volume in {time.time() - t0:.0f}s "
           f"(TV-spot {n_s}, TV-perp {n_p}, CFD {n_c}/{len(TV_BROKERS_ALL)} brokers measured)")
    log.info(msg)
    emit("exstate", msg)


exchange_state_load()

# XAU weekend closure, measured on the TradingView feeds (2026-11, 7 weekends,
# 6 brokers): the gold session ends Friday 17:00 New York and reopens Sunday
# 18:00 New York. In UTC: close 21:00 (US summer) / 22:00 (US winter), open
# 22:00 (US summer) / 23:00 (US winter) - i.e. in Iran time roughly Saturday
# 00:30/01:30 until Monday 01:30/02:30. BTC CFDs: 18 of 23 feeds trade 24/7;
# CXM, DARWINEX, FPMARKETS, OANDA and FX close their crypto CFD at Fri 17:00
# New York (measured Sat 2026-11-07) - stale CFD sources are dropped
# automatically, so no weekend signal can come from them.

TZ = timezone(timedelta(hours=3, minutes=30))   # Iran time, shown in all signal times
TZ_LABEL = "UTC+3:30"
MINUTE_MS = 60_000
DAY_MS = 86_400_000
FETCH_DELAY_SEC = 5
PAGE_LIMIT = 500
MAX_CONCURRENCY = 40
REQUEST_TIMEOUT_MS = 60000
LOAD_CONCURRENCY = 5
LOAD_RETRIES = 2
ZERO = (0.0, 0.0, 0.0, 0.0)

log = logging.getLogger("vc69v5")


# =====================================================================
# SETTINGS
# =====================================================================
def parse_tf_minutes(tf):
    tf = str(tf).strip().lower()
    try:
        n, unit = int(tf[:-1]), tf[-1]
        mult = {"m": 1, "h": 60, "d": 1440}[unit]
    except (ValueError, KeyError, IndexError):
        raise ValueError(f"Bad timeframe '{tf}' (use for example 3m, 2h, 1d)")
    if n <= 0:
        raise ValueError(f"Bad timeframe '{tf}'")
    return n * mult


# ---------------------------------------------------------------------
# Per-family signal rule (user request 2026-11-23, GUI-driven):
# A signal fires when ANY ONE market family (spot / futures / CFD /
# TV-spot / TV-perp) ON ITS OWN reaches BOTH thresholds taken straight
# from the app settings:
#   x = confirming exchanges of that family        >= "Minimum Exchange Count"
#   z = their volume as % of THAT family's volume  >= "Min weighted confirmation" x 100
# e.g. count=4 and confirmation=0.4 means a "Spot: 4/15/40" line alone
# fires the signal - even when every other family failed to confirm.
# The other families are never required; they are only REPORTED (the
# Telegram message and the Excel row show every traded family's triple
# anyway, passing or not). Small counts summed across families
# (e.g. 2+2+2 = 6) do NOT fire. The same rule applies to every coin
# (BTC/PEPE/ZEC/XAU); the former hardcoded per-asset SIGNAL_MIN_COUNTS
# table was removed - the GUI settings now drive the rule.
#
# History of the earlier interpretations that did NOT match this intent:
# - per-family AND gates (6 spot AND 6 futures AND 10 CFD AND 40%):
#   every family had to confirm on the same bar -> never fired, zero
#   signals on real runs. DISABLED 2026-11-10.
# - TOTAL confirming exchanges >= 6 across all families: contradicted
#   the explicit "2+2+2 = 6 must not fire" requirement.
# - hardcoded per-asset SIGNAL_MIN_COUNTS table: replaced by the GUI
#   thresholds on 2026-11-23 (user request).


@dataclass
class Params:
    chart_tfs: tuple = ("3m", "15m")        # default per user request 2026-11-23
    lower_tf: str = "1m"                   # default per user request 2026-11-23
    source: str = "close"
    different: int = 5
    min_vol: int = 69
    vol_sma_len: int = 20
    min_confirm: float = 0.1
    min_exchange_count: int = 2
    show_global: bool = False
    use_spot: bool = True
    use_futures: bool = True
    use_cfd: bool = True
    use_tv_spot: bool = True   # TradingView crypto spot feeds (BTCUSDT/PEPEUSDT/ZECUSDT)
    use_tv_perp: bool = True   # TradingView crypto perpetual feeds (USDT.P)
    exchanges: tuple = tuple(l for l, _ in EXCHANGES)
    history_asset: str = "BTC"
    history_days: int = 30
    tg_history: bool = True
    tg_token: str = ""
    tg_chat: str = ""
    proxy: str = ""
    tv_user: str = ""                      # optional free TradingView account
    tv_pass: str = ""
    live_assets: tuple = ()                # coins for 'Start live' (empty = ALL)
    # trade simulation of the history signals (user request 2026-11-30)
    trade_bars: int = 1000                 # chart candles tracked after each signal (max 5000)
    max_dd_pct: float = -10.0              # drawdown reached/exceeded -> LOSS
    min_profit_pct: float = 1.0            # min profit without the DD limit -> WIN

    def validate(self):
        if not self.chart_tfs:
            raise ValueError("Enter at least one chart timeframe")
        lm = parse_tf_minutes(self.lower_tf)
        for tf in self.chart_tfs:
            c = parse_tf_minutes(tf)
            if c < MIN_CHART_TF_MIN:
                raise ValueError(f"Chart timeframe {tf} is below the {MIN_CHART_TF_MIN}-minute minimum")
            if c <= lm:
                raise ValueError(f"Chart timeframe {tf} must be larger than the lower timeframe {self.lower_tf}")
            if c % lm:
                raise ValueError(f"Chart timeframe {tf} must be a multiple of the lower timeframe {self.lower_tf}")
        if self.source not in SOURCES:
            raise ValueError("Unknown source")
        if self.different < 1:
            raise ValueError("Different must be >= 1")
        if self.min_vol < 55:
            raise ValueError("Min Volume must be >= 55")
        if self.vol_sma_len < 1:
            raise ValueError("Volume SMA length must be >= 1")
        if not 0 <= self.min_confirm <= 1:
            raise ValueError("Minimum weighted confirmation must be between 0 and 1")
        if self.min_exchange_count < 1:
            raise ValueError("Minimum exchange count must be >= 1")
        if not (self.use_spot or self.use_futures or self.use_cfd
                or self.use_tv_spot or self.use_tv_perp):
            raise ValueError("Select at least one of spot/futures/CFD/TV spot/TV perpetual")
        if self.live_assets:
            if any(a not in ASSETS for a in self.live_assets):
                raise ValueError("Unknown live coin")
        if not self.exchanges and not (self.use_cfd or self.use_tv_spot
                                       or self.use_tv_perp):
            raise ValueError("Select at least one exchange, or enable the "
                             "TradingView feeds (CFD / TV spot / TV perpetual)")
        if self.history_asset != "ALL" and self.history_asset not in ASSETS:
            raise ValueError("Unknown history coin")
        if self.history_days < 1:
            raise ValueError("History days must be >= 1")
        if not 1 <= self.trade_bars <= 5000:
            raise ValueError("Trade window (candles) must be between 1 and 5000")
        if not -100 < self.max_dd_pct < 0:
            raise ValueError("Max drawdown % must be between -100 and 0 (exclusive)")
        if not 0 <= self.min_profit_pct <= 1000:
            raise ValueError("Min profit % must be between 0 and 1000")


# =====================================================================
# DATA STORE  (lower-timeframe candles in compact arrays)
# =====================================================================
class Series:
    """Closed candles of one market on one exchange, bar_min minutes each
    (the native lower timeframe, or 1m for exchanges without native candles)."""

    def __init__(self, label, symbol, factor=1.0, ex_label=None, bar_min=1,
                 coin=None):
        self.label = label                    # BINANCE-S / BINANCE-F / OANDA-C
        self.ex_label = ex_label or label
        self.symbol = symbol
        # the EXACT symbol this source trades (user request 2026-11-24: the
        # gold output must show the exact coin) - 'XAUUSDT.P' / 'XAUTUSDT' /
        # 'PAXGUSDT' / 'XAUUSD'; "" for sources built without it
        self.coin = coin or ""
        self.factor = factor                  # volume -> coin units
        self.bar_min = bar_min                # candle size in minutes (1 = aggregated 1m)
        self.ts = array("q")
        self.o, self.h, self.l, self.c, self.v = (array("d") for _ in range(5))
        self.covered_from = None              # oldest ts ever received

    def merge(self, rows, now_ms):
        for r in rows:
            try:
                ts = int(r[0])
                o, h, l, c, v = r[1], r[2], r[3], r[4], r[5]
            except (TypeError, IndexError, ValueError):
                continue
            if o is None or h is None or l is None or c is None or v is None:
                continue
            if ts + self.bar_min * MINUTE_MS > now_ms:   # candle still forming
                continue
            vals = (float(o), float(h), float(l), float(c), float(v) * self.factor)
            n = len(self.ts)
            if n == 0 or ts > self.ts[-1]:
                self.ts.append(ts)
                for arr, x in zip((self.o, self.h, self.l, self.c, self.v), vals):
                    arr.append(x)
            else:
                i = bisect_left(self.ts, ts)
                if i < n and self.ts[i] == ts:
                    for arr, x in zip((self.o, self.h, self.l, self.c, self.v), vals):
                        arr[i] = x
                else:
                    self.ts.insert(i, ts)
                    for arr, x in zip((self.o, self.h, self.l, self.c, self.v), vals):
                        arr.insert(i, x)
            if self.covered_from is None or ts < self.covered_from:
                self.covered_from = ts

    def prune(self, min_ts):
        i = bisect_left(self.ts, min_ts)
        if i > 0:
            for arr in (self.ts, self.o, self.h, self.l, self.c, self.v):
                del arr[:i]


# =====================================================================
# INDICATOR LOGIC
# =====================================================================
def src_value(mode, o, h, l, c):
    if mode == "close":
        return c
    if mode == "open":
        return o
    if mode == "high":
        return h
    if mode == "low":
        return l
    if mode == "hl2":
        return (h + l) / 2
    if mode == "hlc3":
        return (h + l + c) / 3
    if mode == "ohlc4":
        return (o + h + l + c) / 4
    return (h + l + 2 * c) / 4   # hlcc4


def lower_bars(s, lo_ms, hi_ms, L_ms, mode):
    """Aggregate the 1m candles in [lo_ms, hi_ms) into lower-timeframe bars."""
    i = bisect_left(s.ts, lo_ms)
    j = bisect_left(s.ts, hi_ms)
    bts, bsrc, bvol = [], [], []
    cur = None
    o = h = l = c = vol = 0.0
    for k in range(i, j):
        b = s.ts[k] // L_ms * L_ms
        if b != cur:
            if cur is not None:
                bts.append(cur)
                bsrc.append(src_value(mode, o, h, l, c))
                bvol.append(vol)
            cur = b
            o, h, l, vol = s.o[k], s.h[k], s.l[k], 0.0
        else:
            if s.h[k] > h:
                h = s.h[k]
            if s.l[k] < l:
                l = s.l[k]
        c = s.c[k]
        vol += s.v[k]
    if cur is not None:
        bts.append(cur)
        bsrc.append(src_value(mode, o, h, l, c))
        bvol.append(vol)
    return bts, bsrc, bvol


def chart_ohlc(s, C_ms, now_ms):
    """Closed chart-timeframe OHLC candles of ONE source for the trade
    simulation: (ts, o, h, l, c) lists, oldest -> newest, ts = bar START.
    A chart candle is included only when ALL of its minutes have closed
    (start + C_ms <= now_ms) - a still-forming candle is never measured."""
    ts, o, h, l, c = [], [], [], [], []
    cur = None
    O = H = L = C = 0.0
    for k in range(len(s.ts)):
        b = s.ts[k] // C_ms * C_ms
        if b + C_ms > now_ms:              # candle still forming - stop here
            break
        if b != cur:
            if cur is not None:
                ts.append(cur)
                o.append(O)
                h.append(H)
                l.append(L)
                c.append(C)
            cur = b
            O, H, L, C = s.o[k], s.h[k], s.l[k], s.c[k]
        else:
            if s.h[k] > H:
                H = s.h[k]
            if s.l[k] < L:
                L = s.l[k]
            C = s.c[k]
    if cur is not None:
        ts.append(cur)
        o.append(O)
        h.append(H)
        l.append(L)
        c.append(C)
    return ts, o, h, l, c


def chart_stats(bts, bsrc, bvol, C_ms):
    """ltfStats() summed per chart bar. Returns {chart_bar_start: [buy, sell, buyA, sellA]}.
    A chart bar that has lower-bar data but no direction flips gets an all-zero entry;
    a chart bar without ANY lower-bar data gets NO entry (key absent) - that is how
    'traded flat' is told apart from 'market closed' (e.g. the XAU weekend)."""
    out = {}
    for j in range(1, len(bts)):
        key = bts[j] // C_ms * C_ms
        st = out.get(key)
        if st is None:
            st = out[key] = [0.0, 0.0, 0.0, 0.0]
        cur, prev = bsrc[j], bsrc[j - 1]
        if cur == prev:
            continue
        v = bvol[j]
        active = v > bvol[j - 1]
        if cur > prev:
            st[0] += v
            if active:
                st[2] += v
        else:
            st[1] += v
            if active:
                st[3] += v
    return out


def hist_from_stats(stats, B, C_ms, N):
    """Stats of the last N TRADED chart bars ending at B (oldest -> newest).
    Chart bars with no entry (market closed, e.g. the XAU weekend) are skipped,
    so the window reaches further back - matching TradingView, whose chart has
    no bars at all for a closed market. Returns None while fewer than N traded
    bars exist in the available history (source still warming up)."""
    out = []
    k = 0
    max_back = N * 6                     # enough to cross long session breaks
    while len(out) < N and k < max_back:
        k += 1
        st = stats.get(B - k * C_ms)
        if st is not None:
            out.append(st)
    if len(out) < N:
        return None
    out.reverse()
    return out


def source_hist(s, B, C_ms, L_ms, p):
    """Live path: history of one source for the chart bar that closed at B (None = warming up).
    Aggregates the whole stored array so the SMA window can reach over a session
    break (weekend); hist_from_stats then picks the last N traded chart bars."""
    if s.covered_from is None:
        return None
    bts, bsrc, bvol = lower_bars(s, 0, B, L_ms, p.source)
    return hist_from_stats(chart_stats(bts, bsrc, bvol, C_ms), B, C_ms, p.vol_sma_len)


def ex_of(label):
    """BINANCE-S / BINANCE#2-S / BINANCE-TVP -> BINANCE (the '#k' part marks
    the k-th gold market of the same exchange - see find_gold_markets)."""
    return label.rsplit("-", 1)[0].split("#", 1)[0]


def _pair_kind(label):
    """Which symbol family a source belongs to:
    SPOT = ccxt spot + TV spot (BTCUSDT), PERP = ccxt futures + TV perpetual
    (BTCUSDT.P), CFD = the broker feeds (BTCUSD / XAUUSD)."""
    if label.endswith(TV_CFD_SUFFIX):
        return "CFD"
    if label.endswith((TV_CRYPTO_SUFFIX_S, "-S")):
        return "SPOT"
    return "PERP"


# display names of the gold families (the XAU coin pools ALL gold markets:
# every gold spot in one SPOT family, every gold perpetual in one PERP family)
GOLD_FAMILY = {"SPOT": "GOLDUSDT", "PERP": "GOLDUSDT.P", "CFD": "XAUUSD"}


def pair_name(asset, kind):
    """Display symbol of a family: BTC -> BTCUSDT / BTCUSDT.P / BTCUSD;
    the gold basket XAU -> GOLDUSDT / GOLDUSDT.P / XAUUSD."""
    if asset == "XAU":
        return GOLD_FAMILY[kind]
    if kind == "SPOT":
        return f"{asset}{QUOTE}"
    if kind == "PERP":
        return f"{asset}{QUOTE}.P"
    return TV_SYMBOLS.get(asset, f"{asset}USD")


# ---------------------------------------------------------------------
# EXACT gold coin per source (user request 2026-11-24: the signal output
# must name the exact coin - XAUUSD / XAUUSDT.P / PAXGUSDT / XAUTUSDT ...)
# The pooled gold families (SPOT/PERP/CFD) stay the SIGNAL rule; the exact
# coin is only reported next to them.
# ---------------------------------------------------------------------
_GOLD_KNOWN = ("XAU", "XAUT", "PAXG", "XAUM")


def gold_token(base):
    """The exact gold token of a ccxt base: XAU / XAUT / PAXG / XAUM.
    Bases like MEXC 'GOLD(XAUT)' map to XAUT; unknown contract bases
    (bingx NCCOXAUAUD2USD ...) are returned unchanged so they never get
    mixed into a real gold token's output."""
    b = (base or "").upper()
    if b in _GOLD_KNOWN:
        return b
    for tok in ("PAXG", "XAUT", "XAUM"):
        if tok in b:
            return tok
    return b


def _sym_disp(sym):
    """Compact display of a ccxt symbol, same convention as the app:
    'NCCOXAUAUD2USD/USDT:USDT' -> 'NCCOXAUAUD2USDUSDT.P' (used for contract
    bases that are no known gold token)."""
    return (sym or "").upper().replace(":USDT", ".P").replace("/", "")


def gold_coin_name(token, kind):
    """Exact display symbol of one gold token + market kind:
    XAU+CFD -> XAUUSD, XAU+PERP -> XAUUSDT.P, XAUT+SPOT -> XAUTUSDT,
    PAXG+SPOT -> PAXGUSDT, PAXG+PERP -> PAXGUSDT.P ..."""
    if kind == "CFD":
        return f"{token}USD"
    if kind == "PERP":
        return f"{token}USDT.P"
    return f"{token}USDT"


def gold_coin_of(kind, symbol, base):
    """Exact coin name of one gold ccxt source (kind SPOT/PERP).
    Known tokens get the clean name (MEXC 'GOLD(XAUT)' -> XAUTUSDT);
    unknown contract bases keep their own symbol so the output stays truthful."""
    tok = gold_token(base)
    if tok in _GOLD_KNOWN:
        return gold_coin_name(tok, kind)
    return _sym_disp(symbol)                   # NCC/NCF contracts keep their name


# display order of the exact gold coins (the three named instruments first,
# then the other gold tokens alphabetically)
GOLD_COIN_ORDER = ["XAUUSD", "XAUUSDT.P", "XAUTUSDT", "XAUTUSDT.P",
                   "PAXGUSDT", "PAXGUSDT.P"]


def coin_rank(name):
    """Sort key: XAUUSD / XAUUSDT.P / XAUT... / PAXG... first, everything
    else (XAUMUSDT, NCC... contracts) after, alphabetically."""
    if name in GOLD_COIN_ORDER:
        return (0, GOLD_COIN_ORDER.index(name), "")
    return (1, 0, name)


def pairs_text(asset, info):
    """'BTCUSDT 2/15/40, BTCUSDT.P 3/20/55, BTCUSD 1/18/12' - per symbol family:
    confirm count / checked count / confirming volume in percent of checked volume.
    Gold with an exact-coin map shows the EXACT coins instead of the pooled
    GOLDUSDT/GOLDUSDT.P families: 'XAUUSD 2/15/40, XAUUSDT.P 3/20/55, ...'."""
    if not info or not info.get("pairs"):
        return ""
    if asset == "XAU" and info.get("coin_pairs"):
        return ", ".join(f"{cn} {t[0]}/{t[1]}/{t[2]}"
                         for cn, t in info["coin_pairs"].items())
    return ", ".join(f"{pair_name(asset, k)} {t[0]}/{t[1]}/{t[2]}"
                     for k, t in info["pairs"].items())


def combine(per_ex, p, asset=None, tf=None, coin_map=None):
    """per_ex: [(label, hist)], hist = N tuples (buy, sell, buyA, sellA), newest last.
    asset/tf are accepted for call compatibility; the firing rule is the same
    for every coin and comes straight from Params (min_exchange_count /
    min_confirm) - see the per-family rule comment above.
    coin_map: {label: exact coin name} - when given, every signal also reports
    the EXACT coins (XAUUSD / XAUUSDT.P / PAXGUSDT / XAUTUSDT ...) that
    confirmed it, each with its own x/y/z triple (gold output 2026-11-24).
    A hist entry may be None (= that chart bar had no data, e.g. a CFD weekend
    bar); None bars are skipped and the volume SMA averages only traded bars."""
    cur_vol = {lab: (h[-1][0] + h[-1][1] if h[-1] is not None else 0.0)
               for lab, h in per_ex}
    total_vol = sum(v for v in cur_vol.values() if v > 0)

    buy_counter = sell_counter = 0.0
    buy_names, sell_names = [], []
    g_buy = g_sell = g_buy_a = g_sell_a = 0.0
    active = []   # sources that traded on this bar (denominator of the "x/y" counts)
    coin_of = coin_map or {}   # label -> exact coin name (gold output)

    for label, h in per_ex:
        cur = h[-1]
        if cur is None:               # this source did not trade on the current bar
            continue
        b, se, ba, sa = cur
        t_vol = b + se
        if t_vol <= 0:
            continue
        active.append(label)
        t_vol_a = ba + sa
        traded = [x for x in h if x is not None]
        vol_sma = sum(x[0] + x[1] for x in traded) / len(traded)
        r_buy = round(b / t_vol, 2) * 100
        r_sell = round(se / t_vol, 2) * 100
        r_buy_a = round(ba / t_vol_a, 2) * 100 if t_vol_a > 0 else 0
        r_sell_a = round(sa / t_vol_a, 2) * 100 if t_vol_a > 0 else 0

        is_buy = r_buy > r_buy_a + p.different and r_buy > p.min_vol and t_vol > vol_sma
        is_sell = r_sell > r_sell_a + p.different and r_sell > p.min_vol and t_vol > vol_sma
        weight = t_vol / total_vol
        if is_buy:
            buy_counter += weight
            buy_names.append((label, round(weight * 100)))
        if is_sell:
            sell_counter += weight
            sell_names.append((label, round(weight * 100)))
        g_buy += b
        g_sell += se
        g_buy_a += ba
        g_sell_a += sa

    res = {"buy": None, "sell": None, "global_buy": False, "global_sell": False,
           "used": len(per_ex)}

    def info(names, counter):
        # names: [(label, weight%)] -> shown as "BINANCE-S-15, BINANCE-F-20"
        # Counts are reported separately per market type, each as "x/y/z":
        # x = exchanges of that type confirming the signal,
        # y = exchanges of that type that traded on this bar,
        # z = the confirming volume as a percentage of that type's traded volume.
        def _ex(labels):
            return len({ex_of(n) for n in labels})
        nm_s = [n for n, _ in names if n.endswith("-S")]
        nm_f = [n for n, _ in names if n.endswith("-F")]
        nm_c = [n for n, _ in names if n.endswith(TV_CFD_SUFFIX)]
        nm_tvs = [n for n, _ in names if n.endswith(TV_CRYPTO_SUFFIX_S)]
        nm_tvp = [n for n, _ in names if n.endswith(TV_CRYPTO_SUFFIX_P)]
        act_s = [n for n in active if n.endswith("-S")]
        act_f = [n for n in active if n.endswith("-F")]
        act_c = [n for n in active if n.endswith(TV_CFD_SUFFIX)]
        act_tvs = [n for n in active if n.endswith(TV_CRYPTO_SUFFIX_S)]
        act_tvp = [n for n in active if n.endswith(TV_CRYPTO_SUFFIX_P)]

        def _volp(conf, grp):
            tv = sum(cur_vol.get(l, 0.0) for l in grp)
            if tv <= 0:
                return 0
            cv = sum(cur_vol.get(l, 0.0) for l in conf)
            return int(round(cv / tv * 100))

        # the EXACT coins of the confirming sources (gold basket: which gold
        # instrument really confirmed - XAUUSD / XAUUSDT.P / PAXGUSDT / XAUTUSDT)
        coins = []
        for n, _w in names:
            cn = coin_of.get(n)
            if cn and cn not in coins:
                coins.append(cn)
        coins.sort(key=coin_rank)

        return {"ex_s": _ex(nm_s),
                "ex_s_total": _ex(act_s),
                "ex_f": _ex(nm_f),
                "ex_f_total": _ex(act_f),
                "ex_c": _ex(nm_c),
                "ex_c_total": _ex(act_c),
                "ex_tvs": _ex(nm_tvs),
                "ex_tvs_total": _ex(act_tvs),
                "ex_tvp": _ex(nm_tvp),
                "ex_tvp_total": _ex(act_tvp),
                "volp_s": _volp(nm_s, act_s),
                "volp_f": _volp(nm_f, act_f),
                "volp_c": _volp(nm_c, act_c),
                "volp_tvs": _volp(nm_tvs, act_tvs),
                "volp_tvp": _volp(nm_tvp, act_tvp),
                "pct": round(counter * 100),
                "coins": coins,
                "names": [f"{n}-{w}" for n, w in names]}

    def pair_triples(side_names):
        """Per symbol family (SPOT / PERP / CFD) the triple (x, y, z):
        x = exchanges confirming the signal, y = exchanges checked on this bar
        (i.e. that really traded) and z = the confirming exchanges' volume as
        a percentage of that family's total volume. Example '2/15/40' =
        2 of 15 exchanges confirmed and they hold 40% of the checked volume.
        With a coin_map the SAME triple is also computed per EXACT coin
        (gold: XAUUSD / XAUUSDT.P / XAUTUSDT / PAXGUSDT ...) - reported, the
        pooled families stay the signal rule."""
        out = {}
        coin_out = {}
        coin_act = {}
        for l in active:
            cn = coin_of.get(l)
            if cn:
                coin_act.setdefault(cn, []).append(l)
        for kind in ("SPOT", "PERP", "CFD"):
            act_k = [l for l in active if _pair_kind(l) == kind]
            if not act_k:
                continue                      # e.g. PEPE has no CFD feeds at all
            y_ex = len({ex_of(l) for l in act_k})
            y_vol = sum(cur_vol.get(l, 0.0) for l in act_k)
            conf_k = [n for n, _w in side_names if _pair_kind(n) == kind]
            x_ex = len({ex_of(n) for n in conf_k})
            x_vol = sum(cur_vol.get(n, 0.0) for n in conf_k)
            z = int(round(x_vol / y_vol * 100)) if y_vol > 0 else 0
            out[kind] = (x_ex, y_ex, z)
        for cn, labs in coin_act.items():
            y_ex = len({ex_of(l) for l in labs})
            y_vol = sum(cur_vol.get(l, 0.0) for l in labs)
            conf_k = [n for n, _w in side_names if coin_of.get(n) == cn]
            x_ex = len({ex_of(n) for n in conf_k})
            x_vol = sum(cur_vol.get(n, 0.0) for n in conf_k)
            z = int(round(x_vol / y_vol * 100)) if y_vol > 0 else 0
            coin_out[cn] = (x_ex, y_ex, z)
        coin_out = {cn: coin_out[cn] for cn in sorted(coin_out, key=coin_rank)}
        return out, coin_out

    def gate_ok(names, counter):
        """User rule 2026-11-23 (GUI-driven): ANY ONE market family that on
        its own has (x >= p.min_exchange_count confirming exchanges AND
        z >= p.min_confirm*100 percent of THAT family's traded volume) fires
        the signal - the other families are reported but not required
        (2+2+2 across families never fires). The thresholds are the app
        settings 'Minimum Exchange Count' (= x) and 'Min weighted
        confirmation' (= z, 0-1 -> percent)."""
        need_n = p.min_exchange_count
        need_w = int(round(p.min_confirm * 100))
        d = info(names, counter)
        for key in ("s", "f", "c", "tvs", "tvp"):
            if d.get(f"ex_{key}_total", 0) <= 0:
                continue                    # family did not trade on this bar
            if d[f"ex_{key}"] >= need_n and d.get(f"volp_{key}", 0) >= need_w:
                return True
        return False

    if gate_ok(buy_names, buy_counter):
        res["buy"] = info(buy_names, buy_counter)
        res["buy"]["pairs"], res["buy"]["coin_pairs"] = pair_triples(buy_names)
    if gate_ok(sell_names, sell_counter):
        res["sell"] = info(sell_names, sell_counter)
        res["sell"]["pairs"], res["sell"]["coin_pairs"] = pair_triples(sell_names)

    res["used"] = len(active)         # sources that really traded on this bar

    if p.show_global and total_vol > 0:
        total_hist = []
        for k in range(len(per_ex[0][1])):
            total_hist.append(sum(v for v in (h[k][0] + h[k][1]
                                              for _, h in per_ex if h[k] is not None) if v > 0))
        traded_tot = [v for v in total_hist if v > 0]
        g_sma = sum(traded_tot) / len(traded_tot) if traded_tot else 0.0
        g_vol_a = g_buy_a + g_sell_a
        rgb = round(g_buy / total_vol, 2) * 100
        rgs = round(g_sell / total_vol, 2) * 100
        rgba = round(g_buy_a / g_vol_a, 2) * 100 if g_vol_a > 0 else 0
        rgsa = round(g_sell_a / g_vol_a, 2) * 100 if g_vol_a > 0 else 0
        res["global_buy"] = rgb > rgba + p.different and rgb > p.min_vol and total_vol > g_sma
        res["global_sell"] = rgs > rgsa + p.different and rgs > p.min_vol and total_vol > g_sma
    return res


# =====================================================================
# SIGNAL LEDGER  (2026-12: per-exchange quality data, shared by the Windows
# program and the GitHub bot - same columns, so the two files can be merged)
# =====================================================================
# For every closed chart bar and EVERY source that passes the indicator's own
# conditions on its own (buy% > Min Volume, buy% > active% + Different, volume
# above its SMA) - WITHOUT the weight / exchange-count rule - one row is written
# to data/signals_YYYY-MM-DD.csv (UTC day of the bar). "final" = 1 when the
# combined signal of that side fired on the same bar. The reference candles of
# every coin are written to data/prices_YYYY-MM-DD.csv, so the outcome of each
# row (take-profit / stop-loss, same rule as trade_outcome) can be measured later.
LEDGER_ENABLED = os.environ.get("VC69V5_LEDGER", "1") != "0"
LEDGER_PRICES = True
LEDGER_DIR = os.environ.get("VC69V5_LEDGER_DIR") or os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "data")
LEDGER_RETENTION_DAYS = 45
SIGNAL_LEDGER_COLS = ["ts_ms", "bar_open", "coin", "chart_tf", "lower_tf", "source", "market",
                      "exchange", "side", "side_pct", "act_pct", "volume", "final", "origin"]
PRICE_LEDGER_COLS = ["ts_ms", "coin", "chart_tf", "open", "high", "low", "close", "ref_source"]


def source_flags(h, p):
    """The indicator test of ONE source on the newest bar of its history `h`
    (same formula as combine(), without any weight / count rule).
    Returns None when the source did not trade, else a dict."""
    cur = h[-1]
    if cur is None:
        return None
    b, se, ba, sa = cur
    t_vol = b + se
    if t_vol <= 0:
        return None
    t_vol_a = ba + sa
    traded = [x for x in h if x is not None]
    vol_sma = sum(x[0] + x[1] for x in traded) / len(traded)
    r_buy = round(b / t_vol, 2) * 100
    r_sell = round(se / t_vol, 2) * 100
    r_buy_a = round(ba / t_vol_a, 2) * 100 if t_vol_a > 0 else 0
    r_sell_a = round(sa / t_vol_a, 2) * 100 if t_vol_a > 0 else 0
    return {
        "buy": r_buy > r_buy_a + p.different and r_buy > p.min_vol and t_vol > vol_sma,
        "sell": r_sell > r_sell_a + p.different and r_sell > p.min_vol and t_vol > vol_sma,
        "buy_pct": r_buy, "sell_pct": r_sell, "buy_act": r_buy_a, "sell_act": r_sell_a,
        "vol": t_vol,
    }


def market_code(label):
    """S / F (ccxt spot / futures), CFD, TVS / TVP (TradingView spot / perpetual)."""
    if label.endswith(TV_CFD_SUFFIX):
        return "CFD"
    if label.endswith(TV_CRYPTO_SUFFIX_S):
        return "TVS"
    if label.endswith(TV_CRYPTO_SUFFIX_P):
        return "TVP"
    return "F" if label.endswith("-F") else "S"


def signal_ledger_rows(per_ex, p, coin, tf, B, C_ms, finals, origin):
    """One row per source that passes the indicator test on its own."""
    rows = []
    t_open = B - C_ms
    opened = fmt_time(t_open)
    for label, h in per_ex:
        f = source_flags(h, p)
        if f is None:
            continue
        for side, key in (("BUY", "buy"), ("SELL", "sell")):
            if not f[key]:
                continue
            rows.append([t_open, opened, coin, tf, p.lower_tf, label, market_code(label),
                         ex_of(label), side, round(f[key + "_pct"], 1), round(f[key + "_act"], 1),
                         "%.6g" % f["vol"], 1 if side in finals else 0, origin])
    return rows


def price_ledger_row(lst, coin, tf, C_ms, B):
    """The reference candle (chart timeframe) of the bar that closed at B."""
    t_open = B - C_ms
    for s in price_reference_order(lst):
        ts, o, h, l, c = chart_ohlc(s, C_ms, B)
        if ts and ts[-1] == t_open:
            return [t_open, coin, tf, "%.10g" % o[-1], "%.10g" % h[-1], "%.10g" % l[-1],
                    "%.10g" % c[-1], s.label]
    return None


def _ledger_day(ts_ms):
    return datetime.fromtimestamp(ts_ms / 1000, tz=timezone.utc).strftime("%Y-%m-%d")


def ledger_append(kind, rows):
    """Append rows to data/<kind>_<UTC day>.csv (header on a new file);
    rows already present (same key) are skipped, so re-evaluating a bar never duplicates."""
    import csv
    cols = {"signals": SIGNAL_LEDGER_COLS, "prices": PRICE_LEDGER_COLS,
            "reverse": REVERSE_COLS}[kind]
    names = {"signals": ("ts_ms", "coin", "chart_tf", "lower_tf", "source", "side", "origin"),
             "prices": ("ts_ms", "coin", "chart_tf"),
             "reverse": ("ts_ms", "coin", "chart_tf", "lower_tf", "signal_side", "origin")}[kind]
    idx = [cols.index(n) for n in names]
    by_day = {}
    for r in rows:
        by_day.setdefault(_ledger_day(int(r[0])), []).append(r)
    os.makedirs(LEDGER_DIR, exist_ok=True)
    for day, day_rows in by_day.items():
        path = os.path.join(LEDGER_DIR, f"{kind}_{day}.csv")
        seen = set()
        new_file = not os.path.exists(path)
        if not new_file:
            with open(path, newline="", encoding="utf-8") as f:
                rd = csv.reader(f)
                next(rd, None)
                for row in rd:
                    if len(row) >= len(cols):
                        seen.add(tuple(row[i] for i in idx))
        out = []
        for r in day_rows:
            key = tuple(str(r[i]) for i in idx)
            if key in seen:
                continue
            seen.add(key)
            out.append(r)
        if not out and not new_file:
            continue
        with open(path, "a", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            if new_file:
                w.writerow(cols)
            w.writerows(out)


def ledger_prune(days=None):
    """Delete ledger files older than `days` (UTC day in the file name)."""
    import re
    keep = LEDGER_RETENTION_DAYS if days is None else days
    if not os.path.isdir(LEDGER_DIR):
        return 0
    cutoff = _ledger_day(int(time.time() * 1000) - keep * 86400 * 1000)
    n = 0
    for name in os.listdir(LEDGER_DIR):
        m = re.fullmatch(r"(signals|prices|reverse)_(\d{4}-\d{2}-\d{2})\.csv", name)
        if m and m.group(2) < cutoff:
            try:
                os.remove(os.path.join(LEDGER_DIR, name))
                n += 1
            except OSError:
                pass
    return n


def ledger_record(per_ex, p, coin, tf, B, C_ms, res, lst, origin):
    """Record one evaluated bar. Never raises - the ledger must not break signals."""
    if not LEDGER_ENABLED:
        return
    try:
        finals = {side for side, _ in signals_from(res)}
        rows = signal_ledger_rows(per_ex, p, coin, tf, B, C_ms, finals, origin)
        if rows:
            ledger_append("signals", rows)
        if LEDGER_PRICES:
            pr = price_ledger_row(lst, coin, tf, C_ms, B)
            if pr:
                ledger_append("prices", [pr])
    except Exception as e:  # noqa: BLE001
        log.warning("ledger write failed: %s", e)


# ---------------------------------------------------------------------
# REVERSE-POSITION RESEARCH (live bot; the history columns are in compute_history)
# ---------------------------------------------------------------------
# A final BUY/SELL signal is followed by a candle of the OPPOSITE colour on the
# price reference (BUY then red, SELL then green): the bot "enters" the OPPOSITE
# position at the close of that next candle and tracks it with the normal
# take-profit / drawdown rule (trade_outcome). One row per event in
# data/reverse_YYYY-MM-DD.csv; the result columns are completed on later runs
# from the reference candles of data/prices_*.csv.
REVERSE_COLS = ["ts_ms", "bar_open", "coin", "chart_tf", "lower_tf", "signal_side",
                "reverse_side", "next_open", "next_close", "entry_price", "entry_ts_ms",
                "max_profit_pct", "max_dd_pct", "result", "status", "origin"]
REVERSE_MAX_DAYS = 14          # a row is closed after this many days even without a result


def reverse_side_for(side, o, c):
    """Opposite position when the next candle has the opposite colour, else None."""
    if side == "BUY" and c < o:
        return "SELL"
    if side == "SELL" and c > o:
        return "BUY"
    return None


def _ledger_files(kind):
    import re
    out = []
    if os.path.isdir(LEDGER_DIR):
        for name in sorted(os.listdir(LEDGER_DIR)):
            m = re.fullmatch(kind + r"_(\d{4}-\d{2}-\d{2})\.csv", name)
            if m:
                out.append((m.group(1), os.path.join(LEDGER_DIR, name)))
    return out


def load_price_candles(coin, tf, since_ms):
    """Reference candles of (coin, chart tf) from data/prices_*.csv, oldest first:
    (ts, open, high, low, close)."""
    since_day = _ledger_day(since_ms)
    cand = {}
    for day, path in _ledger_files("prices"):
        if day < since_day:
            continue
        with open(path, newline="", encoding="utf-8") as f:
            rd = csv.reader(f)
            next(rd, None)
            for r in rd:
                if len(r) >= 7 and r[1] == coin and r[2] == tf:
                    try:
                        cand[int(r[0])] = (float(r[3]), float(r[4]), float(r[5]), float(r[6]))
                    except ValueError:
                        pass
    ts = sorted(cand)
    return ts, [cand[t][0] for t in ts], [cand[t][1] for t in ts], \
        [cand[t][2] for t in ts], [cand[t][3] for t in ts]


def reverse_process_pending(pending, now_ms):
    """pending = [{coin, tf, ltf, side, B, C}], B = CLOSE time of the signal candle.
    When the next candle (start B) has closed, decide the reverse position and write
    its row. Returns (still_pending, new_rows). Never raises."""
    keep, rows = [], []
    try:
        due = [it for it in pending if now_ms >= int(it["B"]) + int(it["C"])]
        keep = [it for it in pending if it not in due]
        cache = {}
        since = min((int(it["B"]) for it in due), default=now_ms) - 86400000
        for it in due:
            B, C = int(it["B"]), int(it["C"])
            key = (it["coin"], it["tf"])
            if key not in cache:
                cache[key] = load_price_candles(it["coin"], it["tf"], since)
            ts, ro, rh, rl, rc = cache[key]
            i = bisect_left(ts, B)
            if i >= len(ts) or ts[i] != B:           # the next candle is not recorded (yet)
                if now_ms - (B + C) < 12 * 3600 * 1000:
                    keep.append(it)
                continue
            rside = reverse_side_for(it["side"], ro[i], rc[i])
            if rside is None:
                continue
            rows.append([B - C, fmt_time(B - C), it["coin"], it["tf"], it["ltf"], it["side"],
                         rside, "%.10g" % ro[i], "%.10g" % rc[i], "%.10g" % rc[i], B + C,
                         "", "", "", "open", it.get("origin", "gh")])
        if rows:
            ledger_append("reverse", rows)
    except Exception as e:  # noqa: BLE001
        log.warning("reverse research (new rows) failed: %s", e)
        keep = list(pending)
    return keep, rows


def reverse_update(p, now_ms):
    """Complete the max profit / max drawdown / result of every open reverse row from
    the reference candles in data/prices_*.csv. Returns the number of rows changed."""
    changed_rows = 0
    try:
        cache = {}
        since = now_ms - (REVERSE_MAX_DAYS + 2) * 86400000
        for day, path in _ledger_files("reverse"):
            with open(path, newline="", encoding="utf-8") as f:
                rows = list(csv.reader(f))
            if len(rows) < 2:
                continue
            head, body = rows[0], rows[1:]
            ix = {n: head.index(n) for n in REVERSE_COLS if n in head}
            if len(ix) < len(REVERSE_COLS):
                continue
            dirty = False
            for r in body:
                if len(r) < len(REVERSE_COLS) or r[ix["status"]] != "open":
                    continue
                coin, tf = r[ix["coin"]], r[ix["chart_tf"]]
                C = parse_tf_minutes(tf) * MINUTE_MS
                entry_ts = int(r[ix["entry_ts_ms"]])
                age = now_ms - entry_ts
                key = (coin, tf)
                if key not in cache:
                    ts, ro, rh, rl, rc = load_price_candles(coin, tf, since)
                    cache[key] = (ts, {t: k for k, t in enumerate(ts)}, rh, rl, rc)
                ts, rm, rh, rl, rc = cache[key]
                close, mfe, mdd, verdict = trade_outcome(
                    rm, rh, rl, rc, r[ix["reverse_side"]], entry_ts, C, p)
                if close == "":                      # the entry candle is not in the ledger
                    if age > 12 * 3600 * 1000:
                        r[ix["status"]] = "nodata"
                        dirty = True
                        changed_rows += 1
                    continue
                n_after = len(ts) - bisect_left(ts, entry_ts)
                done = verdict in ("WIN", "LOSS") or n_after >= p.trade_bars \
                    or age > REVERSE_MAX_DAYS * 86400000
                new = [str(mfe), str(mdd), verdict, "done" if done else "open"]
                old = [r[ix["max_profit_pct"]], r[ix["max_dd_pct"]], r[ix["result"]], r[ix["status"]]]
                if new != old:
                    r[ix["max_profit_pct"]], r[ix["max_dd_pct"]], r[ix["result"]], r[ix["status"]] = new
                    dirty = True
                    changed_rows += 1
            if dirty:
                tmp = path + ".tmp"
                with open(tmp, "w", newline="", encoding="utf-8") as f:
                    csv.writer(f).writerows([head] + body)
                os.replace(tmp, path)
    except Exception as e:  # noqa: BLE001
        log.warning("reverse research (update) failed: %s", e)
    return changed_rows


def signals_from(res):
    out = []
    if res["buy"]:
        out.append(("BUY", res["buy"]))
    if res["sell"]:
        out.append(("SELL", res["sell"]))
    if res["global_buy"]:
        out.append(("GLOBAL LONG", None))
    if res["global_sell"]:
        out.append(("GLOBAL SHORT", None))
    return out


def fmt_time(ms):
    return datetime.fromtimestamp(ms / 1000, tz=TZ).strftime("%Y-%m-%d %H:%M")


def asset_quote(asset):
    """The gold basket XAU is shown as XAU/USD (the CFD gold quote);
    everything else trades vs USDT."""
    return "USD" if asset == "XAU" else QUOTE


# ---------------------------------------------------------------------
# XAU weekend closure (the gold session: closed from Friday 17:00 New York
# until Sunday 18:00 New York - see the comment above TV_FETCH_DELAY)
# ---------------------------------------------------------------------
def _nth_sunday_utc(year, month, n):
    """Datetime of the n-th Sunday of a month, 00:00 UTC."""
    d = datetime(year, month, 1, tzinfo=timezone.utc)
    return d + timedelta(days=(6 - d.weekday()) % 7 + 7 * (n - 1))


def us_dst_active(dt):
    """US daylight saving: 2nd Sunday of March 07:00 UTC - 1st Sunday of November 06:00 UTC."""
    start = _nth_sunday_utc(dt.year, 3, 2).replace(hour=7)
    end = _nth_sunday_utc(dt.year, 11, 1).replace(hour=6)
    return start <= dt < end


def xau_weekend_closed(now_ms):
    """Is the XAU CFD session inside the weekend closure? -> (closed, reopen_ms).
    Friday close 21:00 UTC (US summer) / 22:00 UTC (winter), Sunday open
    22:00 UTC (summer) / 23:00 UTC (winter) - measured on the broker feeds."""
    dt = datetime.fromtimestamp(now_ms / 1000, tz=timezone.utc)

    def reopen_ms(sunday):
        # the open hour follows the DST regime valid on that Sunday (12:00 UTC
        # is always past the 06:00/07:00 UTC switch and before the evening open)
        h = 22 if us_dst_active(sunday.replace(hour=12)) else 23
        return int(sunday.replace(hour=h, minute=0, second=0,
                                  microsecond=0).timestamp() * 1000)

    wd = dt.weekday()                              # Mon=0 .. Sun=6
    if wd == 5:                                    # Saturday: reopens tomorrow evening
        return True, reopen_ms(dt + timedelta(days=1))
    if wd == 6:                                    # Sunday before the 18:00 NY open
        r = reopen_ms(dt)
        if now_ms < r:
            return True, r
        return False, 0
    if wd == 4:                                    # Friday after the 17:00 NY close
        close_h = 21 if us_dst_active(dt) else 22
        if dt >= dt.replace(hour=close_h, minute=0, second=0, microsecond=0):
            return True, reopen_ms(dt + timedelta(days=2))
    return False, 0


def counts_line(info):
    """'Spot: x/y/z | Futures: x/y/z | CFD: x/y/z | TV-Spot: x/y/z | TV-Perp: x/y/z'
    - only the market types that exist. z = the confirming exchanges' volume
    as a percentage of that market type's total traded volume on the bar
    (same method as the per-family triple in pairs_text)."""
    def _t(a, b, v):
        return f"{a}/{b}/{v}"
    parts = []
    if info.get("ex_s_total"):
        parts.append(f"Spot: {_t(info['ex_s'], info['ex_s_total'], info.get('volp_s', 0))}")
    if info.get("ex_f_total"):
        parts.append(f"Futures: {_t(info['ex_f'], info['ex_f_total'], info.get('volp_f', 0))}")
    if info.get("ex_c_total"):
        parts.append(f"CFD: {_t(info['ex_c'], info['ex_c_total'], info.get('volp_c', 0))}")
    if info.get("ex_tvs_total"):
        parts.append(f"TV-Spot: {_t(info['ex_tvs'], info['ex_tvs_total'], info.get('volp_tvs', 0))}")
    if info.get("ex_tvp_total"):
        parts.append(f"TV-Perp: {_t(info['ex_tvp'], info['ex_tvp_total'], info.get('volp_tvp', 0))}")
    return " | ".join(parts)


def format_signal(side, asset, tf, ltf, B, info):
    """Telegram text, exactly the requested shape (one market type per line,
    triplet x/y/z = confirm / checked / confirming volume % of that group):
        🟢 BUY  BTC/USDT  3m / 1m
        Spot: 1/14/27
        Futu: 5/14/79
        CFD: 3/22/16
        TVS: 1/18/11
        TVF: 6/18/26
        Weight: 19%
        2026-11-09 10:18
    The bottom time is the bar START in Tehran time; no timezone label.
    Gold signals add the EXACT coins that confirmed (user request 2026-11-24):
        Coins: XAUUSD, XAUUSDT.P, PAXGUSDT"""
    head = {"BUY": "🟢 BUY", "SELL": "🔴 SELL", "GLOBAL LONG": "🔵 GLOBAL LONG",
            "GLOBAL SHORT": "🟡 GLOBAL SHORT"}[side]
    lines = [f"{head}  {asset}/{asset_quote(asset)}  {tf} / {ltf}"]
    if info:
        for name, key in (("Spot", "s"), ("Futu", "f"), ("CFD", "c"),
                          ("TVS", "tvs"), ("TVF", "tvp")):
            tot = info.get(f"ex_{key}_total", 0)
            if tot:
                lines.append(f"{name}: {info[f'ex_{key}']}/{tot}/{info.get(f'volp_{key}', 0)} ")
        if asset == "XAU" and info.get("coins"):
            lines.append(f"Coins: {', '.join(info['coins'])}")
        lines.append(f"Weight: {info['pct']}%")
    # B is the bar close time; display the bar START (open) time,
    # matching TradingView's bar labels
    lines.append(fmt_time(B - parse_tf_minutes(tf) * MINUTE_MS) + " ")
    return "\n".join(lines)


def history_assets_for(p):
    """Coins scanned by 'Check history': one coin, or every coin when the
    History dropdown is set to ALL. XAU is the gold basket - it always has
    sources (the 24/7 gold markets); the CFD brokers only add the XAUUSD
    family on top when they are enabled."""
    if p.history_asset != "ALL":
        return [p.history_asset]
    return list(ASSETS)


PRICE_REF_MAX_DEV = 0.004      # a reference may deviate at most 0.4% from the consensus
PRICE_REF_SAMPLES = 30         # sample times used for the consensus (cheap)


def price_consensus_dev(sources):
    """{id(source): median |close / consensus - 1|}. The consensus is the median close
    of all sources at the same sample times, spread over the period most of the
    sources cover. About PRICE_REF_SAMPLES x number-of-sources look-ups only."""
    from bisect import bisect_right
    have = [s for s in sources if len(s.ts)]
    if len(have) < 4:
        return {}
    t_end = max(s.ts[-1] for s in have)
    t_lo = sorted(s.ts[0] for s in have)[len(have) // 2]       # covered by half of the sources
    if t_end - t_lo < 3600 * 1000:
        t_lo = t_end - 6 * 3600 * 1000
    n = PRICE_REF_SAMPLES
    devs = {id(s): [] for s in have}
    for k in range(n):
        t = t_lo + (t_end - t_lo) * k / (n - 1)
        cl = []
        for s in have:
            i = bisect_right(s.ts, t) - 1
            if i < 0 or t - s.ts[i] > 2 * max(getattr(s, "bar_min", 1), 1) * 60000:
                continue
            if s.c[i] > 0:
                cl.append((s, s.c[i]))
        if len(cl) < 4:
            continue
        vals = sorted(c for _, c in cl)
        med = vals[len(vals) // 2] if len(vals) % 2 else (vals[len(vals) // 2 - 1] + vals[len(vals) // 2]) / 2
        for s, c in cl:
            devs[id(s)].append(abs(c / med - 1.0))
    out = {}
    for key, v in devs.items():
        if len(v) >= 5:
            v.sort()
            out[key] = v[len(v) // 2]
    return out


def price_reference_order(sources):
    """Price-reference ranking of the trade simulation (user request
    2026-12-01): the source whose downloaded candle data reaches FURTHEST
    BACK in time (smallest first candle) comes first - e.g. with 30 history
    days, a feed that delivered the full 30 days beats feeds that delivered
    only 15 or 7 days. Sources whose oldest candle lies within 1 hour of the
    very oldest one count as tied (all delivered the full range) and keep the
    list order (= 24h volume rank); the others follow, oldest first. Later
    entries are the fallback when an earlier one has no candle at a signal."""
    have = [s for s in sources if len(s.ts)]
    if not have:
        return []
    first = {id(s): s.ts[0] for s in have}
    oldest = min(first.values())
    tied = [s for s in have if first[id(s)] <= oldest + 3600 * 1000]
    rest = sorted((s for s in have if first[id(s)] > oldest + 3600 * 1000),
                  key=lambda s: first[id(s)])
    ordered = tied + rest
    # 2026-12: a reference whose price is far from the real market (seen with ZEC)
    # is moved to the END of the list; sources close to the consensus keep the order.
    dev = price_consensus_dev(have)
    good = [s for s in ordered if dev.get(id(s), 0.0) <= PRICE_REF_MAX_DEV]
    bad = sorted((s for s in ordered if dev.get(id(s), 0.0) > PRICE_REF_MAX_DEV),
                 key=lambda s: dev[id(s)])
    return good + bad


def trade_outcome(ref_map, ref_h, ref_l, ref_c, side, B, C_ms, p):
    """Trade simulation of ONE history signal (user request 2026-11-30,
    reworked 2026-12-02). Entry = the CLOSE of the signal candle (bar start
    B - C_ms) on the price reference source; the next p.trade_bars chart
    candles are scanned in time order with their highs/lows. Profit and
    drawdown follow the trade direction (SELL / GLOBAL SHORT profit when price
    falls) and are measured against the entry price in percent (2 decimals).
    Returns (close, max_profit_pct, max_dd_pct, result):
      * WIN  - 'Min profit % (WIN)' was reached BEFORE the 'Max drawdown %
               (LOSS)' limit. If both limits are touched inside the SAME
               candle the result is WIN and that candle's best profit and
               worst drawdown are both counted.
      * LOSS - the drawdown limit was reached before the profit target.
      * ''   - neither limit was reached inside the window.
    Max drawdown stops growing the moment the profit target is reached.
    Max profit keeps growing after the target, until the drawdown limit is
    hit (or the window ends)."""
    i0 = ref_map.get(B - C_ms)                 # the signal candle itself
    if i0 is None:                             # reference has no candle here
        return "", "", "", ""
    entry = ref_c[i0]
    if entry <= 0:                             # unusable reference price
        return "", "", "", ""
    sell = side in ("SELL", "GLOBAL SHORT")
    best = worst = 0.0
    result = ""
    for k in range(p.trade_bars):              # the candles AFTER the signal
        j = ref_map.get(B + k * C_ms)
        if j is None:                          # gap (session break) or future
            continue
        hi_exc = (ref_h[j] - entry) / entry
        lo_exc = (ref_l[j] - entry) / entry
        if sell:
            fav, adv = -lo_exc, -hi_exc        # falling = profit for a short
        else:
            fav, adv = hi_exc, lo_exc
        if result == "WIN":
            # profit target already reached: the drawdown is frozen, only the
            # best profit keeps growing until the loss limit is touched
            if adv * 100 <= p.max_dd_pct:      # loss limit touched -> stop
                best = max(best, fav)          # (same-candle rule)
                break
            best = max(best, fav)
            continue
        best = max(best, fav)
        worst = min(worst, adv)
        if best * 100 >= p.min_profit_pct:     # profit target (wins ties)
            result = "WIN"
            if adv * 100 <= p.max_dd_pct:      # loss limit in the same candle
                break
        elif worst * 100 <= p.max_dd_pct:      # loss limit first
            result = "LOSS"
            break
    close = round(entry, 2) if entry >= 1 else round(entry, 8)
    return close, round(best * 100, 2), round(worst * 100, 2), result


def live_assets_for(p):
    """Coins monitored by 'Start live'. The Live dropdown selects one coin or
    ALL (empty live_assets = ALL, the old behaviour). XAU = the gold basket."""
    return list(p.live_assets or ASSETS)


def compute_history(sources, asset, p, now_ms):
    """Evaluate every closed chart bar of the last p.history_days days."""
    N = p.vol_sma_len
    L_ms = parse_tf_minutes(p.lower_tf) * MINUTE_MS
    rows = []
    # exact coin per source label (gold: XAUUSD / XAUUSDT.P / PAXGUSDT ...)
    coin_map = {s.label: s.coin for s in sources}
    # price reference of the trade simulation (user request 2026-11-30): the
    # FIRST source of the list = the highest 24h volume market (usually the
    # Binance spot feed). Its chart candles give the close price of every
    # signal candle and the profit/drawdown excursion after it.
    # (user request 2026-12-01: the reference is now the source with the OLDEST
    # candle data of this coin - see price_reference_order; the next oldest
    # sources are the fallback when it has no candle at a signal.)
    ref_order = price_reference_order(sources)
    for tf in p.chart_tfs:
        C_ms = parse_tf_minutes(tf) * MINUTE_MS
        # closed chart candles of every reference source, built lazily:
        # index in ref_order -> (start ts -> row index, highs, lows, closes)
        ref_cache = {}

        def ref_data(i, _c=ref_cache, _C=C_ms):
            if i not in _c:
                rts, ro, rh, rl, rc = chart_ohlc(ref_order[i], _C, now_ms)
                _c[i] = ({t: k for k, t in enumerate(rts)}, rh, rl, rc, ro)
            return _c[i]
        stats = []
        for s in sources:
            if len(s.ts) == 0:
                continue
            bts, bsrc, bvol = lower_bars(s, 0, now_ms + 1, L_ms, p.source)
            stats.append((s, chart_stats(bts, bsrc, bvol, C_ms)))
        B_last = now_ms // C_ms * C_ms
        B_first = ((now_ms - p.history_days * DAY_MS) // C_ms + 1) * C_ms
        for B in range(B_first, B_last + 1, C_ms):
            per_ex = []
            for s, st in stats:
                if s.covered_from is None:
                    continue
                hh = hist_from_stats(st, B, C_ms, N)
                if hh is not None:             # None = fewer than N traded bars yet
                    per_ex.append((s.label, hh))
            if not per_ex:
                continue
            for side, info in signals_from(combine(per_ex, p, asset, tf, coin_map)):
                close = mfe = mdd = verdict = ""
                rev_profit = rev_dd = ""
                for ri in range(len(ref_order)):      # oldest source first
                    rm, rh, rl, rc, ro = ref_data(ri)
                    close, mfe, mdd, verdict = trade_outcome(
                        rm, rh, rl, rc, side, B, C_ms, p)
                    if close != "":                   # reference had the candle
                        break
                # reverse position (user request 2026-12): the candle right AFTER the
                # signal candle has the OPPOSITE colour (BUY then red / SELL then
                # green) -> enter the OPPOSITE position at the close of that candle;
                # same take-profit / drawdown rule, scanned from the candle after it
                if close != "" and side in ("BUY", "SELL"):
                    kn = rm.get(B)
                    rside = reverse_side_for(side, ro[kn], rc[kn]) if kn is not None else None
                    if rside:
                        _c2, rev_profit, rev_dd, _v2 = trade_outcome(
                            rm, rh, rl, rc, rside, B + C_ms, C_ms, p)
                rows.append({
                    # display the bar START (open) time; ts stays the close time
                    "time": fmt_time(B - C_ms), "ts": B, "asset": asset, "chart_tf": tf,
                    "lower_tf": p.lower_tf, "side": side,
                    # the EXACT coins that confirmed the signal (gold basket:
                    # XAUUSD / XAUUSDT.P / XAUTUSDT / PAXGUSDT ...)
                    "coins": ", ".join(info["coins"]) if info else "",
                    # every family as the triple x/y/z:
                    # x = exchanges of that family confirming the signal,
                    # y = exchanges of that family that traded on this bar,
                    # z = confirming volume as percent of that family's volume
                    "spot_count": f"{info['ex_s']}/{info['ex_s_total']}/{info['volp_s']}" if info else "",
                    "futures_count": f"{info['ex_f']}/{info['ex_f_total']}/{info['volp_f']}" if info else "",
                    "cfd_count": f"{info['ex_c']}/{info['ex_c_total']}/{info['volp_c']}" if info else "",
                    "tvspot_count": f"{info['ex_tvs']}/{info['ex_tvs_total']}/{info['volp_tvs']}" if info else "",
                    "tvperp_count": f"{info['ex_tvp']}/{info['ex_tvp_total']}/{info['volp_tvp']}" if info else "",
                    # total confirming exchanges over all families (Excel shading)
                    "confirms": (info["ex_s"] + info["ex_f"] + info["ex_c"]
                                 + info["ex_tvs"] + info["ex_tvp"]) if info else 0,
                    "pairs": pairs_text(asset, info) if info else "",
                    "weight": info["pct"] if info else "",
                    # trade simulation (user request 2026-11-30): close of the
                    # signal candle + best/worst excursion of the next candles
                    "close": close,
                    "max_profit": mfe,
                    "max_dd": mdd,
                    "result": verdict,
                    "rev_profit": rev_profit,
                    "rev_dd": rev_dd,
                    "exchanges": ", ".join(info["names"]) if info else "",
                })
    rows.sort(key=lambda r: (r["ts"], r["chart_tf"]))
    return rows


# =====================================================================
# EXCEL / CSV OUTPUT
# =====================================================================
# (header, row key, column width). First column is 20 wide, as requested.
# user request 2026-11-27: the words "x/y/z" are gone from the header row
# and the "pairs x/y/z" column is removed (the cell VALUES still show the
# confirm/checked/vol% triple, e.g. 2/15/40).
EXCEL_COLS = [
    ("bar start (UTC+3:30)", "time", 20),
    ("asset", "asset", 9),
    # user request 2026-11-24: the gold output must name the EXACT coin
    # (XAUUSD / XAUUSDT.P / XAUTUSDT / PAXGUSDT ...) that confirmed the signal
    ("exact coin", "coins", 34),
    # user request 2026-11-27: columns D..L (chart_tf .. weight) are 10 wide
    # (so are the 2026-11-30 trade columns: close/max profit/max dd/result)
    ("chart_tf", "chart_tf", 10),
    ("lower_tf", "lower_tf", 10),
    ("side", "side", 10),
    ("spot", "spot_count", 10),
    ("futures", "futures_count", 10),
    ("cfd", "cfd_count", 10),
    ("tvspot", "tvspot_count", 10),
    ("tvperp", "tvperp_count", 10),
    ("weight", "weight", 10),
    # user request 2026-11-30: trade simulation after the weight column -
    # close of the signal candle (on the highest-volume source), best/worst
    # excursion of the next 'Trade window (candles)' chart candles and the
    # WIN/LOSS verdict from the two threshold settings
    ("close", "close", 10),
    ("max profit %", "max_profit", 10),
    ("max drawdown %", "max_dd", 10),
    ("result", "result", 10),
    # user request 2026-12: reverse position - only filled when the candle after
    # the signal candle has the opposite colour: best / worst excursion (percent)
    # of the OPPOSITE position entered at the close of that candle
    ("reverse max profit %", "rev_profit", 12),
    ("reverse max drawdown %", "rev_dd", 12),
    ("exchanges", "exchanges", 80),
]


def _counts_to_text(v):
    """'2/11/40' -> '2 of 11 (40%)' and '2/11' -> '2 of 11' so Excel/CSV cannot
    misread them as a date (CSV fallback only)."""
    v = re.sub(r"^(\d+)/(\d+)/(\d+)$", r"\1 of \2 (\3%)", str(v))
    return re.sub(r"^(\d+)/(\d+)$", r"\1 of \2", v)


def _write_history_csv(fname, rows):
    """CSV fallback shared by save_excel and save_excel_sheets."""
    with open(fname, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow([head for head, _, _ in EXCEL_COLS])
        for r in rows:
            w.writerow([_counts_to_text(r.get(k, "")) for _, k, _ in EXCEL_COLS])


def _fill_history_sheet(ws, rows):
    """Write one history worksheet: navy header row with white bold text,
    centered text cells and BUY/SELL strength shading (the shade intensity
    follows the signal strength: the signal confirmed by the most exchanges
    is the darkest, the weakest one the lightest). Values are written as
    text, so Excel can no longer turn entries like 2/11 into dates."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    center = Alignment(horizontal="center", vertical="center")
    header_fill = PatternFill("solid", fgColor="1F3864")     # navy
    for j, (head, key, width) in enumerate(EXCEL_COLS, 1):
        c = ws.cell(row=1, column=j, value=head)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = header_fill
        c.alignment = center
        ws.column_dimensions[get_column_letter(j)].width = width
    ws.freeze_panes = "A2"

    # strength shading: t = 0 weakest (lightest tint) .. 1 strongest (darkest).
    # Strength = total confirming exchanges over all families (row 'confirms').
    strengths = [int(r.get("confirms", 0) or 0) for r in rows]
    lo, hi = (min(strengths), max(strengths)) if strengths else (0, 0)

    def shade(side, t):
        if side == "BUY":
            light, dark = (234, 247, 234), (67, 160, 71)     # light green -> green
        elif side == "SELL":
            light, dark = (253, 236, 234), (229, 57, 53)     # light red -> red
        else:
            return None                                      # global rows stay white
        mix = tuple(int(round(a + (b - a) * t)) for a, b in zip(light, dark))
        return PatternFill("solid", fgColor="%02X%02X%02X" % mix)

    for i, r in enumerate(rows, 2):
        t = ((int(r.get("confirms", 0) or 0) - lo) / (hi - lo)) if hi > lo else 0.5
        fill = shade(r.get("side", ""), t)
        for j, (_, key, _) in enumerate(EXCEL_COLS, 1):
            c = ws.cell(row=i, column=j, value=r.get(key, ""))
            c.alignment = center
            if fill is not None:
                c.fill = fill


def _excel_base_name(tag, p):
    return "history_%s_%s_%s" % (tag, "-".join(p.chart_tfs),
                                 datetime.now().strftime("%Y%m%d_%H%M%S"))


def save_excel(rows, asset, p):
    """Save ONE coin's history rows as a real Excel file (.xlsx), styled by
    _fill_history_sheet. Falls back to CSV without openpyxl."""
    base = _excel_base_name(asset, p)
    try:
        from openpyxl import Workbook
    except ImportError:
        fname = os.path.abspath(base + ".csv")
        _write_history_csv(fname, rows)
        log.warning("openpyxl is not installed - saved CSV instead "
                    "(pip install openpyxl for a real Excel file): %s", fname)
        return fname
    wb = Workbook()
    ws = wb.active
    ws.title = "history"
    _fill_history_sheet(ws, rows)
    fname = os.path.abspath(base + ".xlsx")
    wb.save(fname)
    log.info("Excel saved: %s", fname)
    return fname


def save_excel_sheets(coin_rows, p):
    """ALL mode (user request 2026-11-23): ONE Excel file with one sheet per
    coin, each sheet named after its coin (BTC/PEPE/ZEC/XAU/XAUUSDT.P/PAXG),
    same styling as the single-coin file. coin_rows: [(asset, rows), ...] in scan order.
    Without openpyxl ONE combined CSV (asset column, all coins) is written."""
    base = _excel_base_name("ALL", p)
    flat = [r for _, rows in coin_rows for r in rows]
    try:
        from openpyxl import Workbook
    except ImportError:
        fname = os.path.abspath(base + ".csv")
        _write_history_csv(fname, flat)
        log.warning("openpyxl is not installed - saved ONE combined CSV "
                    "instead of a multi-sheet Excel file "
                    "(pip install openpyxl): %s", fname)
        return fname
    wb = Workbook()
    for i, (asset, rows) in enumerate(coin_rows):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = asset                       # sheet name = the coin
        _fill_history_sheet(ws, rows)
    fname = os.path.abspath(base + ".xlsx")
    wb.save(fname)
    log.info("Excel saved: %s (sheets: %s)", fname, ", ".join(a for a, _ in coin_rows))
    return fname


# =====================================================================
# EXCHANGE HELPERS
# =====================================================================
def limit_markets(ex):
    """Load spot + swap markets only (no options) and skip the slow currencies list."""
    wanted = {"spot", "swap", "linear"}
    try:
        ex.has["fetchCurrencies"] = False
    except Exception:  # noqa: BLE001
        pass
    try:
        fm = ex.options.get("fetchMarkets")
        if isinstance(fm, list):
            kept = [t for t in fm if t in wanted]
            if kept:
                ex.options["fetchMarkets"] = kept
        elif isinstance(fm, dict) and isinstance(fm.get("types"), list):
            kept = [t for t in fm["types"] if t in wanted]
            if kept:
                fm["types"] = kept
    except Exception:  # noqa: BLE001
        pass


def _set_types(ex, wanted):
    fm = ex.options.get("fetchMarkets")
    if isinstance(fm, list):
        kept = [t for t in fm if t in wanted]
        if kept:
            ex.options["fetchMarkets"] = kept
            return True
    elif isinstance(fm, dict) and isinstance(fm.get("types"), list):
        kept = [t for t in fm["types"] if t in wanted]
        if kept:
            fm["types"] = kept
            return True
    return False


async def load_markets_resilient(ex, timeout):
    """load_markets(); if one host is blocked, load spot and derivatives separately and keep what works."""
    try:
        await asyncio.wait_for(ex.load_markets(), timeout=timeout)
        return ""
    except Exception as first:  # noqa: BLE001
        first_err = first
    merged, ok_parts = {}, []
    for name, wanted in (("spot", {"spot"}), ("futures", {"swap", "linear"})):
        saved = copy.deepcopy(ex.options.get("fetchMarkets"))
        try:
            if not _set_types(ex, wanted):
                continue
            await asyncio.wait_for(ex.load_markets(True), timeout=timeout)
            merged.update(ex.markets)
            ok_parts.append(name)
        except Exception:  # noqa: BLE001
            pass
        finally:
            ex.options["fetchMarkets"] = saved
    if not ok_parts:
        raise first_err
    ex.set_markets(list(merged.values()))
    return "partial: " + " + ".join(ok_parts) + " only"


# ---------------------------------------------------------------------
# Swap volume unit calibration (2026-11 bugfix)
# ---------------------------------------------------------------------
# ccxt fetch_ohlcv() returns SWAP volume in DIFFERENT units per exchange:
# plain coin units (okx, htx, bitget, whitebit), units of the '1000PEPE'
# contract symbol (binance, bybit, bingx, toobit, deepcoin) or raw contracts
# (gate, kucoin, xt, poloniex). The legacy factor contractSize*mult was wrong
# for the coin-unit group and inflated e.g. OKX by 1e7x and HTX by 1e6x - one
# exchange then held ~100% of the total volume, the weight half of the signal
# gate (>=40%) could never pass and NO signal ever fired (both in the app and
# in the GitHub bot). Fix: SWAP_UNIT_FACTOR[(exchange id, asset)] is measured
# ONCE at startup by comparing a few hours of raw swap candles against the
# SAME exchange's spot candles (spot volume in ccxt is always plain coin
# units). Among the candidates {1, mult, contractSize*mult} the one whose
# implied futures/spot ratio is geometrically closest to 1 wins. Without a
# spot anchor (futures-only exchanges) the legacy factor is kept.
SWAP_UNIT_FACTOR = {}
SWAP_UNIT_SEED = {"okx": 1.0, "htx": 1.0}   # measured 2026-11: ccxt returns coin units
CAL_SINCE_H = 6          # calibration window in hours (both markets identical)
CAL_BARS = 400


def _pre_mult(base, asset):
    """'1000PEPE' -> 1000, 'PEPE' -> 1 (same rule as find_markets)."""
    if base.endswith(asset) and len(base) > len(asset):
        pre = base[: len(base) - len(asset)]
        if pre.isdigit() and int(pre) > 0:
            return int(pre)
    return 1


async def calibrate_swap_units(ex, assets):
    """Measure the true OHLCV volume unit of every swap market of `assets`
    AND of every gold market the exchange lists (XAU / XAUT / PAXG - the gold
    basket needs each base calibrated on its own). Anchor: the exchange's own
    SPOT candles of the same base. Best-effort: on any error the legacy
    contractSize*mult factor stays in place."""
    async def _cal(key, fm):
        try:
            if not fm["futures"]:
                return
            sym = fm["futures"][0]
            m = ex.markets.get(sym) or {}
            base = m.get("base") or ""
            mult = _pre_mult(base, key)
            cs = float(m.get("contractSize") or 1)
            legacy = cs * mult
            since = int(time.time() * 1000) - CAL_SINCE_H * 3600 * 1000
            rows = await ex.fetch_ohlcv(sym, "1m", since=since, limit=CAL_BARS)
            raw = sum(r[5] for r in rows if r and r[5] is not None)
            if raw <= 0:
                return
            cand = sorted({1.0, float(mult), legacy})
            factor = legacy
            if fm["spot"]:
                srows = await ex.fetch_ohlcv(fm["spot"][0], "1m", since=since,
                                             limit=CAL_BARS)
                spot_vol = sum(r[5] for r in srows if r and r[5] is not None)
                if spot_vol > 0:
                    # geometrically closest to a futures/spot ratio of 1
                    factor = min(cand, key=lambda c: abs(
                        math.log10(max(c * raw / spot_vol, 1e-12))))
            SWAP_UNIT_FACTOR[(ex.id, key)] = factor
            if factor != legacy:
                log.info("%s: %s swap volume factor calibrated to %g "
                         "(legacy %g was wrong)", ex.id, key, factor, legacy)
        except Exception as e:  # noqa: BLE001
            log.info("%s: %s swap calibration skipped (%s)",
                     ex.id, key, str(e)[:60])

    for asset in assets:
        await _cal(asset, find_markets(ex, asset))
    # the gold basket: every gold base is calibrated against its own spot
    for base, fm in find_gold_markets(ex).items():
        await _cal(base, fm)


def find_markets(ex, asset, use_spot=True, use_futures=True):
    """Spot market and USDT-linear perpetual of `asset`; factor converts volume to coin units."""
    out = {"spot": None, "futures": None}
    best_mult = None
    for sym, m in ex.markets.items():
        if m.get("active") is False or m.get("quote") != QUOTE:
            continue
        base = m.get("base") or ""
        if use_spot and m.get("spot") and base == asset and out["spot"] is None:
            out["spot"] = (sym, 1.0)
        elif use_futures and m.get("swap") and m.get("linear") is not False \
                and m.get("settle") in (QUOTE, None) and base.endswith(asset):
            pre = base[: len(base) - len(asset)]
            if pre == "" or (pre.isdigit() and int(pre) > 0):
                mult = int(pre) if pre else 1
                if best_mult is None or mult < best_mult:
                    best_mult = mult
                    out["futures"] = (sym, SWAP_UNIT_FACTOR.get(
                        (ex.id, asset),
                        SWAP_UNIT_SEED.get(ex.id,
                                           float(m.get("contractSize") or 1) * mult)))
    return out


# ---------------------------------------------------------------------
# Gold basket discovery (the XAU coin scans EVERY gold market there is)
# ---------------------------------------------------------------------
# Gold basket restriction (user request 2026-12, for a lighter program): the XAU
# coin keeps ONLY XAUUSD (CFD) + the perpetuals XAUUSDT.P / XAUTUSDT.P /
# PAXGUSDT.P. Gold SPOT markets and every other gold token (XAUM, ...) are dropped.
GOLD_KEEP_BASES = ("XAU", "XAUT", "PAXG")
GOLD_SPOT_ENABLED = False


def is_gold_base(base):
    """True for gold tokens: contains 'XAU' (XAU, XAUT, XAUM, ...) or starts
    with 'PAXG'. Leveraged tokens (XAU3L / XAU5S / PAXG3L / ...) are excluded -
    they are leveraged derivatives, not gold itself."""
    b = (base or "").upper()
    if "XAU" not in b and not b.startswith("PAXG"):
        return False
    return not GOLD_LEVER_RE.search(b)


def gold_base_rank(base):
    """Deterministic source order: XAU first, then the measured tokens
    XAUT / PAXG, then every other gold token alphabetically."""
    order = {"XAU": 0, "XAUT": 1, "PAXG": 2}
    return (order.get(base, 3), base)


def find_gold_markets(ex, use_spot=True, use_futures=True):
    """All USDT gold markets of ONE exchange, discovered live from its market
    list: {base: {"spot": (sym, 1.0) or None, "futures": (sym, factor) or None}}
    - one spot and one USDT-linear swap per gold base (XAU, XAUT, PAXG, ...).
    In build_sources the first market of each kind gets the plain label
    (BINANCE-S / BINANCE-F) and further ones BINANCE#2-S / BINANCE#2-F, ..."""
    out = {}
    for sym, m in ex.markets.items():
        if m.get("active") is False or m.get("quote") != QUOTE:
            continue
        base = m.get("base") or ""
        if not is_gold_base(base) or base not in GOLD_KEEP_BASES:
            continue
        if GOLD_SPOT_ENABLED and use_spot and m.get("spot"):
            slot = out.setdefault(base, {"spot": None, "futures": None})
            if slot["spot"] is None:
                slot["spot"] = (sym, 1.0)
        elif use_futures and m.get("swap") and m.get("linear") is not False \
                and m.get("settle") in (QUOTE, None):
            slot = out.setdefault(base, {"spot": None, "futures": None})
            if slot["futures"] is None:
                factor = SWAP_UNIT_FACTOR.get(
                    (ex.id, base),
                    SWAP_UNIT_SEED.get(ex.id, float(m.get("contractSize") or 1)))
                slot["futures"] = (sym, factor)
    return out


def make_exchange(ccxt, ids, proxy):
    ex_id = next((i for i in ids if i in ccxt.exchanges), None)
    if ex_id is None:
        return None
    ex = getattr(ccxt, ex_id)({"enableRateLimit": True, "timeout": REQUEST_TIMEOUT_MS})
    if proxy:
        for attr in ("aiohttp_proxy", "https_proxy"):
            try:
                setattr(ex, attr, proxy)
            except Exception:  # noqa: BLE001
                pass
    limit_markets(ex)
    return ex


async def probe_timeframes(ex):
    """Some ccxt exchanges do not publish every candle size they really serve
    (e.g. gate serves 3m but lists none). Probe the missing sizes once with a
    tiny request and merge the result into ex.timeframes - only ADDS keys, so
    internal ccxt mappings keep their original values."""
    published = dict(getattr(ex, "timeframes", None) or {})
    want = [tf for tf in ("1m", "3m", "5m", "15m") if tf not in published]
    if not want or not ex.markets:
        return
    sym = next((s for s in ex.markets if s.startswith("BTC/USDT:USDT")), None) \
        or next((s for s in ex.markets if s.startswith("BTC/USDT")), None)
    if sym is None:
        return
    added = {}
    for tf in want:
        try:
            if await ex.fetch_ohlcv(sym, tf, limit=2):
                added[tf] = tf
        except Exception:  # noqa: BLE001
            pass
        await asyncio.sleep(0.1)
    if added:
        ex.timeframes = {**published, **added}
        log.info("  probe: %s also serves native %s", ex.id, ", ".join(sorted(added)))


async def fetch_rows(ex, symbol, since, limit, sem, tf="1m"):
    last_err = None
    for attempt in range(3):
        async with sem:
            try:
                return await ex.fetch_ohlcv(symbol, tf, since=since, limit=limit)
            except Exception as e:  # noqa: BLE001
                last_err = e
                try:
                    return await ex.fetch_ohlcv(symbol, tf, since=since)
                except Exception as e2:  # noqa: BLE001
                    last_err = e2
        await asyncio.sleep(2 * (attempt + 1))
    raise last_err


async def backfill(ex, s, needed_min, sem):
    tf = f"{s.bar_min}m"                  # native lower TF, or 1m fallback
    tf_ms = s.bar_min * MINUTE_MS
    now_ms = int(time.time() * 1000)
    since = now_ms - needed_min * MINUTE_MS
    last = None
    empties = 0
    max_pages = needed_min // (PAGE_LIMIT * s.bar_min) * 2 + 60
    try:
        for _ in range(max_pages):
            rows = await fetch_rows(ex, s.symbol, since, PAGE_LIMIT, sem, tf)
            if not rows:
                empties += 1
                if empties > 40 or since + PAGE_LIMIT * tf_ms >= now_ms:
                    break
                since += PAGE_LIMIT * tf_ms
                continue
            s.merge(rows, now_ms)
            newest = max(int(r[0]) for r in rows)
            if last is not None and newest <= last:
                break
            last = newest
            if newest + 2 * tf_ms >= now_ms:
                break
            since = newest + tf_ms
    except Exception as e:  # noqa: BLE001
        log.warning("backfill failed %s %s: %s", s.label, s.symbol, str(e)[:100])
    days = (now_ms - s.covered_from) / DAY_MS if s.covered_from else 0
    log.info("  %-14s %-22s %7d candles (%.1f days)", s.label, s.symbol, len(s.ts), days)


async def poll(ex, s, sem):
    now_ms = int(time.time() * 1000)
    since = (s.ts[-1] - s.bar_min * MINUTE_MS) if len(s.ts) else None
    try:
        rows = await fetch_rows(ex, s.symbol, since, 20, sem, f"{s.bar_min}m")
        if rows:
            s.merge(rows, now_ms)
    except Exception as e:  # noqa: BLE001
        log.debug("poll failed %s %s: %s", s.label, s.symbol, e)


async def send_telegram(p, text):
    log.info("SIGNAL\n%s", text)
    if not p.tg_token or not p.tg_chat:
        return
    import aiohttp
    url = f"https://api.telegram.org/bot{p.tg_token}/sendMessage"
    try:
        async with aiohttp.ClientSession() as session:
            async with session.post(url, json={"chat_id": p.tg_chat, "text": text[:4000]},
                                    proxy=p.proxy or None,
                                    timeout=aiohttp.ClientTimeout(total=30)) as r:
                if r.status != 200:
                    log.warning("Telegram error %s: %s", r.status, (await r.text())[:200])
    except Exception as e:  # noqa: BLE001
        log.warning("Telegram send failed: %s", e)


# =====================================================================
# TRADINGVIEW CFD FEEDS  (optional tvDatafeed package)
# =====================================================================
def tv_available():
    try:
        import tvDatafeed  # noqa: F401
        return True
    except ImportError:
        return False


def tv_df_rows(df):
    """tvDatafeed DataFrame -> [(ts_ms, o, h, l, c, v)]; ts = bar open (UTC)."""
    rows = []
    if df is None or len(df) == 0:
        return rows
    try:
        from pandas import isna
    except ImportError:                     # pragma: no cover
        isna = lambda x: x is None or x != x  # noqa: E731
    for ts, r in df.iterrows():
        try:
            v = r["volume"]
            v = 0.0 if isna(v) else float(v)
            ts = ts.to_pydatetime()
            if ts.tzinfo is None:
                ts = ts.replace(tzinfo=timezone.utc)
            rows.append((int(ts.timestamp() * 1000), float(r["open"]), float(r["high"]),
                         float(r["low"]), float(r["close"]), v))
        except Exception:  # noqa: BLE001
            continue
    return rows


TV_INTERVALS = None          # {bar_minutes: tvDatafeed Interval}, filled lazily


def tv_interval(bar_min):
    """Map a bar size in minutes to the tvDatafeed interval (default 1m)."""
    global TV_INTERVALS
    if TV_INTERVALS is None:
        from tvDatafeed import Interval
        TV_INTERVALS = {1: Interval.in_1_minute, 3: Interval.in_3_minute,
                        5: Interval.in_5_minute, 15: Interval.in_15_minute}
    return TV_INTERVALS.get(bar_min, TV_INTERVALS[1])


def tv_fetch_all(tv, series_list, n_bars):
    """Sequentially fetch every CFD series; runs inside an executor thread.
    Returns [(series, rows)] - merging happens on the engine loop thread.
    Each series is fetched in its own bar size (the native lower TF)."""
    out = []
    for s in series_list:
        try:
            df = tv.get_hist(symbol=s.symbol, exchange=s.ex_label,
                             interval=tv_interval(s.bar_min), n_bars=n_bars)
            out.append((s, tv_df_rows(df)))
        except Exception as e:  # noqa: BLE001
            log.debug("TV fetch failed %s %s: %s", s.ex_label, s.symbol, str(e)[:80])
        time.sleep(TV_FETCH_DELAY)
    return out


def rescale_tv(lst):
    """Bring the non-ccxt source volumes into one comparable scale.
    - CFD feeds report TICK volume: one group factor scales the whole CFD family
      so one CFD source weighs about as much as one average crypto source
      (ticks are comparable among brokers).
    - TV PERPETUAL feeds report contract volume in the exchange's OWN unit
      (contract sizes differ per exchange - OKX vs Binance vs Bybit), so each of
      those sources is scaled INDIVIDUALLY to one average crypto source.
    - TV SPOT feeds report coin volume exactly like ccxt - left untouched.
    XAU has no crypto sources -> its CFD ticks stay raw (consistent)."""
    def med(s):
        # median PER-MINUTE volume, so 1m-fallback and native-3m series compare fairly
        vs = sorted(x for x in s.v if x > 0)
        return vs[len(vs) // 2] / s.bar_min if vs else 0.0

    def is_cfd(s):
        return s.label.endswith(TV_CFD_SUFFIX)

    def is_tvp(s):
        return s.label.endswith(TV_CRYPTO_SUFFIX_P)

    cm = sorted(m for m in (med(s) for s in lst if not is_cfd(s) and not is_tvp(s)) if m > 0)
    cfd = [s for s in lst if is_cfd(s)]
    tvp = [s for s in lst if is_tvp(s)]
    if not cm:
        return
    ref = cm[len(cm) // 2]
    fm = sorted(m for m in (med(s) for s in cfd) if m > 0)
    if cfd and fm:
        f = ref / fm[len(fm) // 2]
        if 0.01 < f < 100.0:
            for s in cfd:
                s.v = array("d", (x * f for x in s.v))
                s.factor = f
            log.info("CFD tick volume rescaled x%.4g (1 CFD source ~= 1 average crypto source)", f)
        else:
            log.info("CFD rescale skipped (unusual ratio %.4g)", f)
    for s in tvp:
        m = med(s)
        if m <= 0:
            continue
        f = ref / m
        if not 1e-9 < f < 1e9:
            log.info("TV perp rescale skipped for %s (unusual ratio %.4g)", s.label, f)
            continue
        s.v = array("d", (x * f for x in s.v))
        s.factor = f
    if tvp:
        log.info("TV perpetual volume normalized per source (contract units differ per exchange)")


# =====================================================================
# ENGINE  (one background asyncio loop for history + live)
# =====================================================================
class Engine:
    def __init__(self, ui):
        self.ui = ui                      # ui(kind, payload) - thread safe
        self.loop = asyncio.new_event_loop()
        self.exchanges = {}               # label -> ccxt exchange with markets loaded
        self.tv = None                    # shared TradingView session (CFD feeds)
        self.tv_lock = asyncio.Lock()
        self.proxy = None
        self.live_task = None
        self.live_stop = None
        self.hist_running = False
        self.hist_task = None
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self):
        asyncio.set_event_loop(self.loop)
        self.loop.run_forever()

    def submit(self, coro):
        return asyncio.run_coroutine_threadsafe(coro, self.loop)

    # ---- exchanges ---------------------------------------------------
    async def ensure_exchanges(self, labels, proxy):
        if self.proxy is not None and proxy != self.proxy:
            await self.close_exchanges()
        self.proxy = proxy
        todo = [(l, ids) for l, ids in EXCHANGES if l in labels and l not in self.exchanges]
        if not todo:
            # TradingView-only mode: no ccxt exchange selected (or all already
            # loaded). No ccxt import at all - the app runs fine WITHOUT the
            # ccxt package when only the TV feeds (CFD/TV-spot/TV-perp) are used.
            if not labels:
                log.info("No ccxt exchange selected - running on the TradingView "
                         "feeds only (CFD / TV-spot / TV-perp)")
            return
        try:
            import ccxt.async_support as ccxt
        except Exception as e:  # noqa: BLE001  ModuleNotFoundError / broken install
            # ccxt is not installed (or unusable): skip ALL ccxt exchanges
            # gracefully and continue with the TradingView feeds only - history
            # and live runs must never die just because ccxt is missing.
            miss = ", ".join(l for l, _ in todo)
            log.warning("ccxt is not available (%s) - %d selected exchange(s) "
                        "skipped: %s", str(e)[:60], len(todo), miss)
            log.warning("Continuing on the TradingView feeds only "
                        "(CFD / TV-spot / TV-perp). To enable the ccxt exchanges: "
                        "pip install ccxt")
            return
        log.info("Loading markets of %d exchanges (first time takes a few minutes)...", len(todo))
        sem = asyncio.Semaphore(LOAD_CONCURRENCY)

        async def load(label, ids):
            ex = make_exchange(ccxt, ids, proxy)
            if ex is None:
                log.warning("%-10s not supported by this ccxt version - skipped", label)
                return
            try:
                async with sem:
                    t0 = time.time()
                    err = None
                    for _ in range(LOAD_RETRIES):
                        try:
                            note = await load_markets_resilient(ex, REQUEST_TIMEOUT_MS / 1000 * 4)
                            self.exchanges[label] = ex
                            log.info("%-10s markets loaded (%.0fs)%s", label, time.time() - t0,
                                     f"  [{note}]" if note else "")
                            try:
                                await probe_timeframes(ex)
                            except Exception:  # noqa: BLE001
                                pass          # probe is best-effort; 1m fallback stays safe
                            try:
                                await calibrate_swap_units(
                                    ex, [a for a in ASSETS if a != "XAU"])   # gold bases calibrated inside
                            except Exception:  # noqa: BLE001
                                pass          # calibration is best-effort too
                            return
                        except Exception as e:  # noqa: BLE001
                            err = e
                    log.warning("%-10s load failed (%s) - skipped", label, str(err)[:100])
                    await ex.close()
            except asyncio.CancelledError:          # history stopped while loading
                try:
                    await ex.close()
                except Exception:  # noqa: BLE001
                    pass
                raise

        await asyncio.gather(*[load(l, ids) for l, ids in todo])

    async def close_exchanges(self):
        for ex in list(self.exchanges.values()):
            try:
                await ex.close()
            except Exception:  # noqa: BLE001
                pass
        self.exchanges.clear()

    # ---- ccxt 24h volume ranking (user request 2026-11-27) -------------
    async def _ccxt_volumes_bg(self, labels):
        """Fire-and-forget: refresh the ccxt exchange ranking in the background
        while the run's own candle fetches continue."""
        await asyncio.sleep(2.0)
        try:
            await self.refresh_ccxt_volumes(labels)
        except Exception as e:  # noqa: BLE001
            log.debug("ccxt volume refresh skipped: %s", str(e)[:100])

    async def refresh_ccxt_volumes(self, labels):
        """Fresh 24h volume for the ccxt exchange ranking (user request
        2026-11-27): BTC spot + BTC swap quote volume of every loaded exchange,
        persisted in vc69v5_exchanges.json. Best-effort per exchange."""
        async def one(label):
            ex = self.exchanges.get(label)
            if ex is None:
                return (label, None)
            total = 0.0
            for sym in ("BTC/USDT", "BTC/USDT:USDT"):
                try:
                    t = await asyncio.wait_for(ex.fetch_ticker(sym), timeout=30)
                    qv = t.get("quoteVolume")
                    if qv is None:
                        bv, last = t.get("baseVolume"), t.get("last")
                        if bv is not None and last:
                            qv = float(bv) * float(last)
                    total += float(qv or 0.0)
                except Exception:  # noqa: BLE001
                    pass            # e.g. spot-only exchanges have no BTC swap
            return (label, total)

        res = await asyncio.gather(*[one(l) for l in labels])
        got = {l: v for l, v in res if v is not None}
        if not got:
            return
        EX_STATE["ccxt"]["vol"].update(got)
        EX_STATE["ccxt"]["ts"] = _now_label()
        exchange_state_save()
        ranked = " > ".join(l for l, v in sorted(got.items(), key=lambda kv: -kv[1]))
        log.info("ccxt 24h volume ranking refreshed (BTC spot+swap): %s", ranked)
        try:
            self.ui("exstate", "ccxt 24h volume ranking refreshed")
        except Exception:  # noqa: BLE001
            pass

    # ---- TradingView CFD feeds ----------------------------------------
    async def ensure_tv(self, p):
        """One shared TradingView session, created lazily and reused."""
        async with self.tv_lock:
            if self.tv is not None or not (p.use_cfd or p.use_tv_spot
                                           or p.use_tv_perp) or not tv_available():
                return self.tv

            def _make():
                from io import StringIO
                from contextlib import redirect_stdout
                from tvDatafeed import TvDatafeed
                logging.getLogger().setLevel(logging.ERROR)
                buf = StringIO()
                with redirect_stdout(buf):
                    if p.tv_user and p.tv_pass:
                        return TvDatafeed(username=p.tv_user, password=p.tv_pass)
                    return TvDatafeed()

            try:
                self.tv = await self.loop.run_in_executor(None, _make)
                log.info("TradingView session ready (%s)",
                         "logged in" if p.tv_user and p.tv_pass else "anonymous")
            except Exception as e:  # noqa: BLE001
                log.warning("TradingView connection failed - CFD feeds disabled (%s)",
                            str(e)[:100])
                self.tv = None
            return self.tv

    async def tv_fill(self, tv_list, p, n_bars):
        """Backfill ALL TradingView series (CFD brokers + crypto spot/perp feeds)
        from TradingView (anonymous cap ~4900 bars)."""
        if not tv_list:
            return
        tv = await self.ensure_tv(p)
        if tv is None:
            return
        n = min(n_bars, TV_MAX_BARS)
        log.info("Backfilling %d TradingView sources (%d %s bars each)...",
                 len(tv_list), n, f"{tv_list[0].bar_min}m")
        async with self.tv_lock:
            fetched = await self.loop.run_in_executor(None, tv_fetch_all, tv, tv_list, n)
        now_ms = int(time.time() * 1000)
        got = 0
        for s, rows in fetched:
            if rows:
                s.merge(rows, now_ms)
                got += 1
        log.info("TradingView backfill done: %d/%d sources have data", got, len(tv_list))

    async def tv_refresh(self, tv_list, n_bars=40):
        """Refresh TradingView candles during live (every TV_REFRESH_MIN minutes)."""
        if self.tv is None or not tv_list:
            return
        async with self.tv_lock:
            fetched = await self.loop.run_in_executor(None, tv_fetch_all,
                                                      self.tv, tv_list, n_bars)
        now_ms = int(time.time() * 1000)
        for s, rows in fetched:
            if rows:
                s.merge(rows, now_ms)

    def build_sources(self, assets, p):
        out = {}
        L_min = parse_tf_minutes(p.lower_tf)
        if (p.use_cfd or p.use_tv_spot or p.use_tv_perp) and not tv_available():
            log.warning("tvDatafeed is not installed - the TradingView feeds "
                        "(%d CFD broker feeds + %d crypto exchange feeds) are skipped",
                        len(TV_BROKERS_ALL),
                        sum(len(v) for v in TV_CRYPTO_SPOT.values())
                        + sum(len(v) for v in TV_CRYPTO_PERP.values()))
            # tvdatafeed is NOT on PyPI - point at the wheel that ships with
            # vc69v5_windows.zip so the hint actually works
            log.warning("Install it from the program folder:  "
                        "python -m pip install tvdatafeed-2.1.0-py3-none-any.whl "
                        "(the wheel ships with vc69v5_windows.zip)")
        for asset in assets:
            lst = []
            no_native = []
            for label in p.exchanges:
                ex = self.exchanges.get(label)
                if ex is None or not ex.has.get("fetchOHLCV"):
                    continue
                if L_min > 1:
                    native = p.lower_tf in (getattr(ex, "timeframes", None) or {})
                else:
                    native = True
                if not native:
                    no_native.append(label)
                if asset == "XAU":
                    # gold basket: EVERY USDT gold market of the exchange
                    # (XAU, XAUT, PAXG, ...) - the first market of each kind
                    # keeps the plain label (BITGET-S / BITGET-F), further
                    # ones get BITGET#2-S / BITGET#2-F / ... so every source
                    # stays unique while ex_of() still reports the exchange
                    gold = find_gold_markets(ex, p.use_spot, p.use_futures)
                    i_s = i_f = 0
                    for base in sorted(gold, key=gold_base_rank):
                        spot, fut = gold[base]["spot"], gold[base]["futures"]
                        if spot:
                            i_s += 1
                            lbl = label if i_s == 1 else f"{label}#{i_s}"
                            lst.append(Series(lbl + "-S", spot[0], spot[1], label,
                                              bar_min=L_min if native else 1,
                                              coin=gold_coin_of("SPOT", spot[0], base)))
                        if fut:
                            i_f += 1
                            lbl = label if i_f == 1 else f"{label}#{i_f}"
                            lst.append(Series(lbl + "-F", fut[0], fut[1], label,
                                              bar_min=L_min if native else 1,
                                              coin=gold_coin_of("PERP", fut[0], base)))
                else:
                    f = find_markets(ex, asset, p.use_spot, p.use_futures)
                    if f["spot"]:
                        lst.append(Series(label + "-S", f["spot"][0], f["spot"][1], label,
                                          bar_min=L_min if native else 1,
                                          coin=f"{asset}{QUOTE}"))
                    if f["futures"]:
                        lst.append(Series(label + "-F", f["futures"][0], f["futures"][1], label,
                                          bar_min=L_min if native else 1,
                                          coin=f"{asset}{QUOTE}.P"))
            if p.use_cfd and asset in TV_SYMBOLS and tv_available():
                # brokers removed in the Exchange menu (user request
                # 2026-11-27) are skipped in every scan - SEPARATELY per asset
                # (BTCUSD list vs XAUUSD list)
                skip_cfd = excluded_cfd(asset)
                if skip_cfd:
                    log.info("%s: CFD brokers removed in the Exchange menu (skipped): %s",
                             TV_SYMBOLS[asset], ", ".join(sorted(skip_cfd)))
                for broker in TV_BROKERS[asset]:
                    if broker in skip_cfd:
                        continue
                    lst.append(Series(broker + TV_CFD_SUFFIX, TV_SYMBOLS[asset], 1.0,
                                      broker, bar_min=L_min,
                                      coin=TV_SYMBOLS[asset]))
            if tv_available():
                # TradingView crypto exchange feeds: every symbol keeps its own
                # volume-ranked exchange list (never merged, separate from ccxt)
                for sym in TV_CRYPTO_SYMBOLS.get(asset, []):
                    if sym.endswith(".P"):
                        if not p.use_tv_perp or sym not in TV_CRYPTO_PERP:
                            continue
                        feeds, suffix = TV_CRYPTO_PERP[sym], TV_CRYPTO_SUFFIX_P
                    else:
                        if not p.use_tv_spot or sym not in TV_CRYPTO_SPOT:
                            continue
                        feeds, suffix = TV_CRYPTO_SPOT[sym], TV_CRYPTO_SUFFIX_S
                    skip_tv = excluded_tv(sym)
                    if skip_tv:
                        log.info("%s: TV feeds removed in the Exchange menu (skipped): %s",
                                 sym, ", ".join(sorted(skip_tv)))
                    for exch, _vol in feeds:
                        if exch in skip_tv:
                            continue
                        lst.append(Series(exch + suffix, sym, 1.0, exch, bar_min=L_min,
                                          coin=sym))
            out[asset] = lst
            if no_native:
                log.info("%s: no native %s candles on %s - those sources use "
                         "1m aggregation instead", asset, p.lower_tf,
                         ", ".join(no_native))
            n_s = sum(1 for x in lst if x.label.endswith("-S"))
            n_tvs = sum(1 for x in lst if x.label.endswith(TV_CRYPTO_SUFFIX_S))
            n_tvp = sum(1 for x in lst if x.label.endswith(TV_CRYPTO_SUFFIX_P))
            n_c = sum(1 for x in lst if x.label.endswith(TV_CFD_SUFFIX))
            n_native = sum(1 for x in lst if x.bar_min > 1)
            log.info("%s/%s: %d sources (spot %d, futures %d, CFD %d, TV-spot %d, "
                     "TV-perp %d; %d in native %s)",
                     asset, asset_quote(asset), len(lst), n_s,
                     len(lst) - n_s - n_c - n_tvs - n_tvp, n_c, n_tvs, n_tvp,
                     n_native, p.lower_tf)
            for x in lst:
                log.info("    %-14s %-22s %-4s volume factor %g", x.label, x.symbol,
                         f"{x.bar_min}m", x.factor)
        return out

    # ---- history -----------------------------------------------------
    def start_history(self, p):
        if self.hist_running:
            return False
        self.hist_running = True
        self.hist_task = self.submit(self._history_wrapper(p))
        return True

    def stop_history(self):
        """Cancel the running history scan (safe from any thread)."""
        f = self.hist_task
        if f is not None and not f.done():
            f.cancel()          # cancels the asyncio task on the engine loop
            return True
        return False

    async def _history_wrapper(self, p):
        self.ui("hist_state", True)
        try:
            await self.run_history(p)
        except asyncio.CancelledError:
            log.info("=== HISTORY stopped by user ===")
        except Exception as e:  # noqa: BLE001
            log.exception("history failed: %s", e)
        finally:
            self.hist_running = False
            self.ui("hist_state", False)

    async def run_history(self, p):
        assets = history_assets_for(p)
        all_mode = p.history_asset == "ALL"
        log.info("=== HISTORY %s | chart %s | LTF %s | last %d days ===",
                 "/".join(assets), ",".join(p.chart_tfs), p.lower_tf, p.history_days)
        await self.ensure_exchanges(p.exchanges, p.proxy)
        self.submit(self._ccxt_volumes_bg(p.exchanges))   # 24h ranking refresh
        results = []                              # (asset, rows, fname)
        for i, asset in enumerate(assets):
            if len(assets) > 1:
                log.info("--- coin %d/%d: %s ---", i + 1, len(assets), asset)
            res = await self._history_one(asset, p, save=not all_mode)
            if res is not None:
                results.append((asset, *res))
        if all_mode and results:
            # user request 2026-11-23: ALL produces ONE Excel file with a
            # sheet per coin instead of one file per coin
            fname = save_excel_sheets([(a, rows) for a, rows, _ in results], p)
            results = [(a, rows, fname) for a, rows, _ in results]
        if len(results) > 1:
            n_all = sum(len(rows) for _, rows, _ in results)
            log.info("History done for %d coin(s): %d signals in total",
                     len(results), n_all)
        if p.tg_history and results:
            await self._history_telegram(p, results)

    async def _history_one(self, asset, p, save=True):
        """Scan ONE coin for 'Check history': download the sources, compute the
        signals of the last p.history_days days, fill the history table and
        (save=True, the single-coin mode) save the Excel file. In ALL mode
        save=False - run_history combines every coin into one multi-sheet
        file afterwards. Returns (rows, fname) or None without sources."""
        lst = self.build_sources([asset], p)[asset]
        if not lst:
            log.error("No sources found for %s", asset)
            return None
        L_min = parse_tf_minutes(p.lower_tf)
        c_max = max(parse_tf_minutes(t) for t in p.chart_tfs)
        needed_min = p.history_days * 1440 + (p.vol_sma_len + 1) * c_max + L_min + 5
        log.info("Downloading %s history (%d minutes per source; sources without "
                 "native %s candles use 1m aggregation)...", p.lower_tf, needed_min,
                 p.lower_tf)
        sem = asyncio.Semaphore(MAX_CONCURRENCY)
        ccxt_lst = [s for s in lst if s.label.endswith(("-S", "-F"))]
        tv_lst = [s for s in lst if s.label.endswith((TV_CFD_SUFFIX, TV_CRYPTO_SUFFIX_S,
                                                     TV_CRYPTO_SUFFIX_P))]
        if ccxt_lst:
            await asyncio.gather(*[backfill(self.exchanges[s.ex_label], s, needed_min, sem)
                                   for s in ccxt_lst if s.ex_label in self.exchanges])
        if tv_lst:
            # the anonymous cap counts BARS: 4900 x lower-TF bars per request
            await self.tv_fill(tv_lst, p, -(-needed_min // L_min))
            if not ccxt_lst:
                days = TV_MAX_BARS * L_min / 1440
                log.info("Note: anonymous TradingView feeds hold only ~%d %s bars - "
                         "history for %s covers the last ~%.1f days.", TV_MAX_BARS,
                         p.lower_tf, asset, days)
        rescale_tv(lst)
        now_ms = int(time.time() * 1000)
        log.info("Computing signals...")
        rows = await self.loop.run_in_executor(None, compute_history, lst, asset, p, now_ms)
        n_buy = sum(1 for r in rows if r["side"] == "BUY")
        n_sell = sum(1 for r in rows if r["side"] == "SELL")
        n_glob = len(rows) - n_buy - n_sell
        log.info("History done: %s %d signals (BUY %d, SELL %d, global %d)",
                 asset, len(rows), n_buy, n_sell, n_glob)
        fname = save_excel(rows, asset, p) if save else ""
        self.ui("hist_rows", rows)
        return rows, fname

    @staticmethod
    def _hist_line(r, with_asset=False):
        """One 'Latest signals' line for the Telegram summary."""
        parts = []
        if r.get("coins"):
            parts.append(f"coins {r['coins'].replace(', ', '+')}")
        if r["spot_count"]:
            parts.append(f"spot {r['spot_count']}")
        if r["futures_count"]:
            parts.append(f"fut {r['futures_count']}")
        if r["cfd_count"]:
            parts.append(f"cfd {r['cfd_count']}")
        if r["tvspot_count"]:
            parts.append(f"tvspot {r['tvspot_count']}")
        if r["tvperp_count"]:
            parts.append(f"tvperp {r['tvperp_count']}")
        if r["weight"] != "":
            parts.append(f"{r['weight']}%")
        w_txt = (" " + " | ".join(parts)) if parts else ""
        a = f"{r['asset']} " if with_asset else ""
        return f"{r['time']} {a}{r['chart_tf']} {r['side']}{w_txt}"

    async def _history_telegram(self, p, results):
        """results: [(asset, rows, fname), ...] from run_history. One coin keeps
        the familiar single-coin message; ALL sends one combined message with a
        per-coin section and the 10 newest signals over all coins."""
        multi = len(results) > 1
        lines = []
        if multi:
            lines.append(f"📊 VC69V5 history | ALL ({len(results)} coins)")
            lines.append(f"chart {','.join(p.chart_tfs)} / LTF {p.lower_tf} | "
                         f"last {p.history_days} days | times {TZ_LABEL}")
            fname = results[0][2]
            if fname:
                lines.append(f"Excel ({len(results)} sheets): {os.path.basename(fname)}")
            for asset, rows, _fname in results:
                n_buy = sum(1 for r in rows if r["side"] == "BUY")
                n_sell = sum(1 for r in rows if r["side"] == "SELL")
                n_glob = len(rows) - n_buy - n_sell
                lines.append(f"{asset}: BUY {n_buy} | SELL {n_sell} | global {n_glob}")
            latest = [r for _, rows, _ in results for r in rows[-10:]]
            if latest:
                lines.append("Latest signals (all coins):")
                latest.sort(key=lambda r: (r["ts"], r["asset"], r["chart_tf"]))
                for r in latest[-10:][::-1]:          # newest first
                    lines.append(self._hist_line(r, with_asset=True))
        else:
            asset, rows, fname = results[0]
            n_buy = sum(1 for r in rows if r["side"] == "BUY")
            n_sell = sum(1 for r in rows if r["side"] == "SELL")
            n_glob = len(rows) - n_buy - n_sell
            lines = [f"📊 VC69V5 history | {asset}/{asset_quote(asset)}",
                     f"chart {','.join(p.chart_tfs)} / LTF {p.lower_tf} | last {p.history_days} days | times {TZ_LABEL}",
                     f"BUY {n_buy} | SELL {n_sell} | global {n_glob}"]
            if rows:
                lines.append("Latest signals:")
                for r in rows[-10:][::-1]:
                    lines.append(self._hist_line(r))
            lines.append(f"Excel: {os.path.basename(fname)}")
        await send_telegram(p, "\n".join(lines))

    # ---- live --------------------------------------------------------
    def start_live(self, p):
        if self.live_task is not None and not self.live_task.done():
            return False
        self.submit(self._start_live(p))
        return True

    async def _start_live(self, p):
        self.live_stop = asyncio.Event()
        self.live_task = asyncio.create_task(self._live_wrapper(p))

    async def _live_wrapper(self, p):
        self.ui("live_state", True)
        try:
            await self.run_live(p, self.live_stop)
        except Exception as e:  # noqa: BLE001
            log.exception("live failed: %s", e)
        finally:
            log.info("=== LIVE stopped ===")
            self.ui("live_state", False)

    def stop_live(self):
        if self.live_stop is not None:
            self.loop.call_soon_threadsafe(self.live_stop.set)

    async def run_live(self, p, stop):
        assets = live_assets_for(p)
        log.info("=== LIVE %s | chart %s | LTF %s ===", ",".join(assets), ",".join(p.chart_tfs), p.lower_tf)
        await self.ensure_exchanges(p.exchanges, p.proxy)
        self.submit(self._ccxt_volumes_bg(p.exchanges))   # 24h ranking refresh
        series_by = self.build_sources(assets, p)
        all_series = [s for lst in series_by.values() for s in lst]
        ccxt_series = [s for s in all_series if s.label.endswith(("-S", "-F"))]
        tv_series = [s for s in all_series if s.label.endswith((TV_CFD_SUFFIX,
                                                               TV_CRYPTO_SUFFIX_S,
                                                               TV_CRYPTO_SUFFIX_P))]
        cfd_series = [s for s in tv_series if s.label.endswith(TV_CFD_SUFFIX)]
        crypto_tv_series = [s for s in tv_series
                            if s.label.endswith((TV_CRYPTO_SUFFIX_S, TV_CRYPTO_SUFFIX_P))]
        if not all_series:
            log.error("No sources found")
            return
        tf_list = [(tf, parse_tf_minutes(tf)) for tf in p.chart_tfs]
        L_min = parse_tf_minutes(p.lower_tf)
        L_ms = L_min * MINUTE_MS
        c_max = max(m for _, m in tf_list)
        needed_min = (p.vol_sma_len + 1) * c_max + L_min + 5
        keep_min = needed_min + 60
        sem = asyncio.Semaphore(MAX_CONCURRENCY)
        log.info("Backfilling %d minutes for %d sources...", needed_min, len(all_series))
        if ccxt_series:
            await asyncio.gather(*[backfill(self.exchanges[s.ex_label], s, needed_min, sem)
                                   for s in ccxt_series if s.ex_label in self.exchanges])
        if tv_series:
            # ask for the maximum the anonymous feed can give (4900 BARS = ~10 days
            # at LTF 3m): after the weekend closure the volume SMA needs traded bars
            # from BEFORE the break
            await self.tv_fill(tv_series, p, TV_MAX_BARS)
            for lst in series_by.values():
                rescale_tv(lst)
        last_b = int(time.time() * 1000) // MINUTE_MS * MINUTE_MS
        log.info("Live is running. Waiting for chart bars to close...")

        async def sleep_or_stop(sec):
            try:
                await asyncio.wait_for(stop.wait(), timeout=sec)
                return True
            except asyncio.TimeoutError:
                return False

        async def tv_refresher():
            tick = 0
            while not stop.is_set():
                if await sleep_or_stop(TV_REFRESH_MIN * 60):
                    break
                tick += 1
                try:
                    closed, _ = xau_weekend_closed(int(time.time() * 1000))
                    xau_cfd = [s for s in cfd_series if s.symbol == TV_SYMBOLS["XAU"]]
                    todo_cfd = cfd_series if not closed else \
                        [s for s in cfd_series if s.symbol != TV_SYMBOLS["XAU"]]
                    # crypto exchange feeds are 24/7 markets - refresh them on every
                    # second cycle to keep the anonymous TradingView request rate sane
                    todo_crypto = crypto_tv_series if tick % 2 == 0 else []
                    if todo_cfd:
                        await self.tv_refresh(todo_cfd, n_bars=40)
                    if todo_crypto:
                        await self.tv_refresh(todo_crypto, n_bars=80)
                    extra = " - XAU skipped (market closed)" if closed and xau_cfd else ""
                    log.info("TradingView candles refreshed (CFD %d, TV-crypto %d%s)",
                             len(todo_cfd), len(todo_crypto), extra)
                except asyncio.CancelledError:
                    raise
                except Exception as e:  # noqa: BLE001
                    log.warning("TradingView refresh failed: %s", str(e)[:100])

        refresher = asyncio.create_task(tv_refresher()) if tv_series else None
        xau_paused = False
        while not stop.is_set():
            now = time.time()
            nxt = (int(now // 60) + 1) * 60
            if await sleep_or_stop(max(0.0, nxt + FETCH_DELAY_SEC - now)):
                break
            # ccxt sources are polled every minute; ALL TradingView sources (CFD +
            # crypto spot/perp) are refreshed separately by tv_refresher()
            await asyncio.gather(*[poll(self.exchanges[s.ex_label], s, sem)
                                   for s in ccxt_series if s.ex_label in self.exchanges])
            now_ms = int(time.time() * 1000)
            b_now = now_ms // MINUTE_MS * MINUTE_MS
            start_b = max(last_b + MINUTE_MS, b_now - 120 * MINUTE_MS)
            # weekend closure of the gold CFD session - checked once per minute
            xau_closed, xau_reopen = xau_weekend_closed(now_ms)
            if xau_closed and not xau_paused:
                log.info("XAU CFD market closed (weekend) - the CFD gold sources "
                         "pause until %s (%s); the 24/7 gold markets keep scanning",
                         fmt_time(xau_reopen), TZ_LABEL)
                xau_paused = True
            elif not xau_closed and xau_paused:
                log.info("XAU CFD market reopened - the CFD gold sources resumed")
                xau_paused = False
            for B in range(start_b, b_now + MINUTE_MS, MINUTE_MS):
                for tf, tf_min in tf_list:
                    if (B // MINUTE_MS) % tf_min:
                        continue
                    C_ms = tf_min * MINUTE_MS
                    for asset, lst in series_by.items():
                        coin_map = {s.label: s.coin for s in lst}
                        per_ex = []
                        for s in lst:
                            # gold weekend closure pauses ONLY the CFD family -
                            # the 24/7 gold markets (perp, PAXG, XAUT) keep evaluating
                            if xau_closed and asset == "XAU" \
                                    and s.label.endswith(TV_CFD_SUFFIX):
                                continue
                            h = source_hist(s, B, C_ms, L_ms, p)
                            if h is not None:
                                per_ex.append((s.label, h))
                        if not per_ex:
                            continue
                        res = combine(per_ex, p, asset, tf, coin_map)
                        log.info("%s %s bar start %s | %d sources", asset, tf, fmt_time(B - C_ms), res["used"])
                        for side, info in signals_from(res):
                            await send_telegram(p, format_signal(side, asset, tf, p.lower_tf, B, info))
                        ledger_record(per_ex, p, asset, tf, B, C_ms, res, lst, "win")
            last_b = b_now
            for s in all_series:
                if s.label.endswith(TV_CFD_SUFFIX):
                    # never prune the pre-weekend bars a CFD source still needs
                    s.prune(b_now - (TV_MAX_BARS * s.bar_min + 120) * MINUTE_MS)
                else:
                    s.prune(b_now - keep_min * MINUTE_MS)
        if refresher is not None:
            refresher.cancel()

    async def shutdown(self):
        self.stop_live()
        await asyncio.sleep(0.2)
        await self.close_exchanges()
        tv, self.tv = self.tv, None
        if tv is not None:
            for meth in ("close", "disconnect"):
                try:
                    getattr(tv, meth)()
                except Exception:  # noqa: BLE001
                    pass


# =====================================================================
# GUI
# =====================================================================
class QueueLogHandler(logging.Handler):
    def __init__(self, put):
        super().__init__()
        self.put = put

    def emit(self, record):
        try:
            self.put("log", self.format(record))
        except Exception:  # noqa: BLE001
            pass


DARK = {"bg": "#1e1f22", "panel": "#2b2d31", "btn": "#34373d", "btn_hover": "#44484f",
        "fg": "#e6e6e6", "muted": "#8b8f97", "border": "#3a3d42", "select": "#2f5fb3",
        "accent": "#3b82f6",
        # mango for the four run buttons (user request 2026-11-27): the one
        # button that is pressable right now is mango, the other one is gray
        "mango": "#ffb300", "mango_hover": "#ffc733"}


def apply_dark_theme(root):
    c = DARK
    root.configure(bg=c["bg"])
    st = ttk.Style(root)
    st.theme_use("clam")
    st.configure(".", background=c["bg"], foreground=c["fg"], fieldbackground=c["panel"],
                 bordercolor=c["border"], lightcolor=c["bg"], darkcolor=c["bg"],
                 troughcolor=c["bg"], focuscolor=c["bg"])
    st.configure("TFrame", background=c["bg"])
    st.configure("TLabel", background=c["bg"], foreground=c["fg"])
    st.configure("TLabelframe", background=c["bg"], bordercolor=c["border"])
    st.configure("TLabelframe.Label", background=c["bg"], foreground=c["fg"])
    st.configure("TCheckbutton", background=c["bg"], foreground=c["fg"])
    st.map("TCheckbutton", background=[("active", c["bg"])],
           indicatorcolor=[("selected", c["accent"]), ("!selected", c["panel"])],
           foreground=[("disabled", c["muted"])])
    st.configure("TButton", background=c["btn"], foreground=c["fg"], bordercolor=c["border"], padding=5)
    st.map("TButton", background=[("active", c["btn_hover"]), ("disabled", c["panel"])],
           foreground=[("disabled", c["muted"])])
    # user request 2026-11-27: Check history / Stop and Start live / Stop live
    # are mango whenever they are pressable - while a run is active its Stop
    # button is mango (and the start button falls back to the disabled gray),
    # when idle the start button is mango (and the Stop button is disabled
    # gray). The queue handlers below already enable exactly one of the two.
    st.configure("Mango.TButton", background=c["mango"], foreground="#1f1100",
                 bordercolor=c["border"], padding=5)
    st.map("Mango.TButton",
           background=[("active", c["mango_hover"]), ("disabled", c["panel"])],
           foreground=[("disabled", c["muted"])])
    st.configure("TEntry", fieldbackground=c["panel"], foreground=c["fg"], insertcolor=c["fg"],
                 bordercolor=c["border"])
    st.configure("TCombobox", fieldbackground=c["panel"], background=c["btn"], foreground=c["fg"],
                 arrowcolor=c["fg"], bordercolor=c["border"], selectbackground=c["panel"],
                 selectforeground=c["fg"])
    st.map("TCombobox", fieldbackground=[("readonly", c["panel"])], foreground=[("readonly", c["fg"])],
           selectbackground=[("readonly", c["panel"])], selectforeground=[("readonly", c["fg"])])
    st.configure("TSpinbox", fieldbackground=c["panel"], background=c["btn"], foreground=c["fg"],
                 arrowcolor=c["fg"], insertcolor=c["fg"], bordercolor=c["border"])
    st.configure("TNotebook", background=c["bg"], bordercolor=c["border"])
    st.configure("TNotebook.Tab", background=c["panel"], foreground=c["fg"], padding=[12, 4])
    st.map("TNotebook.Tab", background=[("selected", c["btn"])], foreground=[("selected", "#ffffff")])
    st.configure("Treeview", background=c["panel"], fieldbackground=c["panel"], foreground=c["fg"],
                 bordercolor=c["border"], rowheight=22)
    st.map("Treeview", background=[("selected", c["select"])], foreground=[("selected", "#ffffff")])
    st.configure("Treeview.Heading", background=c["btn"], foreground=c["fg"], relief="flat")
    st.map("Treeview.Heading", background=[("active", c["btn_hover"])])
    st.configure("Vertical.TScrollbar", background=c["btn"], troughcolor=c["bg"], arrowcolor=c["fg"],
                 bordercolor=c["border"])
    st.configure("Horizontal.TScrollbar", background=c["btn"], troughcolor=c["bg"], arrowcolor=c["fg"],
                 bordercolor=c["border"])
    # drop-down list of the comboboxes (plain tk widget)
    root.option_add("*TCombobox*Listbox.background", c["panel"])
    root.option_add("*TCombobox*Listbox.foreground", c["fg"])
    root.option_add("*TCombobox*Listbox.selectBackground", c["select"])
    root.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")


class App:
    def __init__(self):
        self.q = queue.Queue()
        self.root = tk.Tk()
        self.root.title("VC69V5")
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        # open at a size that fits the screen so the window itself is never
        # clipped by the screen edge (the settings column scrolls vertically)
        self.root.geometry(f"{min(1180, sw - 30)}x{min(780, sh - 90)}")
        self.root.minsize(920, 540)
        apply_dark_theme(self.root)
        self.engine = Engine(lambda kind, payload: self.q.put((kind, payload)))
        self._setup_logging()
        self._build()
        self.settings_load()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(150, self.poll_queue)
        # re-rank every Exchange list by the current 24h volume (background,
        # user request 2026-11-27)
        threading.Thread(target=self._vol_refresher, daemon=True).start()

    def _setup_logging(self):
        log.setLevel(logging.INFO)
        h = QueueLogHandler(lambda k, v: self.q.put((k, v)))
        h.setFormatter(logging.Formatter("%(asctime)s  %(message)s", "%H:%M:%S"))
        log.addHandler(h)
        sh = logging.StreamHandler()
        sh.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        log.addHandler(sh)

    def _build(self):
        d = Params()
        pad = {"padx": 6, "pady": 3}

        # exchange on/off state, seeded from the persisted
        # vc69v5_exchanges.json (user request 2026-11-27)
        self._ex_vars()

        # --- menu bar with the Exchange submenu (volume-ranked lists) -----
        self._mb = tk.Menu(self.root)
        self._build_exchange_menu()
        self.root.configure(menu=self._mb)

        # --- settings column inside a vertically scrollable canvas -------
        outer = ttk.Frame(self.root)
        outer.pack(side="left", fill="y", padx=8, pady=8)
        LEFT_W = 440   # visible width of the settings column: every control
                       # must fit this width - nothing may be clipped on the
                       # right and there is deliberately no horizontal scroll
        canvas = tk.Canvas(outer, bg=DARK["bg"], highlightthickness=0, bd=0,
                           width=LEFT_W)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        self.canvas = canvas
        left = ttk.Frame(canvas)
        win = canvas.create_window((0, 0), window=left, anchor="nw")

        def _on_left_configure(event):
            canvas.configure(scrollregion=canvas.bbox("all"))

        left.bind("<Configure>", _on_left_configure)

        def _on_canvas_configure(event):
            # keep the settings frame as wide as the visible canvas
            canvas.itemconfigure(win, width=max(event.width, left.winfo_reqwidth()))

        canvas.bind("<Configure>", _on_canvas_configure)

        def _on_mousewheel(event):
            up = event.num == 4 or getattr(event, "delta", 0) > 0
            down = event.num == 5 or getattr(event, "delta", 0) < 0
            if up:
                canvas.yview_scroll(-1, "units")
            elif down:
                canvas.yview_scroll(1, "units")
            return "break"   # keep spinboxes/comboboxes from eating the wheel

        right = ttk.Frame(self.root)
        right.pack(side="left", fill="both", expand=True, padx=(0, 8), pady=8)

        # --- indicator settings
        f = ttk.LabelFrame(left, text="Indicator settings")
        f.pack(fill="x")
        self.v_chart = tk.StringVar(value=",".join(d.chart_tfs))
        self.v_lower = tk.StringVar(value=d.lower_tf)
        self.v_source = tk.StringVar(value=d.source)
        self.v_diff = tk.StringVar(value=str(d.different))
        self.v_minvol = tk.StringVar(value=str(d.min_vol))
        self.v_sma = tk.StringVar(value=str(d.vol_sma_len))
        self.v_conf = tk.StringVar(value=str(d.min_confirm))
        self.v_cnt = tk.StringVar(value=str(d.min_exchange_count))
        # trade simulation of the history signals (user request 2026-11-30)
        self.v_tbars = tk.StringVar(value=str(d.trade_bars))
        self.v_maxdd = tk.StringVar(value=str(d.max_dd_pct))
        self.v_minprof = tk.StringVar(value=str(d.min_profit_pct))
        self.v_global = tk.BooleanVar(value=d.show_global)
        self.v_spot = tk.BooleanVar(value=True)
        self.v_fut = tk.BooleanVar(value=True)
        self.v_cfd = tk.BooleanVar(value=d.use_cfd)
        self.v_tvs = tk.BooleanVar(value=d.use_tv_spot)
        self.v_tvp = tk.BooleanVar(value=d.use_tv_perp)
        # dynamic labels of the family toggles (active/total after removals)
        self.s_cfd_txt = tk.StringVar()
        self.s_tvs_txt = tk.StringVar()
        self.s_tvp_txt = tk.StringVar()
        rows = [
            ("Chart timeframe(s)", ttk.Entry(f, textvariable=self.v_chart, width=14)),
            ("Lower timeframe", ttk.Combobox(f, textvariable=self.v_lower, values=LOWER_TFS, width=11, state="readonly")),
            ("Source (volume direction)", ttk.Combobox(f, textvariable=self.v_source, values=SOURCES, width=11, state="readonly")),
            ("Different", ttk.Spinbox(f, textvariable=self.v_diff, from_=1, to=100, width=12)),
            ("Min Volume", ttk.Spinbox(f, textvariable=self.v_minvol, from_=55, to=100, width=12)),
            ("Volume SMA length", ttk.Spinbox(f, textvariable=self.v_sma, from_=1, to=200, width=12)),
            ("Min weight per market (0-1)", ttk.Spinbox(f, textvariable=self.v_conf, from_=0.0, to=1.0, increment=0.1, width=12)),
            ("Min exchanges per market", ttk.Spinbox(f, textvariable=self.v_cnt, from_=1, to=120, width=12)),
            ("Trade window (candles)", ttk.Spinbox(f, textvariable=self.v_tbars, from_=1, to=5000, width=12)),
            ("Max drawdown % (LOSS)", ttk.Spinbox(f, textvariable=self.v_maxdd, from_=-99.0, to=-0.1, increment=0.5, width=12)),
            ("Min profit % (WIN)", ttk.Spinbox(f, textvariable=self.v_minprof, from_=0.0, to=1000.0, increment=0.1, width=12)),
        ]
        for i, (label, w) in enumerate(rows):
            ttk.Label(f, text=label).grid(row=i, column=0, sticky="w", **pad)
            w.grid(row=i, column=1, sticky="w", **pad)
        ttk.Checkbutton(f, text="Show Global Signals (Long/Short)", variable=self.v_global).grid(
            row=len(rows), column=0, columnspan=2, sticky="w", **pad)
        ttk.Checkbutton(f, text="Spot", variable=self.v_spot).grid(row=len(rows) + 1, column=0, sticky="w", **pad)
        ttk.Checkbutton(f, text="Futures (USDT perpetual)", variable=self.v_fut).grid(
            row=len(rows) + 1, column=1, sticky="w", **pad)
        ttk.Checkbutton(f, textvariable=self.s_cfd_txt,
                        variable=self.v_cfd).grid(
            row=len(rows) + 2, column=0, columnspan=2, sticky="w", **pad)
        ttk.Checkbutton(f, textvariable=self.s_tvs_txt,
                        variable=self.v_tvs).grid(
            row=len(rows) + 3, column=0, sticky="w", **pad)
        ttk.Checkbutton(f, textvariable=self.s_tvp_txt,
                        variable=self.v_tvp).grid(
            row=len(rows) + 3, column=1, sticky="w", **pad)
        # user request 2026-11-27: every exchange list is reachable right here
        # in the settings panel too - the same entries as the Exchange menu:
        # rank by the current 24h volume, remove weak / zero-volume exchanges.
        f2 = ttk.Frame(f)
        f2.grid(row=len(rows) + 4, column=0, columnspan=2, sticky="w", **pad)
        self._exbtn = ttk.Menubutton(
            f2, text="Exchange lists - rank by 24h volume / remove...",
            direction="above")
        self._exbtn.pack(side="left")
        m0 = tk.Menu(self.root, tearoff=0)
        self._fill_exchange_menu(m0)
        self._exbtn.configure(menu=m0)
        # user request 2026-11-24: the gray help labels at the end of this box
        # were removed to keep the settings column uncluttered - the Exchange
        # menu in the menu bar documents the exchange lists.

        # --- history
        fh = ttk.LabelFrame(left, text="History (one coin or ALL)")
        fh.pack(fill="x", pady=(8, 0))
        self.v_hcoin = tk.StringVar(value="BTC")
        self.v_hdays = tk.StringVar(value=str(d.history_days))
        self.v_hsend = tk.BooleanVar(value=True)
        ttk.Label(fh, text="Coin").grid(row=0, column=0, sticky="w", **pad)
        ttk.Combobox(fh, textvariable=self.v_hcoin, values=("ALL",) + tuple(ASSETS),
                     width=10, state="readonly").grid(row=0, column=1, sticky="w", **pad)
        ttk.Label(fh, text="Days back").grid(row=1, column=0, sticky="w", **pad)
        ttk.Spinbox(fh, textvariable=self.v_hdays, from_=1, to=365, width=12).grid(row=1, column=1, sticky="w", **pad)
        ttk.Checkbutton(fh, text="Send summary to Telegram", variable=self.v_hsend).grid(row=2, column=0, columnspan=2, sticky="w", **pad)
        hbtns = ttk.Frame(fh)
        hbtns.grid(row=3, column=0, columnspan=2, sticky="we", **pad)
        self.btn_hist = ttk.Button(hbtns, text="Check history", command=self.on_history,
                                   style="Mango.TButton")
        self.btn_hist.pack(side="left", fill="x", expand=True, padx=(0, 4))
        self.btn_hist_stop = ttk.Button(hbtns, text="Stop", command=self.on_hist_stop,
                                        state="disabled", width=7, style="Mango.TButton")
        self.btn_hist_stop.pack(side="left")

        # --- live (coin dropdown: one coin, or ALL = every coin at once)
        fl = ttk.LabelFrame(left, text="Live - coins to monitor")
        fl.pack(fill="x", pady=(8, 0))
        # the hint gets its own line: packed inline after the buttons it made
        # this row wider than the settings column (bug 2026-11-24)
        ttk.Label(fl, text="ALL = all coins at once", foreground="gray").pack(
            side="top", anchor="w", padx=6, pady=(4, 0))
        rowf = ttk.Frame(fl)
        rowf.pack(side="top", fill="x")
        ttk.Label(rowf, text="Coins").pack(side="left", padx=(6, 4), pady=6)
        self.v_coins = tk.StringVar(value="ALL")
        ttk.Combobox(rowf, textvariable=self.v_coins, values=("ALL",) + tuple(ASSETS),
                     width=10, state="readonly").pack(side="left", pady=6)
        self.btn_live = ttk.Button(rowf, text="Start live", command=self.on_live,
                                   style="Mango.TButton")
        self.btn_live.pack(side="left", padx=6, pady=6)
        self.btn_stop = ttk.Button(rowf, text="Stop live", command=self.on_stop, state="disabled",
                                   style="Mango.TButton")
        self.btn_stop.pack(side="left", padx=6, pady=6)

        # --- telegram / proxy
        ft = ttk.LabelFrame(left, text="Telegram / proxy")
        ft.pack(fill="x", pady=(8, 0))
        self.v_tok = tk.StringVar(value=os.getenv("TELEGRAM_BOT_TOKEN", ""))
        self.v_chat = tk.StringVar(value=os.getenv("TELEGRAM_CHAT_ID", ""))
        self.v_proxy = tk.StringVar(value=os.getenv("PROXY", ""))
        for i, (label, var, show) in enumerate([("Bot token", self.v_tok, "*"), ("Chat ID", self.v_chat, ""),
                                                ("Proxy", self.v_proxy, "")]):
            ttk.Label(ft, text=label).grid(row=i, column=0, sticky="w", **pad)
            ttk.Entry(ft, textvariable=var, width=26, show=show).grid(row=i, column=1, sticky="w", **pad)

        # --- tradingview (optional login for higher CFD rate limits)
        fv = ttk.LabelFrame(left, text=f"TradingView login (optional, {len(TV_BROKERS_ALL)} CFD "
                                       f"+ {sum(len(v) for v in TV_CRYPTO_SPOT.values()) + sum(len(v) for v in TV_CRYPTO_PERP.values())} crypto feeds)")
        fv.pack(fill="x", pady=(8, 0))
        self.v_tvuser = tk.StringVar(value=d.tv_user)
        self.v_tvpass = tk.StringVar(value=d.tv_pass)
        ttk.Label(fv, text="TV username").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(fv, textvariable=self.v_tvuser, width=26).grid(row=0, column=1, sticky="w", **pad)
        ttk.Label(fv, text="TV password").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(fv, textvariable=self.v_tvpass, width=26, show="*").grid(row=1, column=1, sticky="w", **pad)
        ttk.Label(fv, text="free account = higher TradingView rate limits",
                  foreground="gray").grid(row=2, column=0, columnspan=2, sticky="w", **pad)

        # --- right side: log + history table
        self.status = tk.StringVar(value="Ready")
        ttk.Label(right, textvariable=self.status).pack(anchor="w")
        nb = ttk.Notebook(right)
        nb.pack(fill="both", expand=True)
        tab_log = ttk.Frame(nb)
        tab_hist = ttk.Frame(nb)
        nb.add(tab_log, text="Log")
        nb.add(tab_hist, text="History results")
        self.nb = nb
        self.tab_hist = tab_hist

        self.txt = tk.Text(tab_log, wrap="none", height=30, font=("Consolas", 9),
                           bg=DARK["panel"], fg=DARK["fg"], insertbackground=DARK["fg"],
                           selectbackground=DARK["select"], selectforeground="#ffffff",
                           relief="flat", borderwidth=0, highlightthickness=1,
                           highlightbackground=DARK["border"], highlightcolor=DARK["border"])
        sb = ttk.Scrollbar(tab_log, command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt.pack(fill="both", expand=True)

        cols = ("time", "asset", "exact coin", "tf", "side", "spot", "futures", "cfd",
                "tvspot", "tvperp", "weight", "names")
        self.tree = ttk.Treeview(tab_hist, columns=cols, show="headings")
        for c, w in zip(cols, (190, 55, 170, 55, 105, 80, 90, 80, 80, 80, 70, 1800)):
            self.tree.heading(c, text=f"bar start ({TZ_LABEL})" if c == "time" else c)
            self.tree.column(c, width=w, anchor="w")
        for tag, color in (("buy", "#4ade80"), ("sell", "#f87171"), ("long", "#60a5fa"), ("short", "#facc15")):
            self.tree.tag_configure(tag, foreground=color)
        # horizontal scrollbar: lets the user scroll to see every exchange name
        xsb = ttk.Scrollbar(tab_hist, orient="horizontal", command=self.tree.xview)
        sb2 = ttk.Scrollbar(tab_hist, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb2.set, xscrollcommand=xsb.set)
        xsb.pack(side="bottom", fill="x")      # packed before sb2 -> spans full width
        sb2.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True)

        # --- mouse-wheel scrolling for the settings column:
        # bind the handler on the canvas and every widget inside it
        def _bind_wheel(w):
            w.bind("<MouseWheel>", _on_mousewheel)
            w.bind("<Button-4>", _on_mousewheel)
            w.bind("<Button-5>", _on_mousewheel)
            for c in w.winfo_children():
                _bind_wheel(c)

        _bind_wheel(canvas)
        # exchange-list labels: active/total counts after removals + fresh menus
        self.refresh_ex_ui()

    # ---- settings persistence (user request 2026-12-02) ----------------
    def settings_save(self):
        """Write every settings-window value to SETTINGS_FILE (best-effort)."""
        try:
            data = {}
            for name in SETTINGS_VARS:
                var = getattr(self, name, None)
                if var is not None:
                    data[name] = var.get()
            tmp = SETTINGS_FILE + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
            os.replace(tmp, SETTINGS_FILE)
        except Exception as e:  # noqa: BLE001
            log.warning("cannot save %s: %s", SETTINGS_FILE, e)

    def settings_load(self):
        """Put the saved values back into the settings window. A missing or
        corrupt file just leaves the defaults."""
        try:
            with open(SETTINGS_FILE, encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict):
                return
        except Exception:  # noqa: BLE001
            return
        for name in SETTINGS_VARS:
            var = getattr(self, name, None)
            if var is None or name not in data:
                continue
            val = data[name]
            try:
                if isinstance(var, tk.BooleanVar):
                    if isinstance(val, bool):
                        var.set(val)
                elif isinstance(val, (str, int, float)) and not isinstance(val, bool):
                    val = str(val)
                    if name in ("v_tok", "v_chat", "v_proxy") and not val:
                        continue          # keep the environment-variable default
                    if name == "v_hcoin" and val not in ASSETS:
                        continue
                    if name == "v_coins" and val != "ALL" and val not in ASSETS:
                        continue
                    var.set(val)
            except Exception:  # noqa: BLE001
                pass

    # ---- settings ------------------------------------------------------
    def collect(self):
        try:
            p = Params(
                chart_tfs=tuple(t.strip() for t in self.v_chart.get().split(",") if t.strip()),
                lower_tf=self.v_lower.get().strip(),
                source=self.v_source.get(),
                different=int(self.v_diff.get()),
                min_vol=int(self.v_minvol.get()),
                vol_sma_len=int(self.v_sma.get()),
                min_confirm=float(self.v_conf.get()),
                min_exchange_count=int(self.v_cnt.get()),
                trade_bars=int(self.v_tbars.get()),
                max_dd_pct=float(self.v_maxdd.get()),
                min_profit_pct=float(self.v_minprof.get()),
                show_global=self.v_global.get(),
                use_spot=self.v_spot.get(),
                use_futures=self.v_fut.get(),
                use_cfd=self.v_cfd.get(),
                use_tv_spot=self.v_tvs.get(),
                use_tv_perp=self.v_tvp.get(),
                exchanges=self._ranked_selected(),
                live_assets=() if self.v_coins.get() == "ALL" else (self.v_coins.get(),),
                history_asset=self.v_hcoin.get(),
                history_days=int(self.v_hdays.get()),
                tg_history=self.v_hsend.get(),
                tg_token=self.v_tok.get().strip(),
                tg_chat=self.v_chat.get().strip(),
                proxy=self.v_proxy.get().strip(),
                tv_user=self.v_tvuser.get().strip(),
                tv_pass=self.v_tvpass.get().strip(),
            )
            p.validate()
            self.settings_save()
            return p
        except ValueError as e:
            messagebox.showerror("Invalid settings", str(e))
            return None

    # ---- buttons -------------------------------------------------------
    def on_history(self):
        p = self.collect()
        if p is None:
            return
        for i in self.tree.get_children():
            self.tree.delete(i)
        if self.engine.start_history(p):
            self.nb.select(0)

    def on_live(self):
        p = self.collect()
        if p is None:
            return
        if self.engine.start_live(p):
            self.nb.select(0)

    def on_stop(self):
        self.engine.stop_live()
        self.status.set("Stopping live...")

    def on_hist_stop(self):
        if self.engine.stop_history():
            self.status.set("Stopping history...")

    # ---- Exchange menu --------------------------------------------------
    def _ex_vars(self):
        """GUI on/off state of every exchange list, seeded from the persisted
        vc69v5_exchanges.json (user request 2026-11-27)."""
        dis = set(EX_STATE["ccxt"]["disabled"])
        self.v_ex = {l: tk.BooleanVar(value=l not in dis) for l, _ in EXCHANGES}
        rem_c = EX_STATE["cfd"]["removed"]   # {"BTC": [...], "XAU": [...]}
        self.v_cfd_on = {a: {b: tk.BooleanVar(value=b not in set(rem_c.get(a) or []))
                             for b in TV_BROKERS[a]}
                         for a in ("BTC", "XAU")}
        self.v_tvf = {}
        for bucket, table in (("tvs", TV_CRYPTO_SPOT), ("tvp", TV_CRYPTO_PERP)):
            for sym, feeds in table.items():
                rem = set(EX_STATE[bucket][sym]["removed"])
                self.v_tvf[sym] = {e: tk.BooleanVar(value=e not in rem)
                                   for e, _v in feeds}

    def _fill_exchange_menu(self, mex):
        """Entries of the Exchange lists menu (menu bar + settings panel)."""
        # separate BTCUSD / XAUUSD CFD broker lists (user request 2026-11-27)
        for a in ("BTC", "XAU"):
            n_cfd = sum(1 for v in self.v_cfd_on[a].values() if v.get())
            mex.add_command(label=f"{TV_SYMBOLS[a]} - CFD brokers "
                                  f"({n_cfd}/{len(TV_BROKERS[a])})",
                            command=lambda aa=a: self.show_cfd_brokers(aa))
        mex.add_separator()
        mex.add_command(label="TradingView crypto exchange feeds (ranked by 24h volume)",
                        state="disabled")
        for sym in TV_CRYPTO_SPOT:
            n_on = sum(1 for v in self.v_tvf[sym].values() if v.get())
            mex.add_command(label=f"{sym} - spot ({n_on}/{len(self.v_tvf[sym])} exchanges)",
                            command=lambda s=sym: self.show_exchange_list(s))
        mex.add_separator()
        mex.add_command(label="TradingView perpetual feeds (USDT.P)", state="disabled")
        for sym in TV_CRYPTO_PERP:
            n_on = sum(1 for v in self.v_tvf[sym].values() if v.get())
            mex.add_command(label=f"{sym} - perpetual ({n_on}/{len(self.v_tvf[sym])} exchanges)",
                            command=lambda s=sym: self.show_exchange_list(s))
        mex.add_separator()
        mex.add_command(label="ccxt exchanges (spot + futures, ranked by 24h volume)",
                        state="disabled")
        n_cc = sum(1 for v in self.v_ex.values() if v.get())
        mex.add_command(label=f"Enable / disable ccxt exchanges ({n_cc}/{len(EXCHANGES)})...",
                        command=self.show_ccxt_exchanges)

    def _build_exchange_menu(self):
        """(Re)fill the menu-bar Exchange cascade with fresh counts."""
        if not hasattr(self, "_mex"):
            self._mex = tk.Menu(self._mb, tearoff=0)
            self._mb.add_cascade(label="Exchange", menu=self._mex)
        else:
            self._mex.delete(0, "end")
        self._fill_exchange_menu(self._mex)

    def refresh_ex_ui(self):
        """Refresh every exchange-list label (family toggles, menus) after
        the volumes or the removals changed."""
        n_btc = sum(1 for v in self.v_cfd_on["BTC"].values() if v.get())
        n_xau = sum(1 for v in self.v_cfd_on["XAU"].values() if v.get())
        self.s_cfd_txt.set(f"CFD brokers - TradingView (BTCUSD {n_btc}/"
                           f"{len(TV_BROKERS['BTC'])}, XAUUSD {n_xau}/"
                           f"{len(TV_BROKERS['XAU'])})")
        n_s_on = sum(1 for sym, vs in self.v_tvf.items()
                     if not sym.endswith(".P") for v in vs.values() if v.get())
        n_s_tot = sum(len(vs) for sym, vs in self.v_tvf.items()
                      if not sym.endswith(".P"))
        self.s_tvs_txt.set(f"TV crypto spot ({n_s_on}/{n_s_tot})")
        n_p_on = sum(1 for sym, vs in self.v_tvf.items()
                     if sym.endswith(".P") for v in vs.values() if v.get())
        n_p_tot = sum(len(vs) for sym, vs in self.v_tvf.items()
                      if sym.endswith(".P"))
        self.s_tvp_txt.set(f"TV crypto perpetual ({n_p_on}/{n_p_tot})")
        self._build_exchange_menu()
        if hasattr(self, "_exbtn"):
            m0 = tk.Menu(self.root, tearoff=0)
            self._fill_exchange_menu(m0)
            self._exbtn.configure(menu=m0)

    def _save_ex_state(self):
        """Write the current removals / toggles to vc69v5_exchanges.json and
        refresh the labels - removals survive closing the program."""
        EX_STATE["ccxt"]["disabled"] = sorted(l for l, v in self.v_ex.items()
                                              if not v.get())
        for a in ("BTC", "XAU"):
            EX_STATE["cfd"]["removed"][a] = sorted(
                b for b, v in self.v_cfd_on[a].items() if not v.get())
        for sym, vs in self.v_tvf.items():
            EX_STATE[_tv_bucket(sym)][sym]["removed"] = \
                sorted(e for e, v in vs.items() if not v.get())
        exchange_state_save()
        self.refresh_ex_ui()

    def _ranked_selected(self):
        """Selected ccxt exchanges, biggest 24h volume first (user request
        2026-11-27); never-measured ones keep the static order after them."""
        sel = [l for l, _ in EXCHANGES if self.v_ex[l].get()]
        vol = EX_STATE["ccxt"]["vol"]
        sel.sort(key=lambda l: -(vol[l] if l in vol and vol[l] is not None else -1.0))
        return tuple(sel)

    def _toggle_grid(self, parent, items, ncols=3):
        """Grid of checkbuttons for one exchange-list dialog (already ranked).
        items = [(name, text, BooleanVar)] - every change is persisted."""
        fe = ttk.Frame(parent)
        for i, (_name, text, var) in enumerate(items):
            ttk.Checkbutton(fe, text=text, variable=var,
                            command=self._save_ex_state).grid(
                row=i // ncols, column=i % ncols, sticky="w", padx=6, pady=1)
        return fe

    def _ex_dialog_buttons(self, win, vars_map, vol_map, note):
        """All / None / Remove zero-volume / Refresh buttons + note of one
        exchange-list dialog. vol_map: name -> 24h volume (None = unmeasured)."""
        bar = ttk.Frame(win)
        bar.pack(fill="x", padx=10, pady=(6, 0))

        def set_all(on):
            for v in vars_map.values():
                v.set(on)
            self._save_ex_state()

        def remove_zero():
            n = 0
            for name, v in vars_map.items():
                vol = vol_map.get(name)
                if v.get() and vol is not None and vol <= 0:
                    v.set(False)
                    n += 1
            if n:
                self._save_ex_state()
                messagebox.showinfo("Removed", f"{n} zero-volume exchange(s) removed.")
            else:
                messagebox.showinfo(
                    "Nothing to remove",
                    "No exchange with a measured 24h volume of zero.\n"
                    "If no volumes are shown yet, click 'Refresh 24h volumes' first.")

        def refresh():
            threading.Thread(target=refresh_tv_volumes,
                             kwargs={"force": True,
                                     "ui": lambda k, v: self.q.put((k, v))},
                             daemon=True).start()

        ttk.Button(bar, text="All", width=6,
                   command=lambda: set_all(True)).pack(side="left", padx=(0, 4))
        ttk.Button(bar, text="None", width=6,
                   command=lambda: set_all(False)).pack(side="left")
        ttk.Button(bar, text="Remove zero-volume",
                   command=remove_zero).pack(side="left", padx=(10, 0))
        ttk.Button(bar, text="Refresh 24h volumes",
                   command=refresh).pack(side="left", padx=(10, 0))
        ttk.Label(win, text=note, foreground=DARK["muted"], wraplength=520,
                  justify="left").pack(anchor="w", padx=10, pady=6)

    @staticmethod
    def _fmt_vol_txt(v):
        return App._compact_vol(v) if v is not None else "-"

    def show_cfd_brokers(self, asset):
        """Exchange menu: ONE asset's CFD broker list (BTCUSD or XAUUSD - the
        two lists are separate, user request 2026-11-27) - ranked by the
        current 24h tick volume of THAT symbol, removable per asset,
        persisted. Removed brokers are skipped in every scan of that asset."""
        sym = TV_SYMBOLS[asset]
        ranked = merged_cfd(asset)
        vol_map = {b: (v.get(sym) if v else None) for b, v in ranked}
        items = [(b, f"{b}  ({self._fmt_vol_txt(vol_map[b])})", self.v_cfd_on[asset][b])
                 for b, _v in ranked]
        win = tk.Toplevel(self.root)
        win.title(f"{sym} - CFD brokers ({len(TV_BROKERS[asset])}, "
                  f"ranked by 24h tick volume)")
        win.configure(bg=DARK["bg"])
        fe = ttk.LabelFrame(win, text=f"Brokers (TradingView {sym} feeds)")
        fe.pack(fill="both", expand=True, padx=10, pady=10)
        self._toggle_grid(fe, items).pack(fill="both", expand=True)
        ts = EX_STATE["cfd"]["ts"]
        note = (f"volume = 24h tick volume of {sym} on each broker feed - the "
                "list is re-ranked at every program start"
                + (f", last measurement {ts}" if ts else "") +
                ". Removed brokers are skipped in every scan of this symbol "
                "and stay removed after a restart (vc69v5_exchanges.json). "
                "The BTCUSD / XAUUSD lists are separate.")
        self._ex_dialog_buttons(win, self.v_cfd_on[asset], vol_map, note)

    def show_ccxt_exchanges(self):
        """Exchange menu: enable/disable the ccxt exchanges, ranked by the last
        measured 24h volume (user requests 2026-11-24 + 2026-11-27).
        None = TradingView-only."""
        ranked = merged_ccxt()
        vol_map = {l: v for l, v in ranked}
        items = [(l, f"{l}  ({self._fmt_vol_txt(v)})", self.v_ex[l])
                 for l, v in ranked]
        win = tk.Toplevel(self.root)
        win.title(f"ccxt exchanges ({len(EXCHANGES)}, ranked by 24h volume)")
        win.configure(bg=DARK["bg"])
        fe = ttk.LabelFrame(win, text="Exchanges (ccxt spot + futures)")
        fe.pack(fill="both", expand=True, padx=10, pady=10)
        self._toggle_grid(fe, items).pack(fill="both", expand=True)
        ts = EX_STATE["ccxt"]["ts"]
        note = ("volume = 24h BTC volume (spot + perpetual, USDT), measured "
                "automatically at every history / live run"
                + (f", last measurement {ts}" if ts else
                   f" (static rank {CCXT_SCAN_DATE})") +
                ". None = TradingView-only mode (CFD + TV spot + TV perp); "
                "changes persist across restarts (vc69v5_exchanges.json).")
        self._ex_dialog_buttons(win, self.v_ex, vol_map, note)

    @staticmethod
    def _compact_vol(v):
        for div, tag in ((1e12, "T"), (1e9, "B"), (1e6, "M"), (1e3, "K")):
            if v >= div:
                return f"{v / div:.2f}{tag}"
        return f"{v:,.0f}"

    def show_exchange_list(self, sym):
        """Exchange submenu: ONE symbol's TradingView exchange list, ranked by
        the current 24h volume; exchanges can be removed here (user request
        2026-11-27). Every symbol has its own list - lists are never merged."""
        perp = sym.endswith(".P")
        ranked = merged_tvp(sym) if perp else merged_tvs(sym)
        vars_map = self.v_tvf[sym]
        vol_map = {e: v for e, v, _live in ranked}
        items = [(e, f"{e}  ({self._fmt_vol_txt(v)})", vars_map[e])
                 for e, v, _live in ranked]
        win = tk.Toplevel(self.root)
        kind = "perpetual" if perp else "spot"
        win.title(f"{sym} - TradingView {kind} feeds, ranked by 24h volume")
        win.configure(bg=DARK["bg"])
        fe = ttk.LabelFrame(win, text=f"{sym} feeds ({len(ranked)} exchanges)")
        fe.pack(fill="both", expand=True, padx=10, pady=10)
        self._toggle_grid(fe, items).pack(fill="both", expand=True)
        live_ts = EX_STATE[_tv_bucket(sym)][sym]["ts"]
        if perp:
            unit = ("24h volume as reported by TradingView, in contract units "
                    "(the engine normalizes each of these sources individually)")
        else:
            unit = "24h traded value in USDT"
        note = (f"volume = {unit}; the list is re-ranked at every program start. "
                f"Static scan {TV_SCAN_DATES.get(sym, TV_SCAN_DATE)}"
                + (f", live refresh {live_ts}" if live_ts else "") +
                ". Removed exchanges are skipped in every scan and stay removed "
                "after a restart (vc69v5_exchanges.json).")
        self._ex_dialog_buttons(win, vars_map, vol_map, note)

    def _vol_refresher(self):
        """Background thread body: re-rank every TV list at program start."""
        try:
            refresh_tv_volumes(ui=lambda k, v: self.q.put((k, v)))
        except Exception as e:  # noqa: BLE001
            log.warning("exchange volume refresh failed: %s", e)

    def on_close(self):
        self.settings_save()
        self.engine.stop_history()
        try:
            self.engine.submit(self.engine.shutdown()).result(timeout=8)
        except Exception:  # noqa: BLE001
            pass
        self.root.destroy()

    # ---- queue from engine ----------------------------------------------
    def poll_queue(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self.txt.insert("end", payload + "\n")
                    if int(self.txt.index("end-1c").split(".")[0]) > 3000:
                        self.txt.delete("1.0", "500.0")
                    self.txt.see("end")
                elif kind == "hist_state":
                    self.btn_hist.configure(state="disabled" if payload else "normal")
                    self.btn_hist_stop.configure(state="normal" if payload else "disabled")
                    if payload:
                        self.status.set("History running...")
                    else:
                        self.status.set("Live running" if self.btn_stop["state"] == "normal" else "Ready")
                elif kind == "live_state":
                    self.btn_live.configure(state="disabled" if payload else "normal")
                    self.btn_stop.configure(state="normal" if payload else "disabled")
                    self.status.set("Live running" if payload else "Ready")
                elif kind == "exstate":
                    self.refresh_ex_ui()
                    if self.btn_stop["state"] == "normal" \
                            or self.btn_hist_stop["state"] == "normal":
                        pass          # a run is active - keep its status text
                    else:
                        self.status.set(payload or "Ready")
                elif kind == "hist_rows":
                    for r in reversed(payload):   # newest first
                        side = r["side"]
                        self.tree.insert("", "end", values=(
                            r["time"], r["asset"], r.get("coins", ""), r["chart_tf"], side,
                            r["spot_count"], r["futures_count"], r["cfd_count"],
                            r["tvspot_count"], r["tvperp_count"],
                            f"{r['weight']}%" if r["weight"] != "" else "",
                            (str(r["exchanges"]) + ("  |  " + r["pairs"] if r.get("pairs") else ""))),
                            tags=({"BUY": "buy", "SELL": "sell", "GLOBAL LONG": "long",
                                   "GLOBAL SHORT": "short"}.get(side, ""),))
                    self.nb.select(1)
        except queue.Empty:
            pass
        self.root.after(150, self.poll_queue)

    def run(self):
        self.root.mainloop()


def main():
    if tk is None:
        raise SystemExit("tkinter is not available in this Python installation.")
    App().run()


if __name__ == "__main__":
    main()
