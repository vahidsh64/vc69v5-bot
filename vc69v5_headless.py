#!/usr/bin/env python3
"""
vc69v5 headless runner - one check per invocation, made for GitHub Actions.
Runs the LATEST Windows program (vc69v5_app.py) without a window.

Every run:
  1. reads settings.toml (all settings live there - edit it on GitHub)
  2. first run only: sends a Telegram TEST message (connection check)
  3. downloads the recent candles of every source (ccxt + TradingView/CFD)
  4. evaluates EVERY chart bar closed since the previous run (state file),
     so a late GitHub trigger never misses or repeats a signal
  5. sends every new signal to Telegram in exactly the live format of the
     Windows program:
        🟢 BUY  BTC/USDT  3m / 1m
        Spot: 2/14/27
        Futu: 5/14/79
        Weight: 19%
        2026-11-09 10:18
     (x/y/z = confirming exchanges / exchanges with data / their volume % of
      that market).  No price / take-profit / stop-loss is sent.

The firing rule is the Windows program's own rule, the same for every coin:
a signal fires when ANY ONE market (spot / futures / CFD / TV-spot / TV-perp)
has at least [signal].min_exchanges confirming exchanges holding at least
[signal].min_weight % of THAT market's volume.

Secrets (GitHub -> Settings -> Secrets and variables -> Actions):
  TG_TOKEN / TG_CHAT      Telegram bot token and chat id
  TV_USER / TV_PASS       optional TradingView login (fewer rate limits)

Local tests:
  python vc69v5_headless.py --check-settings     validate settings.toml and print it
  python vc69v5_headless.py --dry-run            run once, log signals, send nothing
"""

import argparse
import asyncio
import dataclasses
import json
import logging
import os
import sys
import threading
import time
import tomllib
from datetime import datetime, timezone

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import vc69v5_app as app  # noqa: E402

log = logging.getLogger("vc69v5.headless")

TEHRAN = app.TZ
MINUTE_MS = app.MINUTE_MS
STATE_VERSION = 1

DEFAULTS = {
    "telegram": {"test_message_id": 1},
    "tradingview": {"enabled": True},
    "exchanges": {"exclude": []},
    "assets": {"list": list(app.ASSETS)},
    "markets": {"spot": True, "futures": True, "cfd": True, "tv_spot": True, "tv_perp": True},
    "signal": {
        "chart_timeframes": ["3m", "15m", "30m", "45m"],
        "lower_timeframe": "1m",
        "source": "close",
        "different": 5,
        "min_volume": 69,
        "volume_sma_length": 20,
        "min_exchanges": 2,
        "min_weight": 10,
        "show_global_signals": False,
    },
    "runtime": {
        "first_run_tehran": "",
        "first_window_min": 15,
        "max_lookback_min": 360,
        "max_run_minutes": 12,
        "exchange_load_seconds": 150,
        "backfill_seconds": 150,
        "tv_seconds": 300,
    },
}


class SettingsError(Exception):
    pass


# =====================================================================
# settings.toml
# =====================================================================
def _num(v, where, lo, hi, as_int=False):
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        raise SettingsError(f"{where}: must be a number (got {v!r})")
    if as_int and int(v) != v:
        raise SettingsError(f"{where}: must be a whole number (got {v!r})")
    if not lo <= v <= hi:
        raise SettingsError(f"{where}: must be between {lo} and {hi} (got {v!r})")
    return int(v) if as_int else float(v)


def _bool(v, where):
    if not isinstance(v, bool):
        raise SettingsError(f"{where}: must be true or false (got {v!r})")
    return v


def _table(raw, name):
    """built-in defaults <- the table in settings.toml (unknown keys are errors)."""
    t = raw.get(name, {})
    if not isinstance(t, dict):
        raise SettingsError(f"[{name}] must be a table")
    unknown = set(t) - set(DEFAULTS[name])
    if unknown:
        raise SettingsError(f"[{name}]: unknown setting(s) {sorted(unknown)} - allowed: "
                            f"{', '.join(sorted(DEFAULTS[name]))}")
    return {**DEFAULTS[name], **t}


def load_settings(path):
    try:
        with open(path, "rb") as f:
            raw = tomllib.load(f)
    except FileNotFoundError:
        raise SettingsError(f"settings file not found: {path}")
    except tomllib.TOMLDecodeError as e:
        raise SettingsError(f"settings.toml has a syntax error: {e}")
    unknown = set(raw) - set(DEFAULTS)
    if unknown:
        raise SettingsError(f"unknown section(s) {sorted(unknown)} - allowed: "
                            f"{', '.join(f'[{k}]' for k in DEFAULTS)}")

    tg = _table(raw, "telegram")
    test_id = tg["test_message_id"]
    if isinstance(test_id, bool) or not isinstance(test_id, int):
        raise SettingsError("[telegram].test_message_id must be a whole number")

    rt = _table(raw, "runtime")
    for k in ("first_window_min", "max_lookback_min", "max_run_minutes",
              "exchange_load_seconds", "backfill_seconds", "tv_seconds"):
        rt[k] = _num(rt[k], f"[runtime].{k}", 1, 100000, as_int=True)
    if not isinstance(rt["first_run_tehran"], str):
        raise SettingsError("[runtime].first_run_tehran must be a text like \"2026-11-08 13:30\"")

    tv_enabled = _bool(_table(raw, "tradingview")["enabled"], "[tradingview].enabled")

    exclude = {str(x).upper() for x in _table(raw, "exchanges")["exclude"]}
    known = {l for l, _ in app.EXCHANGES}
    bad = exclude - known
    if bad:
        raise SettingsError(f"[exchanges].exclude: unknown exchange(s) {sorted(bad)} - "
                            f"known: {', '.join(sorted(known))}")
    labels = tuple(l for l, _ in app.EXCHANGES if l not in exclude)

    assets = [str(a).upper() for a in _table(raw, "assets")["list"]]
    if not assets:
        raise SettingsError("[assets].list is empty")
    bad = [a for a in assets if a not in app.ASSETS]
    if bad:
        raise SettingsError(f"[assets].list: unknown coin(s) {bad} - choose from {', '.join(app.ASSETS)}")
    assets = list(dict.fromkeys(assets))

    mk = _table(raw, "markets")
    mk = {k: _bool(v, f"[markets].{k}") for k, v in mk.items()}

    sg = _table(raw, "signal")
    tfs = sg["chart_timeframes"]
    if not isinstance(tfs, list) or not tfs or not all(isinstance(t, str) for t in tfs):
        raise SettingsError('[signal].chart_timeframes: use a list like ["3m", "15m"]')
    if not isinstance(sg["lower_timeframe"], str):
        raise SettingsError('[signal].lower_timeframe: use a text like "1m"')
    if sg["source"] not in app.SOURCES:
        raise SettingsError(f"[signal].source: choose from {', '.join(app.SOURCES)}")

    p = app.Params(
        chart_tfs=tuple(t.strip() for t in tfs),
        lower_tf=sg["lower_timeframe"].strip(),
        source=sg["source"],
        different=_num(sg["different"], "[signal].different", 1, 100, as_int=True),
        min_vol=_num(sg["min_volume"], "[signal].min_volume", 55, 100, as_int=True),
        vol_sma_len=_num(sg["volume_sma_length"], "[signal].volume_sma_length", 1, 200, as_int=True),
        min_confirm=_num(sg["min_weight"], "[signal].min_weight", 0, 100) / 100.0,
        min_exchange_count=_num(sg["min_exchanges"], "[signal].min_exchanges", 1, 100, as_int=True),
        show_global=_bool(sg["show_global_signals"], "[signal].show_global_signals"),
        use_spot=mk["spot"], use_futures=mk["futures"],
        use_cfd=mk["cfd"] and tv_enabled,
        use_tv_spot=mk["tv_spot"] and tv_enabled,
        use_tv_perp=mk["tv_perp"] and tv_enabled,
        exchanges=labels,
        live_assets=tuple(assets),
    )
    try:
        p.validate()
    except ValueError as e:
        raise SettingsError(str(e))
    if not tv_enabled and (mk["cfd"] or mk["tv_spot"] or mk["tv_perp"]):
        log.info("[tradingview] is off - CFD / TV-spot / TV-perp markets are not used")
    return {"telegram": {"test_message_id": test_id}, "runtime": rt, "tv_enabled": tv_enabled,
            "assets": assets, "params": p}


def settings_text(s):
    p = s["params"]
    mk = [n for n, on in (("spot", p.use_spot), ("futures", p.use_futures), ("CFD", p.use_cfd),
                          ("TV-spot", p.use_tv_spot), ("TV-perp", p.use_tv_perp)) if on]
    return (f"Coins: {', '.join(s['assets'])}\n"
            f"Charts: {','.join(p.chart_tfs)} / LTF {p.lower_tf}\n"
            f"Rule: one market with >= {p.min_exchange_count} confirming exchanges holding "
            f">= {round(p.min_confirm * 100)}% of its volume\n"
            f"Markets: {', '.join(mk)} | exchanges: {len(p.exchanges)}")


# =====================================================================
# state
# =====================================================================
def load_state(path):
    try:
        with open(path, encoding="utf-8") as f:
            st = json.load(f)
        if isinstance(st, dict) and st.get("v") == STATE_VERSION \
                and isinstance(st.get("last_bar"), dict):
            st.setdefault("test_id", None)
            return st
        log.warning("state file has an unknown format - starting fresh")
    except FileNotFoundError:
        log.info("no state file yet - first run")
    except Exception as e:  # noqa: BLE001
        log.warning("cannot read state (%s) - starting fresh", e)
    return {"v": STATE_VERSION, "last_bar": {}, "first_done": False,
            "last_run_utc": None, "test_id": None}


def save_state(path, st):
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False, indent=1, sort_keys=True)
    os.replace(tmp, path)


# =====================================================================
# telegram
# =====================================================================
async def tg_send(token, chat, text, dry, proxy=""):
    """True only when Telegram really accepted the message (or in --dry-run)."""
    if dry:
        log.info("[dry-run] would send:\n%s", text)
        return True
    if not token or not chat:
        log.error("Telegram NOT configured: secrets TG_TOKEN / TG_CHAT are empty - message not sent")
        return False
    import aiohttp
    url = f"https://api.telegram.org/bot{token}/sendMessage"
    for attempt in range(3):
        try:
            async with aiohttp.ClientSession() as s:
                async with s.post(url, json={"chat_id": chat, "text": text[:4000]},
                                  proxy=proxy or None,
                                  timeout=aiohttp.ClientTimeout(total=30)) as r:
                    if r.status == 200:
                        return True
                    log.warning("Telegram HTTP %s: %s", r.status, (await r.text())[:160])
                    if r.status in (400, 401, 403, 404):    # wrong token / chat id: retry is useless
                        return False
        except Exception as e:  # noqa: BLE001
            log.warning("Telegram send failed (try %d/3): %s", attempt + 1, e)
        await asyncio.sleep(2 * (attempt + 1))
    return False


async def maybe_send_test(settings, state, tg, dry):
    want = settings["telegram"]["test_message_id"]
    if state.get("test_id") == want:
        return
    now = datetime.now(TEHRAN).strftime("%Y-%m-%d %H:%M")
    text = ("✅ VC69V5 bot - Telegram test\n"
            f"Connection OK ({now}, Tehran time)\n\n"
            "Active settings:\n" + settings_text(settings) + "\n\n"
            "Signal lines look like:  Spot: 2/15/40\n"
            "2 = confirming exchanges, 15 = exchanges with data in that market,\n"
            "40 = their share of that market's volume %.\n"
            "This test is sent once. To send it again, change test_message_id in settings.toml.")
    ok = await tg_send(tg["token"], tg["chat"], text, dry, tg["proxy"])
    if ok and not dry:
        state["test_id"] = want
        log.info("Telegram test message sent")
    elif not ok:
        log.error("Telegram TEST FAILED - check the TG_TOKEN / TG_CHAT secrets "
                  "(chat id: write to the bot first; groups/channels need the bot as member/admin)")


# =====================================================================
# helpers
# =====================================================================
async def timed(coro, seconds, what):
    try:
        return await asyncio.wait_for(coro, timeout=max(5, seconds))
    except asyncio.TimeoutError:
        log.warning("%s exceeded %ds - continuing with what was loaded", what, seconds)


async def fill_tv(eng, p, crypto, cfd, n_crypto, n_cfd_by_series, budget_s):
    """TradingView download in small chunks: the time budget is respected and partial
    progress is kept. The first chunk is a probe - if TradingView returns nothing
    (servers of GitHub are often blocked) the rest is skipped at once."""
    end = time.time() + budget_s
    probe_done = False
    for name, lst in (("crypto feeds", crypto), ("CFD feeds", cfd)):
        i = 0
        while i < len(lst):
            if time.time() > end:
                log.warning("TradingView time budget (%ds) used up - the remaining %s "
                            "are skipped this run", budget_s, name)
                return
            size = 4 if not probe_done else 10
            chunk = lst[i:i + size]
            i += size
            n = max(n_cfd_by_series.get(s.label + "|" + s.symbol, n_crypto) for s in chunk) \
                if name == "CFD feeds" else n_crypto
            await eng.tv_fill(chunk, p, n)
            if not probe_done:
                probe_done = True
                got = sum(1 for s in chunk if len(s.ts))
                if got == 0:
                    log.warning("TradingView returned NO data (the server is probably blocked "
                                "by TradingView) - all TradingView / CFD feeds are skipped this run")
                    return


def probe_text(res_buy, res_sell):
    parts = []
    for side, info in (("BUY", res_buy), ("SELL", res_sell)):
        parts.append(f"{side} {app.counts_line(info) if info else '-'}")
    return " | ".join(parts)


# =====================================================================
# one pass
# =====================================================================
async def one_pass(eng, settings, state_path, dry, tg):
    t0 = time.time()
    rt = settings["runtime"]
    p = settings["params"]
    assets = settings["assets"]
    p.tg_token, p.tg_chat, p.proxy = tg["token"], tg["chat"], tg["proxy"]
    p.tv_user, p.tv_pass = tg["tv_user"], tg["tv_pass"]
    deadline = t0 + rt["max_run_minutes"] * 60
    now_ms = int(time.time() * 1000)

    fr = rt["first_run_tehran"]
    if fr:
        try:
            fr_ms = int(datetime.strptime(fr, "%Y-%m-%d %H:%M")
                        .replace(tzinfo=TEHRAN).timestamp() * 1000)
        except ValueError:
            raise SettingsError(f"[runtime].first_run_tehran '{fr}': use 'YYYY-MM-DD HH:MM'")
        if now_ms < fr_ms:
            log.info("Before the configured first run (%s Tehran) - nothing to do.", fr)
            return

    state = load_state(state_path)
    await maybe_send_test(settings, state, tg, dry)
    save_state(state_path, state)

    L_min = app.parse_tf_minutes(p.lower_tf)
    L_ms = L_min * MINUTE_MS
    c_max = max(app.parse_tf_minutes(t) for t in p.chart_tfs)

    def first_last(a, tf):
        C = app.parse_tf_minutes(tf) * MINUTE_MS
        last = state["last_bar"].get(f"{a}|{tf}")
        if last is None:                         # first run: only the last few minutes
            last = (now_ms - rt["first_window_min"] * MINUTE_MS) // C * C
        cap = (now_ms - rt["max_lookback_min"] * MINUTE_MS) // C * C
        return max(int(last), cap)               # a stale state never floods Telegram

    oldest_last = min(first_last(a, tf) for a in assets for tf in p.chart_tfs)
    needed_min = (p.vol_sma_len + 1) * c_max + L_min + 5 \
        + max(0, (now_ms - oldest_last) // MINUTE_MS)

    log.info("settings: %s", settings_text(settings).replace("\n", " | "))
    await timed(eng.ensure_exchanges(p.exchanges, p.proxy),
                rt["exchange_load_seconds"], "Loading exchanges")
    log.info("%d ccxt exchange(s) ready: %s", len(eng.exchanges), ", ".join(sorted(eng.exchanges)))

    series_by = eng.build_sources(assets, p)
    all_series = [s for lst in series_by.values() for s in lst]
    ccxt_series = [s for s in all_series if s.label.endswith(("-S", "-F"))]
    tv_series = [s for s in all_series if s not in ccxt_series]
    cfd_series = [s for s in tv_series if s.label.endswith(app.TV_CFD_SUFFIX)]
    crypto_tv = [s for s in tv_series if s not in cfd_series]
    if not all_series:
        log.error("No sources found at all - nothing to evaluate")
        return

    sem = asyncio.Semaphore(app.MAX_CONCURRENCY)
    log.info("Downloading ~%d min of candles for %d ccxt sources...", needed_min, len(ccxt_series))
    await timed(asyncio.gather(*[app.backfill(eng.exchanges[s.ex_label], s, needed_min, sem)
                                 for s in ccxt_series if s.ex_label in eng.exchanges]),
                rt["backfill_seconds"], "ccxt candle download")

    if tv_series:
        n_crypto = min(app.TV_MAX_BARS, max(500, -(-needed_min // L_min) + 80))
        # XAU CFD needs the pre-weekend bars right after the weekly closure
        xau_break = any(app.xau_weekend_closed(now_ms - k * 30 * MINUTE_MS)[0]
                        for k in range(0, (needed_min + 60) // 30 + 2))
        n_cfd = {}
        for s in cfd_series:
            n_cfd[s.label + "|" + s.symbol] = app.TV_MAX_BARS if (
                xau_break and s.symbol == app.TV_SYMBOLS["XAU"]) else min(
                app.TV_MAX_BARS, max(1500, n_crypto))
        log.info("Downloading TradingView feeds: %d crypto + %d CFD sources "
                 "(budget %ds)...", len(crypto_tv), len(cfd_series), rt["tv_seconds"])
        await fill_tv(eng, p, crypto_tv, cfd_series, n_crypto, n_cfd, rt["tv_seconds"])
        for lst in series_by.values():
            try:
                app.rescale_tv(lst)
            except Exception as e:  # noqa: BLE001
                log.warning("rescale_tv failed: %s", e)

    p_probe = dataclasses.replace(p, min_exchange_count=1, min_confirm=0.0)
    total_bars = total_signals = 0
    for a in assets:
        lst = series_by.get(a, [])
        if time.time() > deadline:
            log.warning("%s: run time limit (%d min) reached - skipped, picked up next run",
                        a, rt["max_run_minutes"])
            continue
        if not lst:
            log.warning("%s: no sources - skipped", a)
            continue
        coin_map = {s.label: s.coin for s in lst}
        for tf in p.chart_tfs:
            C_ms = app.parse_tf_minutes(tf) * MINUTE_MS
            b_now = now_ms // C_ms * C_ms        # close time of the newest closed bar
            last = first_last(a, tf)
            n_bars = n_sig = 0
            for B in range(last + C_ms, b_now + 1, C_ms):
                xau_closed = a == "XAU" and app.xau_weekend_closed(B)[0]
                per_ex = []
                for s in lst:
                    if xau_closed and s.label.endswith(app.TV_CFD_SUFFIX):
                        continue                 # gold CFD session closed (weekend)
                    h = app.source_hist(s, B, C_ms, L_ms, p)
                    if h is not None:
                        per_ex.append((s.label, h))
                if not per_ex:
                    continue
                res = app.combine(per_ex, p, a, tf, coin_map)
                n_bars += 1
                pr = app.combine(per_ex, p_probe, a, tf, coin_map)
                log.info("%s %s bar %s | %d sources | %s", a, tf,
                         app.fmt_time(B - C_ms), res["used"], probe_text(pr["buy"], pr["sell"]))
                for side, info in app.signals_from(res):
                    text = app.format_signal(side, a, tf, p.lower_tf, B, info)
                    log.info("SIGNAL\n%s", text)
                    if await tg_send(tg["token"], tg["chat"], text, dry, tg["proxy"]):
                        n_sig += 1
                    else:
                        log.error("Telegram delivery FAILED for the signal above")
            log.info("CHECKED %s %s: %d closed bar(s), %d signal(s)", a, tf, n_bars, n_sig)
            total_bars += n_bars
            total_signals += n_sig
            state["last_bar"][f"{a}|{tf}"] = b_now
            save_state(state_path, state)        # progress is kept even if a later coin fails

    state["first_done"] = True
    state["last_run_utc"] = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    save_state(state_path, state)
    log.info("DONE in %.0fs: %d bar(s) evaluated, %d signal(s).", time.time() - t0,
             total_bars, total_signals)


# =====================================================================
def main():
    here = os.path.dirname(os.path.abspath(__file__))
    ap = argparse.ArgumentParser(description="vc69v5 headless signal checker (one pass)")
    ap.add_argument("--state", default=os.environ.get("STATE_FILE", "state/state.json"))
    ap.add_argument("--settings", default=os.environ.get("SETTINGS_FILE",
                                                         os.path.join(here, "settings.toml")))
    ap.add_argument("--dry-run", action="store_true", help="log signals, send nothing")
    ap.add_argument("--check-settings", action="store_true",
                    help="validate settings.toml, print it and exit")
    args = ap.parse_args()

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-7s %(message)s",
                        datefmt="%H:%M:%S")
    logging.getLogger("vc69v5").setLevel(logging.INFO)
    logging.getLogger("vc69v5.headless").setLevel(logging.INFO)

    tg = {"token": os.environ.get("TG_TOKEN", "").strip(), "chat": os.environ.get("TG_CHAT", "").strip(),
          "proxy": "", "tv_user": os.environ.get("TV_USER", ""), "tv_pass": os.environ.get("TV_PASS", "")}
    try:
        settings = load_settings(args.settings)
    except SettingsError as e:
        log.error("SETTINGS ERROR: %s", e)
        if not args.dry_run and not args.check_settings and tg["token"] and tg["chat"]:
            asyncio.run(tg_send(tg["token"], tg["chat"],
                                f"⚠️ VC69V5: settings.toml error - the bot did not run.\n{e}", False))
        sys.exit(2)

    log.info("settings OK (%s) | telegram=%s | tradingview=%s",
             os.path.basename(args.settings),
             "on" if tg["token"] and tg["chat"] and not args.dry_run else "OFF",
             "on" if settings["tv_enabled"] else "off")
    for line in settings_text(settings).splitlines():
        log.info("  %s", line)
    if args.check_settings:
        return

    # fail fast on blocked hosts instead of waiting minutes (GitHub runners are in the US)
    app.REQUEST_TIMEOUT_MS = 20000
    app.LOAD_RETRIES = 1

    code = {"v": 0}

    def watchdog():
        log.error("WATCHDOG: the run exceeded %d minutes - stopping (progress saved so far is kept)",
                  settings["runtime"]["max_run_minutes"] + 1)
        logging.shutdown()
        os._exit(3)

    wd = threading.Timer((settings["runtime"]["max_run_minutes"] + 1) * 60, watchdog)
    wd.daemon = True
    wd.start()

    eng = app.Engine(ui=lambda kind, payload: None)
    try:
        eng.submit(one_pass(eng, settings, args.state, args.dry_run, tg)).result()
    except SettingsError as e:
        log.error("SETTINGS ERROR: %s", e)
        code["v"] = 2
    except KeyboardInterrupt:
        log.warning("interrupted")
        code["v"] = 130
    except Exception:  # noqa: BLE001
        log.exception("run failed")
        code["v"] = 1
    finally:
        try:
            eng.submit(eng.shutdown()).result(timeout=20)
        except Exception:  # noqa: BLE001
            pass
    wd.cancel()
    logging.shutdown()
    sys.stdout.flush()
    os._exit(code["v"])    # do not wait for background download threads


if __name__ == "__main__":
    main()
