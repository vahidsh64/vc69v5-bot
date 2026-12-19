#!/usr/bin/env python3
"""
vc69v5 headless runner - one check per invocation, made for GitHub Actions.
Runs the LATEST Windows program (vc69v5_app.py) without a window.

Two PROFILES (settings.toml, [profile.fast] and [profile.slow]):
  fast  chart 3m/15m/30m on LTF 1m           every run (every 15 minutes)
  slow  chart 60m/120m/180m on LTF 3m and 5m  once per 4 hours (Tehran 00:00, 04:00, ...)
        - candles of the lower timeframe are downloaded NATIVELY (3m / 5m), not built
          from 1m, so the download and the calculation stay light
        - the run of that slot REPLACES the fast run; the next fast run automatically
          catches up the bars that closed meanwhile (state file + max_lookback_min)

Every run:
  1. reads settings.toml and decides which profile is due
  2. first run only: sends a Telegram TEST message (connection check)
  3. downloads the recent candles of every source (ccxt + TradingView/CFD)
  4. evaluates EVERY chart bar closed since the previous run of that profile
  5. sends every new signal to Telegram in the live format of the Windows program
  6. appends the signal ledger (data/signals_*.csv) and the reference prices
     (data/prices_*.csv) - see vc69v5_app.py, "SIGNAL LEDGER"

Secrets (GitHub -> Settings -> Secrets and variables -> Actions):
  TG_TOKEN / TG_CHAT      Telegram bot token and chat id
  TV_USER / TV_PASS       optional TradingView login (fewer rate limits)

Local tests:
  python vc69v5_headless.py --check-settings          validate settings.toml and print it
  python vc69v5_headless.py --dry-run                 run once, send nothing
  python vc69v5_headless.py --dry-run --profile slow  force a profile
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
HOUR_MS = 3600 * 1000
TEHRAN_OFFSET_MS = 3 * HOUR_MS + 30 * 60 * 1000
STATE_VERSION = 1
MAX_SLOT_ATTEMPTS = 2

DEFAULTS = {
    "telegram": {"test_message_id": 1},
    "tradingview": {"enabled": True},
    "exchanges": {"exclude": []},
    "assets": {"list": list(app.ASSETS)},
    "markets": {"spot": True, "futures": True, "cfd": True, "tv_spot": True, "tv_perp": True},
    "signal": {
        "source": "close",
        "different": 5,
        "min_volume": 69,
        "volume_sma_length": 20,
        "min_exchanges": 2,
        "min_weight": 10,
        "show_global_signals": False,
    },
    "runtime": {"first_run_tehran": "", "exchange_load_seconds": 150},
    "ledger": {"enabled": True, "record_prices": True, "retention_days": 45,
               "reverse_research": True},
    "trade": {"min_profit_pct": 1.0, "max_dd_pct": -10.0, "trade_bars": 1000},
}
PROFILE_KEYS = {
    "enabled": True,
    "chart_timeframes": ["3m", "15m", "30m"],
    "lower_timeframes": ["1m"],
    "every_hours": 0,
    "first_window_min": 15,
    "max_lookback_min": 360,
    "max_run_minutes": 12,
    "backfill_seconds": 150,
    "tv_seconds": 300,
    "min_exchanges": None,
    "min_weight": None,
}
EXTRA_KEYS = {"enabled", "name", "run", "chart_timeframes", "lower_timeframes", "min_volume",
              "different", "volume_sma_length", "source", "min_exchanges", "min_weight", "assets"}
BUILTIN_PROFILES = {
    "fast": {},
    "slow": {"chart_timeframes": ["60m", "120m", "180m"], "lower_timeframes": ["3m", "5m"],
             "every_hours": 4, "first_window_min": 240, "max_lookback_min": 1500,
             "max_run_minutes": 28, "backfill_seconds": 300, "tv_seconds": 420},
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


def _tf_list(v, where):
    if not isinstance(v, list) or not v or not all(isinstance(t, str) for t in v):
        raise SettingsError(f'{where}: use a list like ["3m", "15m"]')
    return [t.strip() for t in v]


def load_settings(path):
    try:
        with open(path, "rb") as f:
            raw = tomllib.load(f)
    except FileNotFoundError:
        raise SettingsError(f"settings file not found: {path}")
    except tomllib.TOMLDecodeError as e:
        raise SettingsError(f"settings.toml has a syntax error: {e}")
    unknown = set(raw) - set(DEFAULTS) - {"profile", "rule", "extra"}
    if unknown:
        raise SettingsError(f"unknown section(s) {sorted(unknown)} - allowed: "
                            f"{', '.join(f'[{k}]' for k in [*DEFAULTS, 'profile.NAME', '[rule]', '[extra]'])}")

    test_id = _table(raw, "telegram")["test_message_id"]
    if isinstance(test_id, bool) or not isinstance(test_id, int):
        raise SettingsError("[telegram].test_message_id must be a whole number")

    rt = _table(raw, "runtime")
    rt["exchange_load_seconds"] = _num(rt["exchange_load_seconds"],
                                       "[runtime].exchange_load_seconds", 1, 100000, as_int=True)
    if not isinstance(rt["first_run_tehran"], str):
        raise SettingsError('[runtime].first_run_tehran must be a text like "2026-11-08 13:30"')

    lg = _table(raw, "ledger")
    ledger = {"enabled": _bool(lg["enabled"], "[ledger].enabled"),
              "record_prices": _bool(lg["record_prices"], "[ledger].record_prices"),
              "retention_days": _num(lg["retention_days"], "[ledger].retention_days", 1, 3650, as_int=True),
              "reverse_research": _bool(lg["reverse_research"], "[ledger].reverse_research")}
    if ledger["reverse_research"] and not (ledger["enabled"] and ledger["record_prices"]):
        raise SettingsError("[ledger].reverse_research needs enabled = true and record_prices = true")
    tr = _table(raw, "trade")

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

    mk = {k: _bool(v, f"[markets].{k}") for k, v in _table(raw, "markets").items()}

    sg = _table(raw, "signal")
    if sg["source"] not in app.SOURCES:
        raise SettingsError(f"[signal].source: choose from {', '.join(app.SOURCES)}")
    base = app.Params(
        chart_tfs=("3m",), lower_tf="1m", source=sg["source"],
        different=_num(sg["different"], "[signal].different", 1, 100, as_int=True),
        min_vol=_num(sg["min_volume"], "[signal].min_volume", 55, 100, as_int=True),
        vol_sma_len=_num(sg["volume_sma_length"], "[signal].volume_sma_length", 1, 200, as_int=True),
        min_confirm=_num(sg["min_weight"], "[signal].min_weight", 0, 100) / 100.0,
        min_exchange_count=_num(sg["min_exchanges"], "[signal].min_exchanges", 1, 100, as_int=True),
        show_global=_bool(sg["show_global_signals"], "[signal].show_global_signals"),
        use_spot=mk["spot"], use_futures=mk["futures"],
        use_cfd=mk["cfd"] and tv_enabled, use_tv_spot=mk["tv_spot"] and tv_enabled,
        use_tv_perp=mk["tv_perp"] and tv_enabled,
        min_profit_pct=_num(tr["min_profit_pct"], "[trade].min_profit_pct", 0.01, 1000),
        max_dd_pct=_num(tr["max_dd_pct"], "[trade].max_dd_pct", -99.9, -0.01),
        trade_bars=_num(tr["trade_bars"], "[trade].trade_bars", 1, 100000, as_int=True),
        exchanges=labels, live_assets=tuple(assets))

    # [[rule]]: own min_exchanges / min_weight for a group of chart timeframes
    rule_map = {}      # chart timeframe in minutes -> (min_exchanges | None, min_weight | None)
    raw_rules = raw.get("rule", [])
    if not isinstance(raw_rules, list):
        raise SettingsError("use [[rule]] sections (double brackets)")
    for i, r in enumerate(raw_rules, 1):
        where = f"[[rule]] #{i}"
        if not isinstance(r, dict):
            raise SettingsError(f"{where} must be a table")
        bad = set(r) - {"timeframes", "min_exchanges", "min_weight"}
        if bad:
            raise SettingsError(f"{where}: unknown setting(s) {sorted(bad)} - allowed: "
                                "timeframes, min_exchanges, min_weight")
        tfs_r = _tf_list(r.get("timeframes"), f"{where}.timeframes")
        me_r = _num(r["min_exchanges"], f"{where}.min_exchanges", 1, 100, as_int=True) \
            if "min_exchanges" in r else None
        mw_r = _num(r["min_weight"], f"{where}.min_weight", 0, 100) / 100.0 \
            if "min_weight" in r else None
        if me_r is None and mw_r is None:
            raise SettingsError(f"{where}: set min_exchanges and/or min_weight")
        for tf_ in tfs_r:
            try:
                m_ = app.parse_tf_minutes(tf_)
            except ValueError as e:
                raise SettingsError(f"{where}: {e}")
            if m_ in rule_map:
                raise SettingsError(f"{where}: timeframe {tf_} is listed in more than one [[rule]]")
            rule_map[m_] = (me_r, mw_r)

    raw_prof = raw.get("profile", {})
    if not isinstance(raw_prof, dict):
        raise SettingsError("[profile.NAME] sections expected")
    names = list(dict.fromkeys([*BUILTIN_PROFILES, *raw_prof]))
    profiles = {}
    for name in names:
        t = raw_prof.get(name, {})
        if not isinstance(t, dict):
            raise SettingsError(f"[profile.{name}] must be a table")
        unknown = set(t) - set(PROFILE_KEYS)
        if unknown:
            raise SettingsError(f"[profile.{name}]: unknown setting(s) {sorted(unknown)} - "
                                f"allowed: {', '.join(sorted(PROFILE_KEYS))}")
        m = {**PROFILE_KEYS, **BUILTIN_PROFILES.get(name, {}), **t}
        where = f"[profile.{name}]"
        pr = {
            "name": name,
            "enabled": _bool(m["enabled"], f"{where}.enabled"),
            "chart_tfs": tuple(_tf_list(m["chart_timeframes"], f"{where}.chart_timeframes")),
            "ltfs": tuple(_tf_list(m["lower_timeframes"], f"{where}.lower_timeframes")),
            "every_hours": _num(m["every_hours"], f"{where}.every_hours", 0, 24, as_int=True),
        }
        for k in ("first_window_min", "max_lookback_min", "max_run_minutes",
                  "backfill_seconds", "tv_seconds"):
            pr[k] = _num(m[k], f"{where}.{k}", 1, 100000, as_int=True)
        me = base.min_exchange_count if m["min_exchanges"] is None else \
            _num(m["min_exchanges"], f"{where}.min_exchanges", 1, 100, as_int=True)
        mw = base.min_confirm if m["min_weight"] is None else \
            _num(m["min_weight"], f"{where}.min_weight", 0, 100) / 100.0
        pr["params"] = {}
        for ltf in pr["ltfs"]:
            p = dataclasses.replace(base, chart_tfs=pr["chart_tfs"], lower_tf=ltf,
                                    min_exchange_count=me, min_confirm=mw)
            try:
                p.validate()
            except ValueError as e:
                raise SettingsError(f"{where} (LTF {ltf}): {e}")
            pr["params"][ltf] = p
        pr["eff"] = {}
        for tf_ in pr["chart_tfs"]:
            r_me, r_mw = rule_map.get(app.parse_tf_minutes(tf_), (None, None))
            pr["eff"][tf_] = (r_me if r_me is not None else me, r_mw if r_mw is not None else mw)
        if pr["enabled"]:
            profiles[name] = pr
    if not profiles:
        raise SettingsError("no enabled [profile.*] section")
    for pr in profiles.values():
        pr["extras"] = []

    # [[extra]]: additional signal sets with their OWN indicator inputs and rule. They are
    # executed by the profile named in "run" (its schedule and its downloaded candles).
    raw_extra = raw.get("extra", [])
    if not isinstance(raw_extra, list):
        raise SettingsError("use [[extra]] sections (double brackets)")
    seen_names = set()
    for i, t in enumerate(raw_extra, 1):
        where = f"[[extra]] #{i}"
        if not isinstance(t, dict):
            raise SettingsError(f"{where} must be a table")
        bad = set(t) - EXTRA_KEYS
        if bad:
            raise SettingsError(f"{where}: unknown setting(s) {sorted(bad)} - allowed: "
                                f"{', '.join(sorted(EXTRA_KEYS))}")
        if not _bool(t.get("enabled", True), f"{where}.enabled"):
            continue
        name = t.get("name")
        if not isinstance(name, str) or not name or not all(c.isalnum() or c in "-_" for c in name):
            raise SettingsError(f"{where}.name: use letters, digits, - or _ (for example mid8)")
        if name in seen_names or name in BUILTIN_PROFILES:
            raise SettingsError(f"{where}.name: '{name}' is used twice (or is a profile name)")
        seen_names.add(name)
        where = f"[[extra]] {name}"
        run = t.get("run")
        if run not in profiles:
            raise SettingsError(f"{where}.run: must be an enabled profile ({', '.join(profiles)})")
        e_tfs = tuple(_tf_list(t.get("chart_timeframes"), f"{where}.chart_timeframes"))
        e_ltfs = tuple(_tf_list(t.get("lower_timeframes"), f"{where}.lower_timeframes"))
        missing = [x for x in e_ltfs if x not in profiles[run]["ltfs"]]
        if missing:
            raise SettingsError(f"{where}.lower_timeframes: {missing} is not a lower timeframe of "
                                f"profile '{run}' ({', '.join(profiles[run]['ltfs'])})")
        e_assets = [str(a).upper() for a in t.get("assets", assets)]
        bad = [a for a in e_assets if a not in assets]
        if bad:
            raise SettingsError(f"{where}.assets: {bad} are not in [assets].list")
        if t.get("source", base.source) not in app.SOURCES:
            raise SettingsError(f"{where}.source: choose from {', '.join(app.SOURCES)}")
        me_e = _num(t["min_exchanges"], f"{where}.min_exchanges", 1, 100, as_int=True) \
            if "min_exchanges" in t else base.min_exchange_count
        mw_e = _num(t["min_weight"], f"{where}.min_weight", 0, 100) / 100.0 \
            if "min_weight" in t else base.min_confirm
        ex = {"name": name, "run": run, "tfs": e_tfs, "ltfs": e_ltfs, "assets": e_assets, "params": {}}
        for ltf in e_ltfs:
            pe = dataclasses.replace(
                base, chart_tfs=e_tfs, lower_tf=ltf, source=t.get("source", base.source),
                different=_num(t["different"], f"{where}.different", 1, 100, as_int=True)
                if "different" in t else base.different,
                min_vol=_num(t["min_volume"], f"{where}.min_volume", 55, 100, as_int=True)
                if "min_volume" in t else base.min_vol,
                vol_sma_len=_num(t["volume_sma_length"], f"{where}.volume_sma_length", 1, 200, as_int=True)
                if "volume_sma_length" in t else base.vol_sma_len,
                min_exchange_count=me_e, min_confirm=mw_e, live_assets=tuple(e_assets))
            try:
                pe.validate()
            except ValueError as err:
                raise SettingsError(f"{where} (LTF {ltf}): {err}")
            ex["params"][ltf] = pe
        profiles[run]["extras"].append(ex)
    if not tv_enabled and (mk["cfd"] or mk["tv_spot"] or mk["tv_perp"]):
        log.info("[tradingview] is off - CFD / TV-spot / TV-perp markets are not used")
    return {"telegram": {"test_message_id": test_id}, "runtime": rt, "tv_enabled": tv_enabled,
            "assets": assets, "profiles": profiles, "ledger": ledger, "base": base}


def settings_text(s):
    b = s["base"]
    mk = [n for n, on in (("spot", b.use_spot), ("futures", b.use_futures), ("CFD", b.use_cfd),
                          ("TV-spot", b.use_tv_spot), ("TV-perp", b.use_tv_perp)) if on]
    lines = [f"Coins: {', '.join(s['assets'])}",
             "Rule: one market with enough confirming exchanges holding enough of its volume "
             "(exchanges / weight per chart timeframe below)",
             f"Markets: {', '.join(mk)} | exchanges: {len(b.exchanges)}"]
    for name, pr in s["profiles"].items():
        when = "every run (15 min)" if pr["every_hours"] == 0 else f"every {pr['every_hours']}h (Tehran)"
        lines.append(f"Profile {name}: charts {','.join(pr['chart_tfs'])} x LTF "
                     f"{','.join(pr['ltfs'])} | {when}")
        groups = {}
        for tf_, (me_, mw_) in pr["eff"].items():
            groups.setdefault((me_, round(mw_ * 100)), []).append(tf_)
        for (me_, mw_), tfs_ in groups.items():
            lines.append(f"   {','.join(tfs_)}: >= {me_} exchanges holding >= {mw_}%")
        for ex in pr["extras"]:
            pe = next(iter(ex["params"].values()))
            lines.append(f"   + set {ex['name']}: charts {','.join(ex['tfs'])} x LTF {','.join(ex['ltfs'])} | "
                         f"Min Volume {pe.min_vol}, >= {pe.min_exchange_count} exchanges holding "
                         f">= {round(pe.min_confirm * 100)}%")
    return "\n".join(lines)


# =====================================================================
# profile schedule
# =====================================================================
def slot_start(now_ms, hours):
    """Start (UTC ms) of the `hours`-long slot that contains now, aligned to Tehran midnight."""
    span = hours * HOUR_MS
    return (now_ms + TEHRAN_OFFSET_MS) // span * span - TEHRAN_OFFSET_MS


def pick_profile(now_ms, state, settings, forced="auto"):
    """Which profile this run executes. A slow profile is due when its slot has not been
    completed yet (at most MAX_SLOT_ATTEMPTS tries per slot); otherwise the fast one runs.
    The very first run ever is always a fast run."""
    profiles = settings["profiles"]
    if forced and forced != "auto":
        if forced not in profiles:
            raise SettingsError(f"--profile {forced}: not an enabled profile ({', '.join(profiles)})")
        return forced
    if state.get("first_done"):
        for name, pr in profiles.items():
            if pr["every_hours"] <= 0:
                continue
            slot = slot_start(now_ms, pr["every_hours"])
            if state["profile_slot"].get(name) != slot and \
                    state["profile_attempts"].get(f"{name}|{slot}", 0) < MAX_SLOT_ATTEMPTS:
                return name
    for name, pr in profiles.items():
        if pr["every_hours"] <= 0:
            return name
    return next(iter(profiles))


def state_key(asset, tf, ltf, suffix=""):
    """Profile signals keep their old keys; extra signal sets add |name."""
    if suffix:
        return f"{asset}|{tf}|{ltf}{suffix}"
    return f"{asset}|{tf}" if ltf == "1m" else f"{asset}|{tf}|{ltf}"


# =====================================================================
# state
# =====================================================================
def _fresh_state():
    return {"v": STATE_VERSION, "last_bar": {}, "first_done": False, "last_run_utc": None,
            "test_id": None, "profile_slot": {}, "profile_attempts": {},
            "rev_pending": []}


def load_state(path):
    try:
        with open(path, encoding="utf-8") as f:
            st = json.load(f)
        if isinstance(st, dict) and st.get("v") == STATE_VERSION \
                and isinstance(st.get("last_bar"), dict):
            for k, v in _fresh_state().items():
                st.setdefault(k, v)
            return st
        log.warning("state file has an unknown format - starting fresh")
    except FileNotFoundError:
        log.info("no state file yet - first run")
    except Exception as e:  # noqa: BLE001
        log.warning("cannot read state (%s) - starting fresh", e)
    return _fresh_state()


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
    the rest is skipped at once."""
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
                if sum(1 for s in chunk if len(s.ts)) == 0:
                    log.warning("TradingView returned NO data (the server is probably blocked "
                                "by TradingView) - all TradingView / CFD feeds are skipped this run")
                    return


def fmt_price(x):
    """Readable price for any coin: BTC 98765.43, TRX 0.2845, PEPE 0.0000045."""
    if x >= 100:
        return f"{x:.2f}"
    if x >= 1:
        return f"{x:.4f}"
    return f"{x:.8f}".rstrip("0").rstrip(".") or "0"


def candle_close(lst, C_ms, B):
    """Close of the chart candle that closed at B, from the price reference of the coin
    (the same reference as the ledger and the reverse research). None when unavailable."""
    t_open = B - C_ms
    for s in app.price_reference_order(lst):
        ts, _o, _h, _l, c = app.chart_ohlc(s, C_ms, B)
        if ts and ts[-1] == t_open:
            return c[-1]
    return None


def add_price_line(text, price):
    """Insert 'Price: ...' right after the 'Weight:' line (before the time line)."""
    if price is None:
        return text
    lines = text.split("\n")
    at = next((i + 1 for i, ln in enumerate(lines) if ln.startswith("Weight:")), max(len(lines) - 1, 1))
    lines.insert(at, f"Price: {fmt_price(price)}")
    return "\n".join(lines)


def probe_text(res_buy, res_sell):
    parts = []
    for side, info in (("BUY", res_buy), ("SELL", res_sell)):
        parts.append(f"{side} {app.counts_line(info) if info else '-'}")
    return " | ".join(parts)


# =====================================================================
# one lower-timeframe pass of a profile
# =====================================================================
async def run_ltf(eng, settings, prof, ltf, p, state, state_path, now_ms, deadline, dry, tg):
    """Download + evaluate, for ONE lower timeframe, the profile's own signals and every
    extra signal set ([[extra]]) that runs on it. Returns (bars, signals, complete)."""
    assets = settings["assets"]
    L_min = app.parse_tf_minutes(ltf)
    L_ms = L_min * MINUTE_MS

    # evaluation groups: the profile itself + the extra sets
    groups = [{"name": prof["name"], "p": p, "assets": assets, "origin": "gh", "suffix": "",
               "tag": None, "rule": (lambda tf: prof["eff"][tf])}]
    for ex in prof["extras"]:
        if ltf in ex["params"]:
            pe = ex["params"][ltf]
            groups.append({"name": ex["name"], "p": pe, "assets": ex["assets"],
                           "origin": "gh-" + ex["name"], "suffix": "|" + ex["name"], "tag": ex["name"],
                           "rule": (lambda me, mw: (lambda tf: (me, mw)))(pe.min_exchange_count, pe.min_confirm)})
    union_assets = [a for a in assets if any(a in g["assets"] for g in groups)]
    c_max = max(app.parse_tf_minutes(t) for g in groups for t in g["p"].chart_tfs)
    sma_max = max(g["p"].vol_sma_len for g in groups)

    def first_last(g, a, tf):
        C = app.parse_tf_minutes(tf) * MINUTE_MS
        last = state["last_bar"].get(state_key(a, tf, ltf, g["suffix"]))
        if last is None:                         # first run: only a short window
            last = (now_ms - prof["first_window_min"] * MINUTE_MS) // C * C
        cap = (now_ms - prof["max_lookback_min"] * MINUTE_MS) // C * C
        return max(int(last), cap)               # a stale state never floods Telegram

    oldest_last = min(first_last(g, a, tf) for g in groups for a in g["assets"] for tf in g["p"].chart_tfs)
    needed_min = (sma_max + 1) * c_max + L_min + 5 \
        + max(0, (now_ms - oldest_last) // MINUTE_MS)

    series_by = eng.build_sources(union_assets, p)
    all_series = [s for lst in series_by.values() for s in lst]
    if not all_series:
        log.error("LTF %s: no sources found - skipped", ltf)
        return 0, 0, False
    ccxt_series = [s for s in all_series if s.label.endswith(("-S", "-F"))]
    tv_series = [s for s in all_series if s not in ccxt_series]
    cfd_series = [s for s in tv_series if s.label.endswith(app.TV_CFD_SUFFIX)]
    crypto_tv = [s for s in tv_series if s not in cfd_series]

    sem = asyncio.Semaphore(app.MAX_CONCURRENCY)
    log.info("LTF %s: downloading ~%d min of candles for %d ccxt sources (%s)...", ltf, needed_min,
             len(ccxt_series), " + ".join(g["name"] for g in groups))
    await timed(asyncio.gather(*[app.backfill(eng.exchanges[s.ex_label], s, needed_min, sem)
                                 for s in ccxt_series if s.ex_label in eng.exchanges]),
                prof["backfill_seconds"], f"LTF {ltf} ccxt candle download")

    if tv_series:
        n_crypto = min(app.TV_MAX_BARS, max(500, -(-needed_min // L_min) + 80))
        # XAU CFD needs the pre-weekend bars right after the weekly closure
        xau_break = any(app.xau_weekend_closed(now_ms - k * 30 * MINUTE_MS)[0]
                        for k in range(0, (needed_min + 60) // 30 + 2))
        n_cfd = {s.label + "|" + s.symbol: (app.TV_MAX_BARS if (xau_break and s.symbol == app.TV_SYMBOLS["XAU"])
                                            else min(app.TV_MAX_BARS, max(1500, n_crypto)))
                 for s in cfd_series}
        log.info("LTF %s: downloading TradingView feeds: %d crypto + %d CFD sources (budget %ds)...",
                 ltf, len(crypto_tv), len(cfd_series), prof["tv_seconds"])
        await fill_tv(eng, p, crypto_tv, cfd_series, n_crypto, n_cfd, prof["tv_seconds"])
        for lst in series_by.values():
            try:
                app.rescale_tv(lst)
            except Exception as e:  # noqa: BLE001
                log.warning("rescale_tv failed: %s", e)

    reverse_on = settings["ledger"]["enabled"] and settings["ledger"]["reverse_research"]
    total_bars = total_signals = 0
    complete = True
    for g in groups:
        gp = g["p"]
        p_probe = dataclasses.replace(gp, min_exchange_count=1, min_confirm=0.0)
        label = f" [{g['tag']}]" if g["tag"] else ""
        for a in g["assets"]:
            lst = series_by.get(a, [])
            if time.time() > deadline:
                log.warning("%s (LTF %s)%s: run time limit reached - skipped, picked up next run", a, ltf, label)
                complete = False
                continue
            if not lst:
                log.warning("%s (LTF %s)%s: no sources - skipped", a, ltf, label)
                complete = False
                continue
            coin_map = {s.label: s.coin for s in lst}
            for tf in gp.chart_tfs:
                C_ms = app.parse_tf_minutes(tf) * MINUTE_MS
                b_now = now_ms // C_ms * C_ms        # close time of the newest closed bar
                last = first_last(g, a, tf)
                n_bars = n_sig = 0
                me_tf, mw_tf = g["rule"](tf)
                p_tf = dataclasses.replace(gp, min_exchange_count=me_tf, min_confirm=mw_tf)
                for B in range(last + C_ms, b_now + 1, C_ms):
                    xau_closed = a == "XAU" and app.xau_weekend_closed(B)[0]
                    per_ex = []
                    for s in lst:
                        if xau_closed and s.label.endswith(app.TV_CFD_SUFFIX):
                            continue                 # gold CFD session closed (weekend)
                        h = app.source_hist(s, B, C_ms, L_ms, gp)
                        if h is not None:
                            per_ex.append((s.label, h))
                    if not per_ex:
                        continue
                    res = app.combine(per_ex, p_tf, a, tf, coin_map)
                    n_bars += 1
                    pr_ = app.combine(per_ex, p_probe, a, tf, coin_map)
                    log.info("%s %s/%s%s bar %s | %d sources | need %d ex & %d%% | %s", a, tf, ltf, label,
                             app.fmt_time(B - C_ms), res["used"], me_tf, round(mw_tf * 100),
                             probe_text(pr_["buy"], pr_["sell"]))
                    for side, info in app.signals_from(res):
                        text = app.format_signal(side, a, tf, ltf, B, info)
                        try:
                            text = add_price_line(text, candle_close(lst, C_ms, B))
                        except Exception as e:  # noqa: BLE001
                            log.warning("price line skipped: %s", e)
                        if g["tag"]:             # extra set: its name and its own Min Volume
                            text += f"\nSet: {g['tag']} | Min Volume {gp.min_vol}"
                        log.info("SIGNAL\n%s", text)
                        if await tg_send(tg["token"], tg["chat"], text, dry, tg["proxy"]):
                            n_sig += 1
                        else:
                            log.error("Telegram delivery FAILED for the signal above")
                        if reverse_on and side in ("BUY", "SELL"):
                            state["rev_pending"].append({"coin": a, "tf": tf, "ltf": ltf, "side": side,
                                                         "B": B, "C": C_ms, "origin": g["origin"]})
                    app.ledger_record(per_ex, gp, a, tf, B, C_ms, res, lst, g["origin"])
                log.info("CHECKED %s %s/%s%s: %d closed bar(s), %d signal(s)", a, tf, ltf, label, n_bars, n_sig)
                total_bars += n_bars
                total_signals += n_sig
                state["last_bar"][state_key(a, tf, ltf, g["suffix"])] = b_now
                save_state(state_path, state)        # progress is kept even if a later coin fails
    return total_bars, total_signals, complete


# =====================================================================
# one pass
# =====================================================================
async def one_pass(eng, settings, prof_name, state_path, dry, tg):
    t0 = time.time()
    rt = settings["runtime"]
    prof = settings["profiles"][prof_name]
    deadline = t0 + prof["max_run_minutes"] * 60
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
    first_ever = not state.get("first_done")
    await maybe_send_test(settings, state, tg, dry)

    # slow profiles: the very first run starts them at the NEXT slot, and every try is counted
    for name, pr in settings["profiles"].items():
        if pr["every_hours"] > 0:
            slot = slot_start(now_ms, pr["every_hours"])
            if first_ever:
                state["profile_slot"].setdefault(name, slot)
            if name == prof_name:
                key = f"{name}|{slot}"
                state["profile_attempts"][key] = state["profile_attempts"].get(key, 0) + 1
            state["profile_attempts"] = {k: v for k, v in state["profile_attempts"].items()
                                         if int(k.split("|")[1]) >= slot - 3 * pr["every_hours"] * HOUR_MS}
    save_state(state_path, state)

    log.info("=== PROFILE %s: charts %s x LTF %s | coins %s | extra sets: %s ===", prof_name,
             ",".join(prof["chart_tfs"]), ",".join(prof["ltfs"]), ",".join(settings["assets"]),
             ",".join(e["name"] for e in prof["extras"]) or "none")
    base = settings["base"]
    await timed(eng.ensure_exchanges(base.exchanges, ""), rt["exchange_load_seconds"], "Loading exchanges")
    log.info("%d ccxt exchange(s) ready: %s", len(eng.exchanges), ", ".join(sorted(eng.exchanges)))
    pruned = app.ledger_prune(settings["ledger"]["retention_days"]) if settings["ledger"]["enabled"] else 0
    if pruned:
        log.info("ledger: %d file(s) older than %d days removed", pruned, settings["ledger"]["retention_days"])

    total_bars = total_signals = 0
    all_complete = True
    for ltf, p in prof["params"].items():
        p.tg_token, p.tg_chat, p.proxy = tg["token"], tg["chat"], tg["proxy"]
        p.tv_user, p.tv_pass = tg["tv_user"], tg["tv_pass"]
        if time.time() > deadline:
            log.warning("run time limit reached before LTF %s - picked up next run", ltf)
            all_complete = False
            continue
        bars, sigs, complete = await run_ltf(eng, settings, prof, ltf, p, state, state_path,
                                             now_ms, deadline, dry, tg)
        total_bars += bars
        total_signals += sigs
        all_complete = all_complete and complete

    if settings["ledger"]["enabled"] and settings["ledger"]["reverse_research"]:
        state["rev_pending"], new_rows = app.reverse_process_pending(
            state.get("rev_pending", []), int(time.time() * 1000))
        n_upd = app.reverse_update(base, int(time.time() * 1000))
        log.info("reverse research: %d new reverse position(s), %d row(s) updated, %d signal(s) "
                 "waiting for their next candle", len(new_rows), n_upd, len(state["rev_pending"]))
    if prof["every_hours"] > 0 and all_complete:
        state["profile_slot"][prof_name] = slot_start(now_ms, prof["every_hours"])
        log.info("profile %s: this slot is complete", prof_name)
    elif prof["every_hours"] > 0:
        log.warning("profile %s: slot NOT complete - it is tried again on the next run (max %d tries)",
                    prof_name, MAX_SLOT_ATTEMPTS)
    state["first_done"] = True
    state["last_run_utc"] = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    save_state(state_path, state)
    log.info("DONE in %.0fs (profile %s): %d bar(s) evaluated, %d signal(s).", time.time() - t0,
             prof_name, total_bars, total_signals)


# =====================================================================
def main():
    here = os.path.dirname(os.path.abspath(__file__))
    ap = argparse.ArgumentParser(description="vc69v5 headless signal checker (one pass)")
    ap.add_argument("--state", default=os.environ.get("STATE_FILE", "state/state.json"))
    ap.add_argument("--settings", default=os.environ.get("SETTINGS_FILE",
                                                         os.path.join(here, "settings.toml")))
    ap.add_argument("--data-dir", default=os.environ.get("DATA_DIR", "data"),
                    help="folder of the signal / price ledger (default: data)")
    ap.add_argument("--profile", default=os.environ.get("PROFILE", "auto") or "auto",
                    help="auto (schedule) or the name of a profile to force")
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
        now_ms = int(time.time() * 1000)
        prof_name = pick_profile(now_ms, load_state(args.state), settings, args.profile)
    except SettingsError as e:
        log.error("SETTINGS ERROR: %s", e)
        if not args.dry_run and not args.check_settings and tg["token"] and tg["chat"]:
            asyncio.run(tg_send(tg["token"], tg["chat"],
                                f"⚠️ VC69V5: settings.toml error - the bot did not run.\n{e}", False))
        sys.exit(2)

    log.info("settings OK (%s) | telegram=%s | tradingview=%s | profile this run: %s",
             os.path.basename(args.settings),
             "on" if tg["token"] and tg["chat"] and not args.dry_run else "OFF",
             "on" if settings["tv_enabled"] else "off", prof_name)
    for line in settings_text(settings).splitlines():
        log.info("  %s", line)
    if args.check_settings:
        return

    app.LEDGER_ENABLED = settings["ledger"]["enabled"]
    app.LEDGER_PRICES = settings["ledger"]["record_prices"]
    app.LEDGER_DIR = os.path.abspath(args.data_dir)
    # fail fast on blocked hosts instead of waiting minutes (GitHub runners are in the US)
    app.REQUEST_TIMEOUT_MS = 20000
    app.LOAD_RETRIES = 1

    code = {"v": 0}
    limit_min = settings["profiles"][prof_name]["max_run_minutes"]

    def watchdog():
        log.error("WATCHDOG: the run exceeded %d minutes - stopping (progress saved so far is kept)",
                  limit_min + 1)
        logging.shutdown()
        os._exit(3)

    wd = threading.Timer((limit_min + 1) * 60, watchdog)
    wd.daemon = True
    wd.start()

    eng = app.Engine(ui=lambda kind, payload: None)
    try:
        eng.submit(one_pass(eng, settings, prof_name, args.state, args.dry_run, tg)).result()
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
