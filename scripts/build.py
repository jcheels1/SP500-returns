#!/usr/bin/env python3
"""Build data.json for the S&P 500 price-return dashboard.

Sources
- Constituents and weights: State Street SPY daily holdings file (xlsx).
- GICS sector / sub-industry per ticker: Wikipedia "List of S&P 500 companies"
  (fallback: github.com/datasets/s-and-p-500-companies constituents.csv).
- GICS hierarchy (sub-industry -> industry -> industry group -> sector):
  Wikipedia "Global Industry Classification Standard".
- Prices: Yahoo Finance chart API, daily split-adjusted close (not dividend-adjusted),
  so returns are price returns.

Usage: python3 -I build.py --workdir DIR --out data.json [--prev old_data.json]
"""
import argparse, datetime as dt, io, json, re, sys, time, os
from concurrent.futures import ThreadPoolExecutor
from zoneinfo import ZoneInfo

import pandas as pd
import requests
import openpyxl
from dateutil.relativedelta import relativedelta

UA = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36"}
SPY_URL = "https://www.ssga.com/library-content/products/fund-data/etfs/us/holdings-daily-us-en-spy.xlsx"
WIKI_LIST = "https://en.wikipedia.org/wiki/List_of_S%26P_500_companies"
WIKI_GICS = "https://en.wikipedia.org/wiki/Global_Industry_Classification_Standard"
GH_LIST = "https://raw.githubusercontent.com/datasets/s-and-p-500-companies/main/data/constituents.csv"
YAHOO = "https://query{n}.finance.yahoo.com/v8/finance/chart/{sym}?range=5y&interval=1d&includeAdjustedClose=true"
NY = ZoneInfo("America/New_York")


# Wikimedia asks automated clients for a descriptive User-Agent; a generic browser string from a
# shared cloud IP (GitHub Actions) is what gets HTTP 429.
WIKI_UA = {"User-Agent": "SP500-returns-dashboard/1.1 (https://github.com/jcheels1/SP500-returns; scheduled data refresh) python-requests"}
CLASS_CACHE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "classification_cache.json")


def get(url, binary=False, tries=4, headers=None):
    last = None
    hdr = headers or (WIKI_UA if "wikipedia.org" in url else UA)
    for i in range(tries):
        wait = 2 + 3 * i
        try:
            r = requests.get(url, headers=hdr, timeout=45)
            if r.status_code == 200:
                return r.content if binary else r.text
            last = f"HTTP {r.status_code}"
            if r.status_code in (429, 503):
                try:
                    wait = min(max(int(r.headers.get("Retry-After", "")), wait), 120)
                except ValueError:
                    wait = 15 * (i + 1)
        except Exception as e:  # network hiccup
            last = str(e)
        if i < tries - 1:
            time.sleep(wait)
    raise RuntimeError(f"GET failed {url}: {last}")


def load_classification(workdir, prev_path=None):
    """GICS hierarchy and per-ticker classification. Live from Wikipedia when it answers (and the
    cache is refreshed); otherwise the last good copy in classification_cache.json, so a Wikipedia
    outage or rate limit does not stop the refresh. Returns (gics, cls, source_note)."""
    try:
        gics = load_gics(workdir)
        src, cls = load_class(workdir)
        with open(CLASS_CACHE, "w") as f:
            json.dump({"saved_at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
                       "source": src, "gics": gics, "cls": cls}, f, indent=0, sort_keys=True)
        return gics, cls, src
    except Exception as e:
        print(f"WARNING: live classification unavailable ({e}); using cached copy", file=sys.stderr)
    if os.path.exists(CLASS_CACHE):
        c = json.load(open(CLASS_CACHE))
        gics, cls = c["gics"], c["cls"]
        note = f"{c['source']} (cached {c['saved_at'][:10]}; live source unavailable this run)"
    else:
        gics, cls, note = {}, {}, "previous build (live source and cache unavailable)"
    # names added since the cache was saved: keep whatever the previous build had for them
    if prev_path and os.path.exists(prev_path):
        for r in json.load(open(prev_path)).get("rows", []):
            if r["ticker"] not in cls and r.get("sub_industry") not in (None, "Unclassified"):
                cls[r["ticker"]] = {"name": r["name"], "gics_sector": r["sector"], "gics_sub": r["sub_industry"]}
                gics.setdefault(norm(r["sub_industry"]), {k: r[k] for k in ("sector", "industry_group", "industry", "sub_industry")})
    return gics, cls, note


# ---------------- constituents ----------------
def load_spy(workdir):
    path = os.path.join(workdir, "spy_holdings.xlsx")
    with open(path, "wb") as f:
        f.write(get(SPY_URL, binary=True))
    ws = openpyxl.load_workbook(path, read_only=True)["holdings"]
    rows = list(ws.iter_rows(values_only=True))
    asof = None
    for r in rows[:5]:
        if r[0] == "Holdings:":
            asof = dt.datetime.strptime(str(r[1]).replace("As of ", "").strip(), "%d-%b-%Y").date().isoformat()
    hdr = next(i for i, r in enumerate(rows) if r[0] == "Name" and r[1] == "Ticker")
    out = []
    for r in rows[hdr + 1:]:
        name, tic, cusip, sedol, w = r[0], r[1], r[2], r[3], r[4]
        if not name or not tic:
            continue
        tic = str(tic).strip()
        # skip cash, CVRs and other stub lines: real equity tickers are letters with optional .X
        if not re.fullmatch(r"[A-Z]{1,5}(\.[A-Z])?", tic) or sedol in (None, "-"):
            continue
        out.append({"ticker": tic, "spy_name": str(name).strip(), "weight": float(w or 0)})
    if len(out) < 480:
        raise RuntimeError(f"Only {len(out)} SPY holdings parsed; file format may have changed")
    return asof, out


def load_gics(workdir):
    html = get(WIKI_GICS)
    tables = pd.read_html(io.StringIO(html))
    t = next(x for x in tables if "Sub-Industry" in x.columns and "Industry Group" in x.columns)
    # Build the hierarchy from the 8-digit sub-industry code (2 = sector, 4 = group, 6 = industry),
    # taking the most common label per code, so a misaligned table row cannot mislabel a level.
    from collections import Counter, defaultdict
    names = {2: defaultdict(Counter), 4: defaultdict(Counter), 6: defaultdict(Counter)}
    subs = []
    for _, r in t.iterrows():
        try:
            code = str(int(float(r["Sub-Industry"])))
        except Exception:
            continue
        if len(code) != 8:
            continue
        subs.append((code, str(r["Sub-Industry.1"]).strip()))
        for n, col in ((2, "Sector"), (4, "Industry Group"), (6, "Industry")):
            try:
                c = str(int(float(r[col])))
            except Exception:
                continue
            if c == code[:n]:
                names[n][c][str(r[col + ".1"]).strip()] += 1
    lab = {n: {c: cnt.most_common(1)[0][0] for c, cnt in names[n].items()} for n in names}
    m = {}
    for code, sub in subs:
        m[norm(sub)] = {"sector": lab[2].get(code[:2], "Unclassified"),
                        "industry_group": lab[4].get(code[:4], "Unclassified"),
                        "industry": lab[6].get(code[:6], "Unclassified"), "sub_industry": sub}
    if len(m) < 150:
        raise RuntimeError(f"GICS table parse looks wrong: {len(m)} sub-industries")
    return m


def load_class(workdir):
    try:
        html = get(WIKI_LIST)
        t = pd.read_html(io.StringIO(html))[0]
        src = "Wikipedia"
    except Exception:
        t = pd.read_csv(io.StringIO(get(GH_LIST)))
        src = "datasets/s-and-p-500-companies (GitHub)"
    m = {}
    for _, r in t.iterrows():
        m[str(r["Symbol"]).strip().replace("-", ".")] = {
            "name": str(r["Security"]).strip(),
            "gics_sector": str(r["GICS Sector"]).strip(),
            "gics_sub": str(r["GICS Sub-Industry"]).strip(),
        }
    return src, m


# Manual GICS sub-industry overrides (applied before the hierarchy lookup), for names Joel
# wants grouped differently from the published classification.
SUB_INDUSTRY_OVERRIDES = {
    "ROP": "Application Software",  # Roper: grouped with software at Joel's request (Nov 2026)
    # Health Care: match Bloomberg's GICS industry grouping (Nov 2026)
    "SOLV": "Health Care Supplies",            # Solventum -> Health Care Equipment & Supplies
    "RVTY": "Life Sciences Tools & Services",  # Revvity -> Life Sciences Tools & Services
    "WST": "Life Sciences Tools & Services",   # West Pharmaceutical -> Life Sciences Tools & Services
}


def norm(s):
    return re.sub(r"[^a-z0-9]", "", s.lower().replace("&", "and"))


# ---------------- prices ----------------
NASDAQ = "https://api.nasdaq.com/api/quote/{sym}/historical?assetclass={ac}&fromdate={f}&todate={t}&limit=9999"
NASDAQ_HDR = {**UA, "Accept": "application/json, text/plain, */*", "Origin": "https://www.nasdaq.com",
              "Referer": "https://www.nasdaq.com/"}
ETFS = {"SPY", "RSP"}
HISTORY_START = dt.date(2014, 1, 1)    # enough trading days for a 200-day average on 2014-12-31
BREADTH_START = dt.date(2014, 12, 31)
# Nasdaq's API serves only the last 10 years. Older closes come from history/closes_archive.json.gz:
# seeded from Yahoo Finance (2014-2017) and topped up on every run with Nasdaq closes that are
# about to roll out of Nasdaq's window, so the history stays continuous.
ARCHIVE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "history", "closes_archive.json.gz")
ARCHIVE_KEEP_YEARS = 9   # dates older than this many years are written to the archive
YAHOO_UA = {"User-Agent": "Mozilla/5.0"}  # Yahoo answers 429 to fuller browser strings from cloud IPs
MA_WINDOWS = (20, 50, 100, 200)
OHLC = {}  # full daily bars kept for SPY (price panel on the breadth chart)


def nasdaq_series(tic):
    try:
        return _nasdaq_series(tic)
    except Exception:
        if "." in tic:  # Nasdaq spells some class shares as BF%sl%B
            return _nasdaq_series(tic.replace(".", "%sl%"))
        raise


def _nasdaq_series(tic):
    today = dt.datetime.now(NY).date()
    url = NASDAQ.format(sym=tic, ac="etf" if tic in ETFS else "stocks",
                        f=HISTORY_START.isoformat(), t=today.isoformat())
    last = None
    for i in range(4):
        try:
            r = requests.get(url, headers=NASDAQ_HDR, timeout=30)
            if r.status_code == 200:
                rows = (((r.json().get("data") or {}).get("tradesTable") or {}).get("rows")) or []
                s = {}
                for x in rows:
                    try:
                        d = dt.datetime.strptime(x["date"], "%m/%d/%Y").date()
                        num = lambda v: float(str(v).replace("$", "").replace(",", ""))
                        s[d] = num(x["close"])
                        if tic == "SPY":
                            OHLC.setdefault("SPY", {})[d] = (num(x["open"]), num(x["high"]), num(x["low"]), s[d])
                    except Exception:
                        continue
                if len(s) > 20:
                    return s
                last = "empty"
            else:
                last = f"HTTP {r.status_code}"
        except Exception as e:
            last = str(e)
        time.sleep(1.5 * (i + 1))
    raise RuntimeError(f"nasdaq {tic}: {last}")


def price_series(tic):
    try:
        return nasdaq_series(tic), "nasdaq"
    except Exception as e1:
        try:
            return yahoo_series(tic), "yahoo"
        except Exception as e2:
            raise RuntimeError(f"{e1}; {e2}")


def yahoo_series(tic):
    sym = tic.replace(".", "-")
    last = None
    for i in range(2):
        try:
            r = requests.get(YAHOO.format(n=1 + (i % 2), sym=sym), headers=YAHOO_UA, timeout=30)
            if r.status_code == 200:
                res = r.json()["chart"]["result"][0]
                ts = res.get("timestamp") or []
                closes = res["indicators"]["quote"][0].get("close") or []
                s = {}
                for t, c in zip(ts, closes):
                    if c is None:
                        continue
                    d = dt.datetime.fromtimestamp(t, NY).date()
                    s[d] = float(c)
                return s
            last = f"HTTP {r.status_code}"
            if r.status_code == 404:
                break
        except Exception as e:
            last = str(e)
        time.sleep(1.5 * (i + 1))
    raise RuntimeError(f"{tic}: {last}")


def yahoo_range(tic, start, end, tries=4):
    """Daily bars between two dates from Yahoo: {date: (open, high, low, close)} (split-adjusted)."""
    sym = tic.replace(".", "-")
    p1 = int(dt.datetime.combine(start, dt.time(), dt.timezone.utc).timestamp())
    p2 = int(dt.datetime.combine(end, dt.time(), dt.timezone.utc).timestamp())
    last = None
    for i in range(tries):
        try:
            r = requests.get(f"https://query{1 + i % 2}.finance.yahoo.com/v8/finance/chart/{sym}"
                             f"?period1={p1}&period2={p2}&interval=1d", headers=YAHOO_UA, timeout=30)
            if r.status_code == 200:
                res = r.json()["chart"]["result"][0]
                q = res["indicators"]["quote"][0]
                out = {}
                for j, t in enumerate(res.get("timestamp") or []):
                    c = (q.get("close") or [None])[j]
                    if c is None:
                        continue
                    out[dt.datetime.fromtimestamp(t, NY).date()] = (q["open"][j], q["high"][j], q["low"][j], float(c))
                return out
            last = f"HTTP {r.status_code}"
            if r.status_code == 404:
                return {}
        except Exception as e:
            last = str(e)
        time.sleep(20 if last == "HTTP 429" else 2 * (i + 1))
    raise RuntimeError(f"yahoo {tic}: {last}")


def _overlap_scale(old, s):
    """Median Nasdaq/archive ratio on shared dates and its spread. A constant ratio other than 1
    means a later split or spin-off that one source adjusted for and the other did not; a ratio that
    drifts means the two series are not the same security, so the archive is not used."""
    ov = [d for d in old if d in s and old[d]]
    if len(ov) < 10:
        return None, None
    rat = sorted(s[d] / old[d] for d in ov)
    med = rat[len(rat) // 2]
    return med, (rat[-1] - rat[0]) / med


def merge_archive(series, today):
    """Extend each Nasdaq series back to HISTORY_START from the archive (stored on Nasdaq's price
    basis), seeding it from Yahoo for names it lacks and topping it up with Nasdaq closes about to
    leave Nasdaq's 10-year window. Returns notes for the build log."""
    import gzip
    arch = {"close": {}, "spy_ohlc": {}, "no_history": [], "excluded": {}}
    if os.path.exists(ARCHIVE):
        with gzip.open(ARCHIVE, "rt") as f:
            arch = json.load(f)
    for k, v in (("no_history", []), ("excluded", {}), ("spy_ohlc", {})):
        arch.setdefault(k, v)
    changed, notes = False, {"seeded": [], "scaled": {}, "excluded": {}, "seed_failed": {}}
    window_start = today - relativedelta(years=10)
    keep_before = today - relativedelta(years=ARCHIVE_KEEP_YEARS)
    for t, s in series.items():
        if not s or t in arch["excluded"]:
            continue
        first = min(s)
        old = {dt.date.fromisoformat(k): v for k, v in arch["close"].get(t, {}).items()}
        if not old and t not in arch["no_history"]:
            if first > window_start + dt.timedelta(days=10):
                arch["no_history"].append(t)      # listed inside Nasdaq's window: nothing older
                changed = True
                continue
            try:   # seed from Yahoo, with ~2 months of overlap to line the two sources up
                bars = yahoo_range(t, HISTORY_START, first + dt.timedelta(days=60))
                time.sleep(0.3)
            except Exception as e:
                notes["seed_failed"][t] = str(e)
                continue
            if not bars:
                arch["no_history"].append(t)
                changed = True
                continue
            yv = {d: b[3] for d, b in bars.items()}
            med, spread = _overlap_scale(yv, s)
            if med is None or spread > 0.03:
                arch["excluded"][t] = f"Yahoo and Nasdaq disagree on overlap (spread {spread})"
                notes["excluded"][t] = spread
                changed = True
                continue
            scale = med if abs(med - 1) > 0.002 else 1.0
            if scale != 1.0:
                notes["scaled"][t] = round(scale, 4)
            old = {d: v * scale for d, v in yv.items() if d < first}
            if t == "SPY":
                arch["spy_ohlc"] = {d.isoformat(): [round(x * scale, 4) for x in b] for d, b in bars.items() if d < first and None not in b}
            arch["close"][t] = {d.isoformat(): round(v, 6) for d, v in old.items()}
            notes["seeded"].append(t)
            changed = True
        elif old:
            # archive already on Nasdaq's basis; re-check against the overlap in case Nasdaq has
            # since re-adjusted its history for a new split or spin-off
            med, spread = _overlap_scale(old, s)
            if med is not None and abs(med - 1) > 0.02 and spread < 0.03:
                old = {d: v * med for d, v in old.items()}
                arch["close"][t] = {d.isoformat(): round(v, 6) for d, v in old.items()}
                notes["scaled"][t] = round(med, 4)
                changed = True
        for d, v in old.items():
            if d < first:
                s[d] = v
        # top up with closes about to leave Nasdaq's 10-year window
        cur = arch["close"].setdefault(t, {}) if (old or t in arch["close"]) else None
        if cur is not None:
            new = {d.isoformat(): round(v, 6) for d, v in s.items() if first <= d < keep_before and d.isoformat() not in cur}
            if new:
                cur.update(new)
                changed = True
    spy_now = OHLC.get("SPY", {})
    for d, b in spy_now.items():
        if d < keep_before and d.isoformat() not in arch["spy_ohlc"]:
            arch["spy_ohlc"][d.isoformat()] = [round(x, 4) for x in b]
            changed = True
    for k, b in arch["spy_ohlc"].items():
        d = dt.date.fromisoformat(k)
        if d not in spy_now:
            spy_now[d] = tuple(b)
    OHLC["SPY"] = spy_now
    if changed:
        os.makedirs(os.path.dirname(ARCHIVE), exist_ok=True)
        arch["saved_at"] = dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")
        with gzip.open(ARCHIVE, "wt") as f:
            json.dump(arch, f, separators=(",", ":"), sort_keys=True)
    return notes


# Spin-offs inside the 12M window for current constituents. ratio = child shares per parent share,
# in the parent's split-adjusted share units. Parent prices before ex-date are scaled by
# 1 - ratio * child_close(ex) / parent_close(day before ex), the standard price-adjustment factor,
# so the parent's price return is not distorted by the distribution.
SPINOFFS = [
    {"parent": "HON", "child": "HONA", "ex": "2026-06-29", "ratio": 1.0,
     "note": "1 HONA per 2 HON, with 1-for-2 HON reverse split on the same day"},
    {"parent": "FDX", "child": "FDXF", "ex": "2026-06-01", "ratio": 0.5, "note": "1 FDXF per 2 FDX"},
]


def apply_spinoffs(series):
    applied = []
    for sp in SPINOFFS:
        p, c = series.get(sp["parent"]), series.get(sp["child"])
        ex = dt.date.fromisoformat(sp["ex"])
        if not p or not c or ex not in c or ex not in p:
            continue
        prev = max(k for k in p if k < ex)
        f = 1 - sp["ratio"] * c[ex] / p[prev]
        for k in list(p):
            if k < ex:
                p[k] = p[k] * f
        applied.append({**sp, "factor": round(f, 6)})
    return applied


def close_on_or_before(series, d):
    ds = [x for x in series if x <= d]
    if not ds:
        return None, None
    k = max(ds)
    return k, series[k]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--workdir", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--prev")
    ap.add_argument("--breadth-out", help="moving-average breadth series (default: breadth.json next to --out)")
    a = ap.parse_args()
    os.makedirs(a.workdir, exist_ok=True)

    spy_asof, holdings = load_spy(a.workdir)
    gics, cls, class_src = load_classification(a.workdir, a.prev)

    tickers = [h["ticker"] for h in holdings]
    refs = ["SPY", "RSP"]
    series, errors, psrc = {}, {}, {}
    with ThreadPoolExecutor(max_workers=5) as ex:
        futs = {t: ex.submit(price_series, t) for t in refs + tickers}
        for i, (t, f) in enumerate(futs.items()):
            try:
                series[t], psrc[t] = f.result()
            except Exception as e:
                errors[t] = str(e)
            if i % 100 == 0:
                print(f"prices {i}/{len(futs)}", file=sys.stderr, flush=True)

    arch_notes = merge_archive(series, dt.datetime.now(NY).date())
    print("archive:", {k: (len(v) if not isinstance(v, dict) else v) for k, v in arch_notes.items()}, file=sys.stderr, flush=True)
    with open(os.path.join(a.workdir, "series.json"), "w") as f:
        json.dump({t: {k.isoformat(): v for k, v in s.items()} for t, s in series.items()}, f)
    spin_applied = apply_spinoffs(series)

    # flag single-day moves over the last ~13 months that look like unadjusted splits or spin-offs
    split_flags = {}
    flag_from = dt.datetime.now(NY).date() - relativedelta(months=13)
    for t, s in series.items():
        ks = [k for k in sorted(s) if k >= flag_from]
        for a_, b_ in zip(ks, ks[1:]):
            ch = s[b_] / s[a_] - 1
            if ch < -0.30 or ch > 0.9:
                split_flags.setdefault(t, []).append(f"{b_}: {ch:+.0%}")

    # Last completed session: drop a bar for today if the US session has not closed yet.
    now = dt.datetime.now(NY)
    spy = series["SPY"]
    if now.date() in spy and (now.hour, now.minute) < (16, 20):
        for s in series.values():
            s.pop(now.date(), None)
    end = max(spy)
    base6 = close_on_or_before(spy, end - relativedelta(months=6))[0]
    base12 = close_on_or_before(spy, end - relativedelta(months=12))[0]

    def rets(s):
        if not s:
            return None, None, None
        e = close_on_or_before(s, end)
        if e[0] is None or (end - e[0]).days > 7:
            return None, None, None
        out = []
        for b in (base6, base12):
            k, c = close_on_or_before(s, b)
            # require a print within 7 days of the base date (excludes names listed later)
            out.append(None if k is None or (b - k).days > 7 or min(s) > b else round(e[1] / c - 1, 6))
        return out[0], out[1], round(e[1], 4)

    # ---- moving averages: per-stock levels today and % of constituents above each, daily ----
    import pandas as _pd
    tick_set = [t for t in tickers if series.get(t)]
    days = sorted(d for d in spy if d <= end)
    px = _pd.DataFrame({t: _pd.Series(series[t]) for t in tick_set}).sort_index()
    px.index = _pd.to_datetime(px.index)
    px = px.reindex(_pd.to_datetime(days)).ffill(limit=5)
    ma_now, breadth = {}, {"dates": [], "pct": {}, "eligible": {}}
    sel = px.index >= _pd.Timestamp(BREADTH_START)
    breadth["dates"] = [d.strftime("%Y-%m-%d") for d in px.index[sel]]
    for n in MA_WINDOWS:
        sma = px.rolling(n, min_periods=n).mean()
        elig = sma.notna() & px.notna()
        above = (px > sma) & elig
        pct = (above.sum(axis=1) / elig.sum(axis=1).where(elig.sum(axis=1) > 0)) * 100
        breadth["pct"][str(n)] = [None if _pd.isna(v) else round(float(v), 2) for v in pct[sel]]
        breadth["eligible"][str(n)] = [int(v) for v in elig.sum(axis=1)[sel]]
        last = sma.iloc[-1]
        for t in tick_set:
            v = last.get(t)
            ma_now.setdefault(t, {})[f"ma{n}"] = None if _pd.isna(v) else round(float(v), 4)
    spy_s = _pd.Series({_pd.Timestamp(d): spy[d] for d in days})
    spy_ohlc = OHLC.get("SPY", {})
    sd = [d for d in days if d >= BREADTH_START]
    breadth["spy"] = {
        "o": [spy_ohlc.get(d, (None,) * 4)[0] for d in sd], "h": [spy_ohlc.get(d, (None,) * 4)[1] for d in sd],
        "l": [spy_ohlc.get(d, (None,) * 4)[2] for d in sd], "c": [spy[d] for d in sd],
        "sma50": [round(float(v), 2) for v in spy_s.rolling(50).mean()[spy_s.index >= _pd.Timestamp(BREADTH_START)]],
        "sma200": [round(float(v), 2) for v in spy_s.rolling(200).mean()[spy_s.index >= _pd.Timestamp(BREADTH_START)]],
    }
    breadth["generated_at"] = dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")
    breadth["price_asof"] = end.isoformat()
    breadth["universe"] = "Current S&P 500 constituents (SPY holdings); each day counts names with enough history for that average"
    bout = a.breadth_out or os.path.join(os.path.dirname(os.path.abspath(a.out)), "breadth.json")
    with open(bout, "w") as f:
        json.dump(breadth, f, separators=(",", ":"))
    print("breadth latest:", {n: breadth["pct"][n][-1] for n in breadth["pct"]}, "eligible:", {n: breadth["eligible"][n][-1] for n in breadth["eligible"]}, file=sys.stderr)

    rows, unclassified = [], []
    for h in holdings:
        t = h["ticker"]
        c = cls.get(t)
        if c and t in SUB_INDUSTRY_OVERRIDES:
            c = {**c, "gics_sub": SUB_INDUSTRY_OVERRIDES[t], "gics_sector": gics[norm(SUB_INDUSTRY_OVERRIDES[t])]["sector"]}
        g = gics.get(norm(c["gics_sub"])) if c else None
        if g and c and g["sector"] != c["gics_sector"]:
            g = None  # hierarchy lookup disagrees with the listed sector: keep the sector, flag the rest
        if not g:
            unclassified.append(t)
            g = {"sector": (c or {}).get("gics_sector", "Unclassified"), "industry_group": "Unclassified",
                 "industry": "Unclassified", "sub_industry": (c or {}).get("gics_sub", "Unclassified")}
        r6, r12, px_ = rets(series.get(t))
        rows.append({
            "ticker": t,
            "name": c["name"] if c else h["spy_name"].title(),
            "sector": g["sector"], "industry_group": g["industry_group"],
            "industry": g["industry"], "sub_industry": g["sub_industry"],
            "weight": round(h["weight"], 6), "price": px_, "r6m": r6, "r12m": r12,
            **ma_now.get(t, {f"ma{n}": None for n in MA_WINDOWS}),
        })

    # constituent change log vs previous build
    changes = []
    if a.prev and os.path.exists(a.prev):
        prev = json.load(open(a.prev))
        changes = prev.get("changes", [])
        old = {r["ticker"]: r["name"] for r in prev.get("rows", [])}
        new = {r["ticker"]: r["name"] for r in rows}
        added = sorted(set(new) - set(old)); removed = sorted(set(old) - set(new))
        if added or removed:
            changes.insert(0, {"holdings_asof": spy_asof,
                               "added": [{"ticker": t, "name": new[t]} for t in added],
                               "removed": [{"ticker": t, "name": old[t]} for t in removed]})
        changes = changes[:50]

    ref = {}
    for t in refs:
        r6, r12, px = rets(series.get(t))
        ref[t] = {"r6m": r6, "r12m": r12, "price": px}

    out = {
        "generated_at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
        "holdings_asof": spy_asof,
        "price_asof": end.isoformat(),
        "base_6m": base6.isoformat(), "base_12m": base12.isoformat(),
        "sources": {
            "constituents": "State Street SPY daily holdings file",
            "classification": f"GICS sub-industry from {class_src}; hierarchy from Wikipedia GICS table",
            "prices": "Nasdaq.com historical daily close (Yahoo Finance as fallback); price return excludes dividends",
        },
        "reference": ref,
        "count": len(rows),
        "overrides": SUB_INDUSTRY_OVERRIDES,
        "unclassified": unclassified,
        "price_errors": {k: v for k, v in errors.items()},
        "large_daily_moves": split_flags,
        "spinoff_adjustments": spin_applied,
        "price_source_counts": {s: list(psrc.values()).count(s) for s in set(psrc.values())},
        "changes": changes,
        "rows": rows,
    }
    with open(a.out, "w") as f:
        json.dump(out, f, separators=(",", ":"))
    print(json.dumps({k: out[k] for k in ["holdings_asof", "price_asof", "base_6m", "base_12m", "count", "unclassified", "price_errors", "large_daily_moves", "spinoff_adjustments", "price_source_counts", "reference"]}, indent=1))
    print("missing 6m:", [r["ticker"] for r in rows if r["r6m"] is None])
    print("missing 12m:", [r["ticker"] for r in rows if r["r12m"] is None])


if __name__ == "__main__":
    main()
