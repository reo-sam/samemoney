# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 reo-sam
"""
Data loading for engine.py.  No portfolio logic here.

Two feeds, each turned into a plain table that the logic in engine.py reads:

  1. CAMS/KFintech detailed CAS (PDF)  ->  list of transaction dicts + per-scheme meta
  2. AMFI daily NAV file (NAVAll.txt)  ->  dict  ISIN -> (nav, date, amfi_code, name)

Swapping either feed (another CAS parser, another NAV source) means replacing a function
here; engine.py only sees the normalised rows.
"""
from __future__ import annotations

import datetime as dt
import getpass
import re
import urllib.parse
import urllib.request
from decimal import Decimal
from pathlib import Path

# AMFI moved the canonical file from www.amfiindia.com to portal.amfiindia.com (www now 302s).
# NAVAll covers open-ended, close-ended and interval schemes; NavOpen is the open-ended
# subset. Tried in order.
AMFI_URLS = (
    "https://portal.amfiindia.com/spages/NAVAll.txt",
    "https://www.amfiindia.com/spages/NAVAll.txt",
    "https://portal.amfiindia.com/spages/NavOpen.txt",
)

TX_FIELDS = ["portfolio", "folio", "amc", "scheme", "isin", "amfi", "date", "type",
             "description", "amount", "units", "nav", "balance"]


def _num(x):
    if x is None or x == "" or x == "None":
        return None
    return float(Decimal(str(x)))


# --------------------------------------------------------------------------- CAS ----
def is_pdf_encrypted(path: Path) -> bool:
    head = Path(path).read_bytes()
    return b"/Encrypt" in head


def read_cas(path: Path, portfolio: str, password: str | None = None):
    """Parse a detailed CAMS/KFintech CAS.  Returns (transactions, schemes, info).

    transactions: list of dicts with TX_FIELDS (amount/units/nav/balance as float or None)
    schemes:      list of dicts, one per (folio, scheme), with CAS closing units and valuation
    info:         statement period, investor name, cas type
    """
    import casparser  # imported here so `update` works without casparser installed

    path = Path(path)
    if password is None:
        password = getpass.getpass(f"Password for {path.name}: ") if is_pdf_encrypted(path) else ""
    try:
        data = casparser.read_cas_pdf(str(path), password)
    except casparser.exceptions.IncorrectPasswordError:
        raise SystemExit(f"Wrong password for {path.name} - use the one set when the CAS was requested.")
    data = data.model_dump() if hasattr(data, "model_dump") else data

    if str(data.get("cas_type", "")).upper().find("DETAILED") < 0:
        raise SystemExit(f"{path.name} is a SUMMARY CAS - it has no transactions, so no XIRR "
                         "can be computed. Request the DETAILED statement.")

    txs, schemes = [], []
    for fo in data["folios"]:
        folio = str(fo["folio"]).replace(" ", "")
        for s in fo["schemes"]:
            # The ISIN is a fund's identity everywhere else. casparser leaves it empty when it can't confirm one (closed or
            # segregated schemes), and two such funds would be added together, so those go by their name.
            isin = s.get("isin") or "NOISIN:" + " ".join(re.findall(r"[A-Z0-9&-]+", s["scheme"].upper()))
            v = s.get("valuation") or {}
            schemes.append({
                "portfolio": portfolio, "folio": folio, "amc": fo["amc"], "scheme": s["scheme"],
                "isin": isin, "amfi": s.get("amfi") or "",
                "close_units": _num(s.get("close")) or 0.0,
                "cas_nav": _num(v.get("nav")), "cas_nav_date": str(v.get("date") or ""),
                "cas_value": _num(v.get("value")), "cas_cost": _num(v.get("cost")),
            })
            for t in s["transactions"]:
                txs.append({
                    "portfolio": portfolio, "folio": folio, "amc": fo["amc"],
                    "scheme": s["scheme"], "isin": isin, "amfi": s.get("amfi") or "",
                    "date": str(t["date"]), "type": str(t["type"]).split(".")[-1],
                    "description": (t.get("description") or "").strip(),
                    "amount": _num(t.get("amount")), "units": _num(t.get("units")),
                    "nav": _num(t.get("nav")), "balance": _num(t.get("balance")),
                })
    period = data.get("statement_period") or {}
    info = {
        "portfolio": portfolio,
        "investor": (data.get("investor_info") or {}).get("name", ""),
        "period_from": str(period.get("from_") or period.get("from") or ""),
        "period_to": str(period.get("to") or ""),
        "cas_type": str(data.get("cas_type")), "source_file": path.name,
        "imported_at": dt.datetime.now().isoformat(timespec="seconds"),
    }
    return txs, schemes, info


# -------------------------------------------------------------------------- AMFI ----
def parse_amfi_nav(text: str) -> dict:
    """Parse AMFI's semicolon file.  Columns are located from the header line, so both the
    6-column layout and the 8-column one (with Plan;Option) work.

    Returns {isin: {"nav", "date", "amfi", "name", "category"}}; both the growth/payout ISIN and
    the reinvestment ISIN map to the row.  Rows with NAV 'N.A.' or 0 are skipped.  `category` is
    the SEBI category from the section heading above the row, e.g.
    "Open Ended Schemes(Equity Scheme - Flexi Cap Fund)" -> "Equity Scheme - Flexi Cap Fund".
    """
    out, cols, category = {}, None, ""
    for line in text.splitlines():
        parts = [p.strip() for p in line.split(";")]
        if len(parts) == 1:
            s = parts[0]
            if "Schemes" in s and s.endswith(")") and "(" in s:
                category = s[s.index("(") + 1:-1].strip()
            continue
        if cols is None:
            if parts and parts[0].lower().startswith("scheme code"):
                h = [p.lower() for p in parts]
                cols = {
                    "code": 0,
                    "isins": [i for i, p in enumerate(h) if "isin" in p],
                    "name": next(i for i, p in enumerate(h) if p.startswith("scheme name")),
                    "nav": next(i for i, p in enumerate(h) if p.startswith("net asset value")),
                    "date": next(i for i, p in enumerate(h) if p == "date"),
                }
            continue
        if len(parts) <= max(cols["nav"], cols["date"]) or not parts[0].isdigit():
            continue
        try:
            nav = float(parts[cols["nav"]])
            date = dt.datetime.strptime(parts[cols["date"]], "%d-%b-%Y").date()
        except ValueError:
            continue
        if nav <= 0:
            continue
        row = {"nav": nav, "date": date, "amfi": parts[0], "name": parts[cols["name"]],
               "category": category}
        for i in cols["isins"]:
            isin = parts[i]
            if isin.startswith("IN") and len(isin) == 12:
                prev = out.get(isin)
                if prev is None or row["date"] >= prev["date"]:
                    out[isin] = row
    if cols is None:
        raise ValueError("AMFI file has no 'Scheme Code;...' header - format changed?")
    return out


def fetch_amfi_nav(timeout: int = 60) -> tuple[dict, str]:
    """Download and parse the AMFI NAV file.  Returns (nav_by_isin, url_used)."""
    errors = []
    for url in AMFI_URLS:
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 samemoney"})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                text = r.read().decode("utf-8", errors="replace")
            navs = parse_amfi_nav(text)
            if len(navs) > 1000:
                return navs, url
            errors.append(f"{url}: only {len(navs)} rows")
        except Exception as e:  # network, HTTP, format
            errors.append(f"{url}: {e}")
    raise ConnectionError("Could not fetch AMFI NAVs:\n  " + "\n  ".join(errors))


# -------------------------------------------------------------------------- IBKR ----
def read_ibkr_csv(paths) -> tuple[dict, dict]:
    """Parse IBKR Activity Statement CSV exports (any number of files, any periods).

    Returns (sections, meta).  sections: {section name: [row dict, ...]} with SubTotal/Total
    rows dropped and rows repeated across overlapping files de-duplicated.  A section may have
    several Header rows (e.g. Trades for stocks and for options); each Data row is read with
    the Header above it.  meta: account id (from the file name), period end, file names.
    """
    import csv as _csv
    import re

    sections, seen, meta = {}, set(), {"account": "", "period_to": "", "files": []}
    for path in paths:
        path = Path(path)
        meta["files"].append(path.name)
        m = re.search(r"(U\d+)_\d{8}_(\d{8})", path.name)
        if m:
            meta["account"] = m.group(1)
            end = dt.datetime.strptime(m.group(2), "%Y%m%d").date().isoformat()
            meta["period_to"] = max(meta["period_to"], end)
        header = {}
        with open(path, newline="", encoding="utf-8-sig") as fh:
            for r in _csv.reader(fh):
                if len(r) < 2:
                    continue
                sec, kind = r[0].strip(), r[1].strip()
                if kind == "Header":
                    header[sec] = [h.strip() for h in r[2:]]
                    continue
                if kind != "Data" or sec not in header:
                    continue
                row = dict(zip(header[sec], [v.strip() for v in r[2:]]))
                if any(v == "Total" for v in list(row.values())[:2]):
                    continue
                key = (sec, tuple(sorted(row.items())))
                if key in seen:
                    continue
                seen.add(key)
                sections.setdefault(sec, []).append(row)
    return sections, meta


# --------------------------------------------------------------------------- NSE ----
NSE_URL = "https://nsearchives.nseindia.com/content/cm/BhavCopy_NSE_CM_0_0_0_{d:%Y%m%d}_F_0000.csv.zip"


def parse_nse_bhavcopy(text: str) -> dict:
    """NSE cash-market bhavcopy (UDiFF CSV) -> {symbol: {close, date, isin, name, series}}.
    Columns are found by name, so the older bhavcopy layout (SYMBOL, CLOSE, ...) also works."""
    import csv as _csv
    import io

    rows = list(_csv.reader(io.StringIO(text)))
    if not rows:
        raise ValueError("empty bhavcopy")
    h = [c.strip().lower() for c in rows[0]]

    def col(*names):
        for n in names:
            if n.lower() in h:
                return h.index(n.lower())
        return None

    i_sym, i_close = col("TckrSymb", "SYMBOL"), col("ClsPric", "CLOSE")
    i_isin, i_name = col("ISIN"), col("FinInstrmNm")
    i_ser, i_date = col("SctySrs", "SERIES"), col("TradDt", "TIMESTAMP")
    if i_sym is None or i_close is None:
        raise ValueError(f"bhavcopy columns not recognised: {rows[0][:12]}")
    out = {}
    for r in rows[1:]:
        if len(r) <= max(i_sym, i_close):
            continue
        try:
            close = float(r[i_close])
        except ValueError:
            continue
        ser = r[i_ser].strip() if i_ser is not None else ""
        rec = {"close": close, "isin": r[i_isin].strip() if i_isin is not None else "",
               "name": r[i_name].strip() if i_name is not None else "", "series": ser,
               "date": r[i_date].strip() if i_date is not None else ""}
        sym = r[i_sym].strip()
        prev = out.get(sym)
        if prev is None or (ser == "EQ" and prev["series"] != "EQ"):
            out[sym] = rec
    return out


def fetch_nse_bhavcopy(days_back: int = 7, timeout: int = 60) -> tuple[dict, dt.date, str]:
    """Latest available NSE cash-market bhavcopy: (prices by symbol, trade date, url)."""
    import io
    import zipfile

    errors = []
    today = dt.date.today()
    for k in range(days_back + 1):
        d = today - dt.timedelta(days=k)
        if d.weekday() >= 5:
            continue
        url = NSE_URL.format(d=d)
        try:
            req = urllib.request.Request(url, headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                              "(KHTML, like Gecko) Chrome/124.0 Safari/537.36",
                "Accept": "*/*", "Referer": "https://www.nseindia.com/"})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                blob = r.read()
            with zipfile.ZipFile(io.BytesIO(blob)) as z:
                text = z.read(z.namelist()[0]).decode("utf-8", errors="replace")
            prices = parse_nse_bhavcopy(text)
            if len(prices) > 500:
                return prices, d, url
            errors.append(f"{d}: only {len(prices)} rows")
        except Exception as e:
            errors.append(f"{d}: {e}")
    raise ConnectionError("Could not fetch an NSE bhavcopy:\n  " + "\n  ".join(errors[-3:]))


# ------------------------------------------------------------- NSE corporate actions ----
NSE_CA_API = ("https://www.nseindia.com/api/corporates-corporateActions?index=equities&symbol={sym}"
              "&from_date={f:%d-%m-%Y}&to_date={t:%d-%m-%Y}")
_BROWSER = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
                          "Chrome/124.0 Safari/537.36",
            "Accept": "application/json, text/plain, */*", "Accept-Language": "en-US,en;q=0.9",
            "Referer": "https://www.nseindia.com/companies-listing/corporate-filings-actions"}


def normalise_ca(rec: dict) -> dict | None:
    """One corporate action from the NSE API (JSON) or NSE's downloadable CSV ->
    {symbol, purpose, ex_date, face_value}.  Keys are matched loosely (EX-DATE / exDate / EX_DATE)."""
    k = {"".join(ch for ch in key.lower() if ch.isalnum()): v for key, v in rec.items()}
    sym = (k.get("symbol") or "").strip()
    purpose = (k.get("purpose") or k.get("subject") or "").strip()
    raw = (k.get("exdate") or "").strip()
    ex = None
    for fmt in ("%d-%b-%Y", "%d-%m-%Y", "%Y-%m-%d", "%d %b %Y", "%d/%m/%Y"):
        try:
            ex = dt.datetime.strptime(raw, fmt).date()
            break
        except ValueError:
            continue
    if not sym or not purpose or ex is None:
        return None
    try:
        fv = float(str(k.get("facevalue") or k.get("faceval") or "0").replace(",", ""))
    except ValueError:
        fv = 0.0
    return {"symbol": sym, "purpose": purpose, "ex_date": ex.isoformat(), "face_value": fv}


def read_ca_csv(path: Path) -> list[dict]:
    """A corporate-actions CSV downloaded from nseindia.com (Corporate Filings > Corporate Actions)."""
    import csv as _csv
    with open(path, newline="", encoding="utf-8-sig") as fh:
        return [r for r in (normalise_ca(x) for x in _csv.DictReader(fh)) if r]


def fetch_nse_corporate_actions(symbols, from_date: dt.date, to_date: dt.date,
                                timeout: int = 30) -> tuple[list[dict], list[str]]:
    """NSE corporate actions for each symbol.  NSE's API needs the cookies its home page sets, so
    the home page is opened first in the same session.  Returns (actions, errors)."""
    import http.cookiejar
    import json as _json
    import time

    jar = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
    opener.addheaders = list(_BROWSER.items())
    errors, out = [], []
    try:
        opener.open("https://www.nseindia.com/", timeout=timeout).read()
    except Exception as e:
        return [], [f"NSE home page: {e}"]
    for sym in symbols:
        url = NSE_CA_API.format(sym=urllib.parse.quote(sym), f=from_date, t=to_date)
        try:
            data = _json.loads(opener.open(url, timeout=timeout).read().decode("utf-8"))
            rows = data if isinstance(data, list) else data.get("data", [])
            out += [r for r in (normalise_ca(x) for x in rows) if r]
        except Exception as e:
            errors.append(f"{sym}: {e}")
        time.sleep(0.4)  # be polite; NSE throttles bursts
    return out, errors


# ------------------------------------------------------------- index history (TRI) ----
def read_index_csv(path: Path) -> tuple[str, list[tuple[dt.date, float]]]:
    """A historical index file - e.g. niftyindices.com > Reports > Historical Data > Total Returns
    Index > CSV.  Columns found by name: a date column and the 'Total Returns Index' column (not the
    Net TRI; else a 'TRI' or 'Close' column).  Returns (index name or '', [(date, level), ...])."""
    import csv as _csv

    with open(path, newline="", encoding="utf-8-sig") as fh:
        rows = [r for r in _csv.reader(fh) if any(c.strip() for c in r)]
    hi = next((i for i, r in enumerate(rows) if any(c.strip().lower() == "date" for c in r)), None)
    if hi is None:
        raise ValueError(f"{path.name}: no 'Date' column")
    h = [c.strip().lower() for c in rows[hi]]
    hs = [c.replace(" ", "").replace("_", "") for c in h]
    i_date = h.index("date")
    i_lvl = next((i for i, c in enumerate(hs) if "totalreturn" in c and "net" not in c), None)
    if i_lvl is None:
        i_lvl = next((i for i, c in enumerate(hs) if c == "tri"), None)
    price_file = ("_pr_" in path.name.lower()
                  or {"open", "high", "low"} <= set(h) and i_lvl is None)
    if i_lvl is None and price_file:
        raise ValueError(f"{path.name}: this is the PRICE index (Open/High/Low/Close, no dividends) - "
                         "download the 'Total Returns Index' version instead; this file is ignored")
    if i_lvl is None:
        i_lvl = next((i for i, c in enumerate(h) if c in ("close", "closing index value", "index value")), None)
        if i_lvl is not None:
            print(f"!! {path.name}: no 'Total Returns Index' column - using '{rows[hi][i_lvl]}'; "
                  "make sure this is a total-return series, not the price index")
    if i_lvl is None:
        raise ValueError(f"{path.name}: no 'Total Returns Index' column in {rows[hi]}")
    i_name = next((i for i, c in enumerate(h) if c in ("index name", "indexname", "index")), None)
    name, out = "", []
    for r in rows[hi + 1:]:
        if len(r) <= max(i_date, i_lvl):
            continue
        d = None
        for fmt in ("%d %b %Y", "%d-%b-%Y", "%d-%m-%Y", "%Y-%m-%d", "%d %b %y", "%d-%b-%y", "%d/%m/%Y", "%d %B %Y"):
            try:
                d = dt.datetime.strptime(r[i_date].strip(), fmt).date()
                break
            except ValueError:
                continue
        try:
            lvl = float(r[i_lvl].replace(",", "").strip())
        except ValueError:
            continue
        if d and lvl > 0:
            out.append((d, lvl))
            if i_name is not None and not name:
                name = r[i_name].strip()
    return name, out
