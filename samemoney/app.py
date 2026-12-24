# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 reo-sam
"""
The web page: a small server on 127.0.0.1, file recognition, tradebook import and typed-in data.

    samemoney                       opens your browser
    samemoney --demo                invented data in a throw-away folder
    samemoney --help

Every figure comes from engine.py: a run calls engine.cmd_update and reads the numbers it hands to build_workbook, so the
page and the workbook cannot disagree. What this file adds to the data folder:

    broker_csv/<P>/*.csv      each imported tradebook, normalised; removable from the page
    broker_csv/<P>/manual.csv trades typed in by hand
    app_people.json           which portfolios belong to which person
    app_goals.json            your goals and the holdings in each
    app_art.json              the picture of each person and of everyone together
    app_settings.json         this page's key, actions you said don't apply, and the list of separate sets
    benchmark/<INDEX>/*.csv   a second index (the workbook uses the files directly in benchmark/)
    benchmark_fund/*.csv      NAVs of the index fund used when there is no index
    nav_history/<code>.csv    past NAVs, only after "Fetch past NAVs"
    app_backups/              daily copies of your CSV and JSON files, and portfolios you removed
"""
from __future__ import annotations

import argparse
import bisect
import contextlib
import base64
import csv
import datetime as dt
import html
import io
import json
import os
import re
import secrets
import shutil
import socketserver
import sys
import threading
import time
import traceback
import urllib.parse
import urllib.request
import webbrowser
import zipfile
from collections import Counter, defaultdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

HERE = Path(__file__).resolve().parent
from . import __version__  # noqa: E402
from . import changes as ch  # noqa: E402
from . import engine as mp  # noqa: E402
from . import sources as src  # noqa: E402

MAX_UPLOAD = 60 * 1024 * 1024
MFAPI = os.environ.get("SAMEMONEY_MFAPI", "https://api.mfapi.in/mf")  # the tests use a stand-in
TRADE_FIELDS = ["date", "symbol", "name", "isin", "side", "qty", "price", "amount", "fees", "trade_id", "note"]
LOCK = threading.RLock()


class UserError(Exception):
    """Something the person can fix; shown on the page as is."""


# ================================================================ small helpers ====
def num(s):
    s = re.sub(r"[₹,\s]|(?i:rs\.?|inr)", "", str(s if s is not None else ""))
    if s in ("", "-", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    try:
        v = float(s.strip("()"))
    except ValueError:
        return None
    if v != v or v in (float("inf"), float("-inf")):
        return None
    return -v if neg else v


def iso(d: str) -> dt.date:
    try:
        return dt.date.fromisoformat(str(d).strip())
    except ValueError:
        raise UserError(f"'{d}' is not a date.")


def clean_name(p: str) -> str:
    p = (p or "").strip()
    if not (0 < len(p) <= 18 and p.replace("_", "").replace("-", "").isalnum() and p.isascii()):
        raise UserError("Portfolio names: letters, digits, - and _ only, at most 18 characters.")
    if p.upper() == "ALL":
        raise UserError("'ALL' is used for the total. Pick another name.")
    return p


def mask_pan(p: str) -> str:
    return f"••••••{p[-4:]}" if p and len(p) >= 4 else "no PAN"


@contextlib.contextmanager
def quiet():
    """Run a script function: collect what it prints, turn its SystemExit into a message."""
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            yield buf
    except SystemExit as e:
        raise UserError(str(e) or "Stopped.")


# ============================================================= broker tradebooks ====
# Column headings, lower-cased with spaces and punctuation removed. Checked against the layouts of
# Zerodha Console, Groww and Upstox (the last two from the MIT-licensed recipes in
# github.com/shantanugoel/chavanni); any other file can be mapped by hand on the page.
SYN = {
    "date": "tradedate date transactiondate executiondate executiondateandtime orderdate dealdate txndate "
            "tradedatetime contractdate settlementdate",
    "symbol": "symbol tradingsymbol scripsymbol ticker nsesymbol scripcode stocksymbol",
    "name": "name stockname scripname companyname securityname nameofthefund schemename fundname scheme "
            "instrument security company scrip description",
    "isin": "isin isincode isinnumber isinno",
    "side": "tradetype type side buysell transactiontype action order ordertype buyorsell bs",
    "qty": "quantity qty units tradedquantity shares filledqty tradeqty noofshares",
    "price": "price rate tradeprice avgprice averageprice nav marketrate tradedprice buysellprice",
    "amount": "value amount tradevalue totalamount netamount amountinr tradedvalue ordervalue grossamount turnover",
    "fees": "charges fees brokerage totalcharges commission commfee",
    "trade_id": "tradeid tradenum tradeno exchangeorderid transactionid tradenumber orderid",
    "status": "orderstatus status",
    "segment": "segment product instrumenttype assetclass",
    "currency": "currency ccy currencycode tradecurrency",
}
SYN = {k: v.split() for k, v in SYN.items()}
BUY = {"buy", "b", "bought", "purchase", "p", "sip", "additionalpurchase", "purchasesip", "buyback0"}
SELL = {"sell", "s", "sold", "sale", "redemption", "redeem", "r"}
BAD_STATUS = {"cancelled", "canceled", "rejected", "failed", "pending", "open", "expired"}
RUPEE = {"", "inr", "rs", "re", "rupee", "rupees", "indianrupee", "indianrupees"}
KEY = lambda s: re.sub(r"[^a-z0-9]", "", str(s or "").lower())  # noqa: E731


def read_table(name: str, blob: bytes) -> list[list[str]]:
    if name.lower().endswith((".xlsx", ".xlsm")):
        import openpyxl
        try:
            wb = openpyxl.load_workbook(io.BytesIO(blob), read_only=True, data_only=True)
        except Exception:
            raise UserError(f"{name} could not be opened as an Excel file.")
        best = []
        for ws in wb.worksheets:
            rows = [["" if c is None else (c.isoformat(sep=" ") if isinstance(c, dt.datetime) else str(c)) for c in r]
                    for r in ws.iter_rows(values_only=True)]
            if len(rows) > len(best):
                best = rows
        return best
    text = None
    for enc in ("utf-8-sig", "cp1252"):
        try:
            text = blob.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    text = text or ""
    head = text[:4000]
    delim = max(",;\t|", key=head.count)
    return [r for r in csv.reader(io.StringIO(text), delimiter=delim)]


def find_header(rows) -> tuple[int, dict]:
    """(row number, {field: column}) of the likeliest heading row, or (-1, {})."""
    best = (-1, {})
    for i, r in enumerate(rows[:60]):
        keys, got = [KEY(c) for c in r], {}
        for f, names in SYN.items():
            for n in names:
                if n in keys and keys.index(n) not in got.values():
                    got[f] = keys.index(n)
                    break
        if "date" in got and "qty" in got and len(got) > len(best[1]):
            best = (i, got)
    return best


def date_order(values: list[str]) -> str:
    """'ymd', 'dmy', 'mdy' or 'dmy?' when every date could be read both ways."""
    first, second, seen = 0, 0, False
    for v in values:
        if re.match(r"\s*\d{4}[-/]", v):
            return "ymd"
        m = re.match(r"\s*(\d{1,2})[-/. ](\d{1,2})[-/. ]\d{2,4}", v)
        if m:
            seen = True
            first, second = max(first, int(m[1])), max(second, int(m[2]))
    if not seen:
        return "dmy"  # month written as a word
    return "dmy" if first > 12 else "mdy" if second > 12 else "dmy?"


def parse_date(v: str, order: str) -> dt.date | None:
    v = str(v).strip()
    m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", v)
    try:
        if m:
            return dt.date(int(m[1]), int(m[2]), int(m[3]))
        m = re.match(r"(\d{1,2})[-/. ](\d{1,2})[-/. ](\d{4}|\d{2})(?!\d)", v)
        if m:
            a, b, y = int(m[1]), int(m[2]), int(m[3])
            y += 2000 if y < 100 else 0
            return dt.date(y, a, b) if order == "mdy" else dt.date(y, b, a)
        m = re.match(r"(\d{1,2})[-/. ]?([A-Za-z]{3})[a-z]*[-/., ]*(\d{4}|\d{2})(?!\d)", v)
        if m:
            y = int(m[3]) + (2000 if len(m[3]) == 2 else 0)
            return dt.datetime.strptime(f"{m[1]} {m[2].title()} {y}", "%d %b %Y").date()
    except ValueError:
        pass
    return None


def isin_lookup(isins: set) -> dict:
    """ISIN -> NSE symbol from the database that ships with casparser (offline)."""
    out = {}
    try:
        import sqlite3

        from casparser_isin.utils import get_isin_db_path
        con = sqlite3.connect(Path(get_isin_db_path()).resolve().as_uri() + "?mode=ro", uri=True)
        try:
            for i in isins:
                r = con.execute("select symbol from isin where isin=?", (i,)).fetchone()
                if r and r[0]:
                    out[i] = r[0]
        finally:
            con.close()
    except Exception:
        pass
    return out


def clean_symbol(s: str) -> str:
    s = str(s or "").strip().upper()
    s = re.sub(r"^(NSE|BSE):", "", s)
    return re.sub(r"-(EQ|BE|BZ|SM|ST)$", "", s)


FOREIGN = "not in rupees, or not an Indian share"


def parse_trades(rows, header: int, cols: dict, order: str, kind: str, eq_map: dict) -> dict:
    """Normalise a tradebook. Nothing is guessed: a row that can't be read is listed with the reason."""
    out, skipped = [], []
    get = lambda r, f: (r[cols[f]].strip() if f in cols and cols[f] < len(r) else "")  # noqa: E731
    by_isin = {m["isin"]: m["symbol"] for m in eq_map.values() if m.get("isin")}
    need = {get(r, "isin").upper() for r in rows[header + 1:] if not get(r, "symbol")} - set(by_isin) - {""}
    if kind == "shares" and need:
        by_isin.update(isin_lookup(need))
    for n, r in enumerate(rows[header + 1:], header + 2):
        if not any(c.strip() for c in r):
            continue
        d, q = parse_date(get(r, "date"), order), num(get(r, "qty"))
        if d is None and q is None:
            continue  # totals, footers
        why = ""
        seg, isin = get(r, "segment").lower(), get(r, "isin").upper()
        sym = clean_symbol(get(r, "symbol")) if kind == "shares" else ""
        side = KEY(get(r, "side"))
        if KEY(get(r, "status")) in BAD_STATUS:
            why = f"order {get(r, 'status').lower()}"
        elif re.search(r"f&o|fo\b|nfo|bfo|option|future|deriv|curr|commod|mcx", seg) or re.search(
                r"\d(CE|PE)$|FUT$", sym):
            why = "futures and options are left out"
        elif d is None:
            why = f"date '{get(r, 'date')}' not understood"
        elif d > dt.date.today():
            why = f"date {d} is in the future"
        elif KEY(get(r, "currency")) not in RUPEE or re.search(r"[$£€¥]|\b(USD|GBP|EUR)\b", get(r, "price") + get(r, "amount")):
            why = f"{FOREIGN} ({get(r, 'currency') or get(r, 'price') or get(r, 'amount')})"
        elif kind == "shares" and re.fullmatch(r"(?!IN)[A-Z]{2}[A-Z0-9]{9}[0-9]", isin):
            why = f"{FOREIGN} (ISIN {isin})"
        elif not q:
            why = "no quantity"
        elif "side" in cols and side not in BUY | SELL:
            why = f"'{get(r, 'side')}' is neither a buy nor a sell"
        if not why and kind == "shares" and not sym:
            sym = by_isin.get(isin, "")
            if not sym:
                why = f"no NSE symbol known for {get(r, 'name') or isin or 'this row'}"
        if not why and kind == "funds" and not re.fullmatch(r"INF[0-9A-Z]{9}", isin):
            why = f"no fund ISIN for {get(r, 'name') or 'this row'}"
        price, amount = num(get(r, "price")), num(get(r, "amount"))
        if not why and not price and not amount:
            why = "no price or amount"
        if why:
            skipped.append({"row": n, "why": why})
            continue
        buy = side in BUY if "side" in cols else q > 0
        q = abs(q)
        amount = abs(amount) if amount else round(q * price, 2)
        price = price or amount / q
        if abs(amount - q * price) > max(1.0, 0.02 * amount) and "price" in cols and "amount" in cols:
            skipped.append({"row": n, "why": f"quantity x price is {q * price:,.2f} but the amount says {amount:,.2f}"})
            continue
        out.append({"date": d.isoformat(), "symbol": sym, "name": get(r, "name"), "isin": isin,
                    "side": "buy" if buy else "sell", "qty": q, "price": round(price, 6), "amount": round(amount, 2),
                    "fees": abs(num(get(r, "fees")) or 0.0), "trade_id": get(r, "trade_id"), "note": ""})
    return {"trades": out, "skipped": skipped}


def trade_key(t):
    base = (t["date"], t["symbol"] or t["isin"], t["side"], round(float(t["qty"]), 4), round(float(t["price"]), 4))
    return base + (t["trade_id"],) if t.get("trade_id") else base


def book_dir(D: Path, p: str) -> Path:
    return D / "broker_csv" / p


def book_meta(D: Path, p: str) -> dict:
    f = book_dir(D, p) / "book.json"
    return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}


def read_batches(D: Path, p: str) -> dict:
    """{file name: [trade, ...]} for one app-kept portfolio."""
    out = {}
    for f in sorted(book_dir(D, p).glob("*.csv")):
        rows = mp.read_csv(f)
        for t in rows:
            for k in ("qty", "price", "amount", "fees"):
                t[k] = num(t.get(k)) or 0.0
        out[f.name] = rows
    return out


def rebuild_book(D: Path, p: str):
    """broker_csv/<P>/*.csv -> the <P>_transactions.csv / _info.json the scripts read."""
    meta, batches = book_meta(D, p), read_batches(D, p)
    trades = sorted((t for b in batches.values() for t in b), key=lambda t: (t["date"], t["side"]))
    if not trades:
        for suffix in ("_transactions.csv", "_schemes.csv", "_info.json", "_dividends_auto.csv"):
            (D / f"{p}{suffix}").unlink(missing_ok=True)
        return
    shares = meta["kind"] == "shares"
    txs = []
    for t in trades:
        s = 1 if t["side"] == "buy" else -1
        key = f"IBKR:{t['symbol']}" if shares else t["isin"]
        txs.append({"portfolio": p, "folio": meta["broker"], "amc": meta["broker"],
                    "scheme": t["name"] or t["symbol"] or t["isin"], "isin": key, "amfi": "", "date": t["date"],
                    "type": "PURCHASE" if s > 0 else "REDEMPTION",
                    "description": f"{meta['broker']}: {t['side']} {t['qty']:g} @ {t['price']:,.4f}"
                                   + (f", charges {t['fees']:,.2f}" if t["fees"] else "") + (f" - {t['note']}" if t["note"] else ""),
                    # charges are paid on top of a purchase and taken out of a sale
                    "amount": round(s * t["amount"] + t["fees"], 2), "units": s * t["qty"], "nav": t["price"],
                    "balance": None})
    mp.write_csv(D / f"{p}_transactions.csv", txs, src.TX_FIELDS)
    info = {"portfolio": p, "investor": f"{person_of(D, p)} - {meta['broker']}", "period_from": trades[0]["date"],
            "period_to": trades[-1]["date"], "cas_type": "broker tradebook", "source": "IBKR" if shares else "CSV",
            "account": meta["broker"], "broker": meta["broker"], "source_file": ", ".join(batches), "app_book": True,
            "imported_at": dt.datetime.now().isoformat(timespec="seconds")}
    (D / f"{p}_info.json").write_text(json.dumps(info, indent=1), encoding="utf-8")
    if not shares:
        by = defaultdict(list)
        for t in txs:
            by[t["isin"]].append(t)
        schemes = [{"portfolio": p, "folio": meta["broker"], "amc": meta["broker"], "scheme": r[-1]["scheme"],
                    "isin": k, "amfi": "", "close_units": round(sum(t["units"] for t in r), 4), "cas_nav": r[-1]["nav"],
                    "cas_nav_date": r[-1]["date"], "cas_value": None, "cas_cost": None} for k, r in by.items()]
        mp.write_csv(D / f"{p}_schemes.csv", schemes, ["portfolio", "folio", "amc", "scheme", "isin", "amfi",
                                                       "close_units", "cas_nav", "cas_nav_date", "cas_value", "cas_cost"])
        mp.extend_fund_map(D, schemes)


def add_trades(D: Path, p: str, broker: str, kind: str, trades: list, source: str) -> dict:
    """Store a batch, leaving out trades that an earlier file already brought in."""
    info = D / f"{p}_info.json"
    meta = book_meta(D, p)
    if info.exists() and not meta:
        raise UserError(f"'{p}' comes from a CAS or IBKR statement, which replaces the whole portfolio each time. "
                        "Use another portfolio name for these trades; put it under the same person to see them together.")
    if meta and meta["kind"] != kind:
        raise UserError(f"'{p}' holds {meta['kind']}. Use another portfolio name for {kind}.")
    have = Counter(trade_key(t) for b in read_batches(D, p).values() for t in b)
    new, dup = [], 0
    for t in trades:
        if source != "manual.csv" and have[trade_key(t)] > 0:
            have[trade_key(t)] -= 1
            dup += 1
        else:
            new.append(t)
    if new:
        folder = book_dir(D, p)
        folder.mkdir(parents=True, exist_ok=True)
        (folder / "book.json").write_text(json.dumps({"kind": kind, "broker": broker or meta.get("broker") or "Broker"}),
                                          encoding="utf-8")
        f = folder / source
        if source == "manual.csv" and f.exists():
            new = mp.read_csv(f) + new
        elif f.exists():
            f = folder / f"{f.stem}_{dt.datetime.now():%H%M%S}.csv"
        mp.write_csv(f, new, TRADE_FIELDS)
        rebuild_book(D, p)
    return {"added": len(trades) - dup, "already_there": dup}


# ======================================================================== people ====
def people(D: Path) -> dict:
    f = D / "app_people.json"
    return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}


def person_of(D: Path, p: str) -> str:
    known = people(D).get(p)
    if known:
        return known["person"]
    f = D / f"{p}_info.json"
    if f.exists():
        i = json.loads(f.read_text(encoding="utf-8"))
        if i.get("source") != "IBKR" and i.get("investor"):
            return i["investor"].strip().title()
    return p


def set_person(D: Path, p: str, person: str, pan: str = ""):
    person = re.sub(r"\s+", " ", (person or "").strip())[:40] or p
    allp = people(D)
    allp[p] = {"person": person, "pan": mask_pan(pan) if pan else allp.get(p, {}).get("pan", "")}
    (D / "app_people.json").write_text(json.dumps(allp, indent=1, ensure_ascii=False), encoding="utf-8")


# ==================================================================== goals ====
def load_goals(D: Path) -> dict:
    """{"goals": [{"id", "name", "target", "year"}], "of": {holding: goal id}}. A holding is "<portfolio>|<group>", or
    "other|<whose>|<name>" for a typed-in asset, so the same fund held by two people can serve two goals."""
    f = D / "app_goals.json"
    return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {"goals": [], "of": {}}


def save_goals(D: Path, g: dict):
    (D / "app_goals.json").write_text(json.dumps(g, indent=1, ensure_ascii=False), encoding="utf-8")


# ============================================================= corporate actions ====
def split_bonus(purpose: str) -> list[tuple[str, float, str]]:
    """[(kind, shares after / shares before, words)] from an NSE purpose text."""
    out = []
    m = re.search(r"split|sub-?\s?division|consolidation", purpose, re.I)
    if m:
        v = re.search(r"from\s*(?:rs|re|inr)?\.?\s*(\d+(?:\.\d+)?).*?\bto\s*(?:rs|re|inr)?\.?\s*(\d+(?:\.\d+)?)", purpose, re.I)
        if v and float(v[2]) > 0:
            out.append(("split", float(v[1]) / float(v[2]), f"face value ₹{v[1]} to ₹{v[2]}"))
        else:
            out.append(("split", 0.0, purpose))
    if re.search(r"\bbonus\b", purpose, re.I):
        v = re.search(r"bonus\D{0,30}?(\d+)\s*:\s*(\d+)", purpose, re.I)
        out.append(("bonus", 1 + int(v[1]) / int(v[2]), f"bonus {v[1]}:{v[2]}") if v and int(v[2]) else ("bonus", 0.0, purpose))
    m = re.search(r"demerger|de-merger|spin.?off|merger|amalgamation|scheme of arrangement|rights|reduction of capital|capital reduction",
                  purpose, re.I)
    if m:
        out.append((m[0].lower(), 0.0, purpose))
    return out


def day(d: str) -> str:
    """5 Dec 2025"""
    return f"{iso(d).day} {iso(d):%b %Y}"


def up(s: str) -> str:
    return s[:1].upper() + s[1:]


def near(a: str, b: str, before: int = 10, after: int = 10) -> bool:
    """Is date a at most `before` days before b, or `after` days after it?"""
    return -before <= (iso(a) - iso(b)).days <= after


def recorded(D: Path, p: str) -> list[dict]:
    """The rows of <P>_adjustments.csv under today's symbols; "i" is the row's place in the file."""
    f, now = D / f"{p}_adjustments.csv", mp.load_symbol_changes(D)
    out = []
    for i, r in enumerate(mp.read_csv(f) if f.exists() else []):
        s, g = (r.get("symbol") or "").strip(), (r.get("group_with") or "").strip()
        if s and r.get("date"):
            out.append({**r, "i": i, "symbol": now.get(s, s), "group_with": now.get(g, g), "units": num(r.get("units")) or 0.0,
                        "note": r.get("note") or ""})
    return out


def has_child(child: str, date: str, listed: str, adj: list, txs: list) -> bool:
    """Are the demerged shares in the books already? People date them on the ex-date, the allotment or the listing."""
    return any(r["symbol"] == child and r["units"] > 0 and near(r["date"], date, 10, 180) for r in adj) or bool(listed) and any(
        t["isin"] == f"IBKR:{child}" and (t["units"] or 0) > 0 and near(t["date"], date, 10, 400) and t["date"] < listed for t in txs)


def proposals(D: Path, p: str, txs: list, actions: list, eq_map: dict) -> list[dict]:
    """Splits, bonuses, demergers and new symbols for shares held on the ex-date that aren't recorded yet."""
    mine = {t["isin"] for t in txs}
    by_nse = {m["nse_symbol"]: k for k, m in eq_map.items() if k in mine}
    adj, ignored = recorded(D, p), set(tuple(x) for x in settings(D).get("ignored_actions", []))
    out, today, known = [], dt.date.today().isoformat(), []
    for c in ch.RENAMED:
        key = f"IBKR:{c['symbol']}"
        if key in mine and eq_map.get(key, {}).get("nse_symbol") == c["symbol"] and (p, c["symbol"], c["date"], "renamed") not in ignored:
            out.append({"portfolio": p, "symbol": c["symbol"], "date": c["date"], "kind": "renamed", "words": ch.words(c), "held": 0,
                        "units": None, "adds": [], "change": c, "source": c["source"]})
    for c in ch.KNOWN:
        key = next((by_nse[s] for s in (c["symbol"], *c["also"]) if s in by_nse), None)
        if not key or c["date"] > today:
            continue
        sym = key.split(":", 1)[1]
        known.append((key, c["date"]))
        held = sum(t["units"] or 0 for t in txs if t["isin"] == key and t["date"] < c["date"])
        if held <= 1e-9 or (p, sym, c["date"], "demerger") in ignored or has_child(c["new_symbol"], c["date"], c["listed"], adj, txs):
            continue
        n = ch.whole(held * c["new"] / c["old"])
        if n < 1:
            continue
        row = next((x for x in out if (x["symbol"], x["date"], x["kind"]) == (sym, c["date"], "demerger")), None)
        if not row:
            row = {"portfolio": p, "symbol": sym, "date": c["date"], "kind": "demerger", "words": "", "held": round(held, 4),
                   "units": None, "adds": [], "source": c["source"]}
            out.append(row)
        row["adds"].append({"symbol": c["new_symbol"], "name": c["new_name"], "units": n, "words": ch.words({**c, "symbol": sym}),
                            "listed": c["listed"], "cash": abs(held * c["new"] / c["old"] - n) > 1e-6})
    for a in sorted(actions, key=lambda a: a["ex_date"]):
        key = by_nse.get(a["symbol"])
        if not key or a["ex_date"] > today:
            continue
        sym, ex = key.split(":", 1)[1], a["ex_date"]
        for kind, ratio, words in split_bonus(a["purpose"]):
            close = [r for r in adj if r["symbol"] == sym and near(r["date"], ex)]
            held = sum(t["units"] or 0 for t in txs if t["isin"] == key and t["date"] < ex)
            held += sum(r["units"] for r in close if r["date"] == ex and kind not in r["note"].lower())
            if held <= 1e-9 or (p, sym, ex, kind) in ignored:
                continue
            extra = held * (ratio - 1) if ratio else None
            if extra is not None and kind == "bonus":
                extra = float(int(extra + 1e-9))
            if any(kind in r["note"].lower() for r in close) or (
                    extra and any(abs(r["units"] - extra) < 1e-6 for r in close)):
                continue
            if extra is None and kind not in ("split", "bonus") and (
                    any(k == key and near(ex, d) for k, d in known)  # the built-in list knows this one
                    or any(r["group_with"] == sym and near(r["date"], ex, 10, 180) for r in adj)
                    or any(r["units"] < 0 for r in close)):
                continue
            out.append({"portfolio": p, "symbol": sym, "date": ex, "kind": kind, "words": words, "adds": [], "source": "",
                        "held": round(held, 4), "units": None if extra is None else round(extra, 4)})
    return sorted(out, key=lambda x: x["date"])


# ===================================================================== benchmarks ====
def index_slug(name: str) -> str:
    n = re.sub(r"\s+", " ", re.sub(r"(?i)total\s*returns?\s*index|\btri\b", "", name).replace("_", " ")).strip().upper()
    n = re.sub(r"^NIFTY(\d)", r"NIFTY \1", n)
    return re.sub(r"[^A-Z0-9 &-]", "", n)[:40].strip()


def bench_folders(D: Path) -> dict:
    """{index name: folder}. The scripts read only the CSVs directly in benchmark/, as one series;
    any other index has a folder of its own so that two indices never mix."""
    root, out = D / "benchmark", {}
    for folder in [root, *sorted(x for x in root.glob("*") if x.is_dir())] if root.is_dir() else []:
        name = ""
        for f in sorted(folder.glob("*.csv")):
            try:
                name = index_slug(src.read_index_csv(f)[0] or ("" if folder == root else folder.name) or f.stem.split("_")[0])
                break
            except ValueError:
                continue
        if name:
            out[name] = folder
    return out


def load_series(folder: Path) -> list:
    levels = {}
    for f in sorted(folder.glob("*.csv")):
        with contextlib.suppress(ValueError):
            levels.update(dict(src.read_index_csv(f)[1]))
    return sorted(levels.items())


def all_series(D: Path) -> dict:
    """{name: [(date, level)]}: the indices the user downloaded, then the index fund."""
    out = {n: s for n, f in bench_folders(D).items() if (s := load_series(f))}
    if fund := mp.load_index_fund(D):
        out[mp.INDEX_FUND] = fund
    return out


def fetch_index_fund(D: Path):
    """Every NAV of the index fund, from mfapi.in. Everyone asks for the same fund, so this says nothing about what the user owns."""
    req = urllib.request.Request(f"{MFAPI}/{mp.INDEX_FUND_CODE}", headers={"User-Agent": "Mozilla/5.0 samemoney"})
    with urllib.request.urlopen(req, timeout=40) as f:
        data = json.load(f)
    if "NIFTY" not in str((data.get("meta") or {}).get("scheme_name", "")).upper():
        raise ValueError("the site sent another fund")
    folder = D / "benchmark_fund"
    folder.mkdir(exist_ok=True)
    new = folder / "new.csv"
    write_nav_history(new, data)
    with open(new, newline="", encoding="utf-8") as fh:
        rows = [(d, float(v)) for d, v in csv.reader(fh)]
    # one wrong NAV would bend every comparison: a value a fifth away from both neighbours is a typing error, not the market
    far = [i for i in range(1, len(rows) - 1) if all(abs(rows[i][1] / rows[j][1] - 1) > 0.2 for j in (i - 1, i + 1))]
    with open(new, "w", newline="", encoding="utf-8") as fh:
        csv.writer(fh).writerows(r for i, r in enumerate(rows) if i not in far)
    if len(rows) < len(mp.load_index_fund(D)) * 0.9:
        new.unlink()
        raise ValueError("the site sent only a part of its record")
    os.replace(new, folder / f"{mp.INDEX_FUND_CODE}.csv")


def file_index(D: Path, name: str, blob: bytes, chosen: str = "") -> dict:
    tmp = D / f"tmp_{secrets.token_hex(4)}.csv"
    tmp.write_bytes(blob)
    try:
        with contextlib.redirect_stdout(io.StringIO()) as said:
            found, rows = src.read_index_csv(tmp)
    except ValueError as e:
        raise UserError(str(e).replace(tmp.name, name))
    finally:
        tmp.unlink(missing_ok=True)
    if "make sure this is a total-return" in said.getvalue():
        raise UserError(f"{name} has no 'Total Returns Index' column. On niftyindices.com choose the Total Returns "
                        "Index report, not the plain historical index data.")
    if not rows:
        raise UserError(f"{name}: no index values found.")
    slug = index_slug(chosen or found)
    if not slug:
        return {"ask_index": True}
    folders = bench_folders(D)
    folder = folders.get(slug) or (D / "benchmark" if not folders else D / "benchmark" / slug)
    folder.mkdir(parents=True, exist_ok=True)
    out = folder / f"{slug}_TRI_{rows[0][0]:%Y%m%d}_{rows[-1][0]:%Y%m%d}.csv"
    rows.sort()
    with open(out, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["Index Name", "Date", "Total Returns Index"])
        w.writerows([slug, f"{d:%d %b %Y}", v] for d, v in rows)
    return {"index": slug, "from": rows[0][0].isoformat(), "to": rows[-1][0].isoformat(), "rows": len(rows)}


# ================================================================ settings, backup ====
def settings(D: Path) -> dict:
    f = D / "app_settings.json"
    return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}


def save_settings(D: Path, **kw):
    s = {**settings(D), **kw}
    (D / "app_settings.json").write_text(json.dumps(s, indent=1), encoding="utf-8")


class Sets:
    """Separate sets of data, each in a folder of its own beside the usual one. The page names its set in every request, so a tab
    can only ever read and change the set it was opened for, and two sets can be open side by side."""

    def __init__(self, home: Path, book: "Book"):
        self.home, self.open = home, {"": Api(book)}
        book.sets = self

    def listed(self) -> list[dict]:
        return settings(self.home).get("sets", [])

    def api(self, i: str) -> "Api":
        if i not in self.open:
            one = next((x for x in self.listed() if x["id"] == i), None)
            if not one:
                raise UserError("That separate set is not on the list any more.")
            if not Path(one["folder"]).is_dir():
                raise UserError(f"The folder of {one['name']} is no longer there: {one['folder']}")
            book = Book(Path(one["folder"]))
            book.sets, book.set_id = self, i
            book.run(offline=True)
            self.open[i] = Api(book)
        elif i and not any(x["id"] == i for x in self.listed()):
            raise UserError("That separate set is not on the list any more.")
        return self.open[i]

    def describe(self, i: str) -> dict:
        return {"set": i, "set_name": next((x["name"] for x in self.listed() if x["id"] == i), ""), "sets": self.listed(),
                "home_dir": str(self.home), "home_market": bool(self.market())}

    def market(self) -> list[Path]:
        """Files that are the same for everyone: index levels, NSE corporate actions, past NAVs."""
        return [f for pat in ("benchmark/**/*.csv", "benchmark_fund/*.csv", "corporate_actions/*.csv", "nav_history/*.csv", "nse_symbols.csv") for f in self.home.glob(pat)]

    def new(self, name: str, copy: bool) -> str:
        name = re.sub(r"\s+", " ", name or "").strip()[:30]
        if not name:
            raise UserError("Give the new set a name, such as Check.")
        if any(x["name"].lower() == name.lower() for x in self.listed()):
            raise UserError(f"There is already a set called {name}. Pick another name.")
        base, n = f"{self.home.name}-{slug(name)}", 1
        while (folder := self.home.parent / (base if n == 1 else f"{base}-{n}")).exists():
            n += 1
        try:
            folder.mkdir()
            for f in self.market() if copy else []:
                to = folder / f.relative_to(self.home)
                to.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(f, to)
        except OSError as e:
            raise UserError(f"The folder {folder} could not be made ({e.strerror}).") from None
        i = secrets.token_hex(4)
        save_settings(self.home, sets=[*self.listed(), {"id": i, "name": name, "folder": str(folder)}])
        return i

    def forget(self, i: str):
        save_settings(self.home, sets=[x for x in self.listed() if x["id"] != i])
        self.open.pop(i, None) if i else None


# ================================================================= pictures ====
MAX_PICTURE = 400_000


def load_art(D: Path) -> dict:
    """{"<scope>": {"kind": "art", "n": 2} | {"kind": "own", "data": "data:image/..."} | {"kind": "none"}}. A scope that isn't here
    has the first design drawn from its name; the page does the drawing."""
    f = D / "app_art.json"
    return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}


def save_art(D: Path, art: dict):
    (D / "app_art.json").write_text(json.dumps(art, ensure_ascii=False), encoding="utf-8")


def check_picture(data: str) -> str:
    """Only real PNG, JPEG or WebP data, and small: the page has already redrawn and shrunk the user's file."""
    m = re.fullmatch(r"data:image/(png|jpeg|webp);base64,([A-Za-z0-9+/]+={0,2})", data)
    try:
        raw = base64.b64decode(m[2], validate=True) if m else b""
    except ValueError:
        raw = b""
    kind = ("png" if raw.startswith(b"\x89PNG\r\n\x1a\n") else "jpeg" if raw.startswith(b"\xff\xd8\xff") else
            "webp" if raw[:4] == b"RIFF" and raw[8:12] == b"WEBP" else "")
    if not m or kind != m[1]:
        raise UserError("That picture could not be read. Use a PNG or JPEG file.")
    if len(raw) > MAX_PICTURE:
        raise UserError("That picture is too large, even after shrinking. Try another one.")
    return data


def slug(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-") or "set"


def backup(D: Path):
    out = D / "app_backups" / f"{dt.date.today()}.zip"
    files = [f for pat in ("*.csv", "*.json", "broker_csv/*/*", "benchmark/**/*.csv", "corporate_actions/*.csv")
             for f in D.glob(pat) if f.is_file() and f.name != "app_settings.json"]
    if out.exists() or not files:
        return
    out.parent.mkdir(exist_ok=True)
    tmp = out.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files:
            z.write(f, f.relative_to(D).as_posix())
    tmp.replace(out)
    for old in sorted(out.parent.glob("*.zip"))[:-30]:
        old.unlink()


# ============================================================ the numbers (one run) ====
class Book:
    """Runs the engine's own update and keeps the results it passes to build_workbook."""

    def __init__(self, data_dir: Path):
        self.D, self.r, self.log, self.error = data_dir, None, "", ""
        self.pending: dict = {}
        self.fx: dict = {}
        self.sets, self.set_id = None, ""

    def run(self, offline=True):
        D, got = self.D, {}
        self.r, self.error, self.log = None, "", ""
        if not mp.portfolios_in(D):
            return
        original, history = mp.build_workbook, mp.record_history

        def capture(path, results, infos, txs_by_p, navs, note, others, sleeves, bench, hist):
            got.update(results=results, infos=infos, txs=txs_by_p, navs=navs, others=others, sleeves=sleeves)
            try:
                return original(path, results, infos, txs_by_p, navs, note, others, sleeves, bench, hist)
            except PermissionError:
                print("!! The workbook is open in Excel, so today's file was not rewritten.")
                return path

        def keep_history(data_dir, results, day):
            """An offline rebuild uses old prices, so it must not write a point into history.csv."""
            if not offline:
                return history(data_dir, results, day)
            f = data_dir / "history.csv"
            return mp.merge_history(mp.read_csv(f) if f.exists() else [], mp.history_rows(results, day))

        mp.build_workbook, mp.record_history = capture, keep_history
        try:
            with quiet() as buf:
                args = argparse.Namespace(offline=offline, no_open=True)
                got["status"] = mp.cmd_update(args, D)
            self.r = got
        except UserError as e:
            self.error = str(e)
        except Exception as e:
            traceback.print_exc()
            self.error = f"{type(e).__name__}: {e}"
        finally:
            mp.build_workbook, mp.record_history = original, history
        self.log = buf.getvalue() if "buf" in locals() else ""

    # ---------------------------------------------------------------- scope views
    def scopes(self) -> list[dict]:
        ps = mp.portfolios_in(self.D)
        who = {p: person_of(self.D, p) for p in ps}
        pan = {p: v.get("pan", "") for p, v in people(self.D).items()}
        out = [{"id": "all", "label": "Everyone", "ports": ps}]
        names = sorted(set(who.values()))
        for n in names:
            mine = [p for p in ps if who[p] == n]
            out.append({"id": f"person:{n}", "label": n, "ports": mine,
                        "pan": next((pan[p] for p in mine if pan.get(p)), "")})
        return out

    def goals(self, sc: dict, series: dict) -> dict:
        """Goals always count everyone's holdings; "mine" marks what belongs to the person being looked at."""
        saved, items, flows = load_goals(self.D), [], {}
        for r in self.r["results"]:
            groups = {}
            for h in r["rows"]:
                if h["open"] and h["value"] > 0:
                    g = groups.setdefault(h["group"], {"name": "", "value": 0.0, "main": -1.0})
                    g["value"] += h["value"]
                    if h["value"] > g["main"]:
                        g.update(main=h["value"], name="Cash at broker" if mp.is_cash(h["isin"]) else h["short_name"] or h["scheme"])
            for k, g in groups.items():
                i = f"{r['portfolio']}|{k}"
                items.append({"id": i, "name": g["name"], "who": person_of(self.D, r["portfolio"]), "port": r["portfolio"],
                              "value": round(g["value"], 2), "mine": r["portfolio"] in sc["ports"]})
                flows[i] = (r["flows_by_group"].get(k, []), r["group_end"].get(k, r["end"]))
        ports = {r["portfolio"] for r in self.r["results"]}
        for o in self.r["others"]:
            p = o["portfolio"]
            items.append({"id": f"other|{p}|{o['name']}", "name": o["name"], "who": person_of(self.D, p) if p in ports else p, "port": "",
                          "value": o["value"], "mine": sc["id"] == "all" or p in sc["ports"] or p == sc["label"]})
        items.sort(key=lambda x: (-x["value"], x["name"]))
        out = []
        for g in saved["goals"]:
            mine = [x for x in items if saved["of"].get(x["id"]) == g["id"]]
            value = sum(x["value"] for x in mine)
            fl = sorted(f for x in mine for f in flows.get(x["id"], ([],))[0])
            tracked = [x for x in mine if flows.get(x["id"], ([],))[0]]
            worth, end = sum(x["value"] for x in tracked), max((flows[x["id"]][1] for x in tracked), default=None)
            years = (dt.date(g["year"], 12, 31) - dt.date.today()).days / 365.25 if g["year"] else None
            need = (g["target"] / value) ** (1 / years) - 1 if g["target"] and years and years > 0 and 0 < value < g["target"] else None
            bench = {}
            for n, s in series.items():
                b = mp.pme(fl, end, s) if fl else None
                if b:
                    bench[n] = {"value": round(b[0], 2), "xirr": b[1]}
            out.append({**g, "value": round(value, 2), "count": len(mine), "mine": any(x["mine"] for x in mine), "need": need,
                        "over": years is not None and years <= 0, "worth": round(worth, 2),
                        "xirr": mp.xirr1y(fl + [(end, worth)]) if fl else None, "bench": bench})
        known = {g["id"] for g in saved["goals"]}
        for x in items:
            x["goal"] = saved["of"].get(x["id"], "") if saved["of"].get(x["id"]) in known else ""
        return {"list": out, "items": items}

    def view(self, scope: str) -> dict:
        if not self.r:
            return {}
        sc = next((s for s in self.scopes() if s["id"] == scope), self.scopes()[0])
        res = [r for r in self.r["results"] if r["portfolio"] in sc["ports"]]
        if not res:
            return {}
        everyone = sc["id"] == "all"
        end, value = max(r["end"] for r in res), sum(r["value"] for r in res)
        flows = sorted(f for r in res for f in r["flows"])
        others = [o for o in self.r["others"] if everyone or o["portfolio"] in sc["ports"] or o["portfolio"] == sc["label"]]
        series = all_series(self.D)

        merged = {}
        for r in res:
            for h in r["rows"]:
                m = merged.setdefault(h["group"], {"names": [], "ports": [], "value": 0.0, "units": 0.0, "invested": 0.0,
                                                   "withdrawn": 0.0, "gain": 0.0, "open": False, "keys": set(),
                                                   "flows": [], "end": dt.date.min, "price": None, "price_date": None,
                                                   "source": "", "cls": "", "basket": "", "cash": False, "main": -1.0, "parts": {}})
                if r["portfolio"] not in m["ports"]:
                    m["ports"].append(r["portfolio"])
                    m["flows"] += r["flows_by_group"].get(h["group"], [])
                    m["end"] = max(m["end"], r["group_end"].get(h["group"], end))
                for k in ("value", "invested", "withdrawn", "gain"):
                    m[k] += h[k]
                m["units"] += h["units"] if h["open"] else 0.0
                m["open"] |= bool(h["open"])
                m["keys"].add(h["isin"])
                if h["open"] and h["isin"].startswith("IBKR:"):
                    x = m["parts"].setdefault(h["isin"], {"symbol": h["isin"].split(":", 1)[1], "units": 0.0, "price": h["nav"]})
                    x["units"] = round(x["units"] + h["units"], 4)
                m["cash"] |= mp.is_cash(h["isin"])
                if h["value"] > m["main"]:
                    m.update(main=h["value"], price=h["nav"], price_date=h["nav_date"], source=h["nav_source"],
                             cls=h["asset_class"], basket=h["basket"], name=h["short_name"] or h["scheme"], key=h["isin"],
                             short=h["short_name"])
        holdings = []
        for g, m in merged.items():
            fl, first = m["flows"], min((d for d, _ in m["flows"]), default=None)
            bench = {}
            for n, s in series.items():
                b = mp.pme(fl, m["end"], s) if fl and not m["cash"] else None
                if b:
                    bench[n] = {"value": round(b[0], 2), "xirr": b[1], "ks": mp.ks_pme(fl, m["end"], m["value"], s)}
            holdings.append({"id": g, "key": m["key"], "name": m["name"], "short": m["short"], "ports": m["ports"], "open": m["open"], "cash": m["cash"],
                             "units": round(m["units"], 4), "value": round(m["value"], 2), "invested": round(m["invested"], 2),
                             "withdrawn": round(m["withdrawn"], 2), "gain": round(m["gain"], 2), "cls": m["cls"],
                             "basket": m["basket"], "price": m["price"],
                             "price_date": m["price_date"].isoformat() if m["price_date"] else "", "source": m["source"],
                             "merged": len(m["keys"]) > 1, "parts": list(m["parts"].values()) if len(m["parts"]) > 1 else [], "first": first.isoformat() if first else "",
                             "xirr": None if m["cash"] else mp.xirr1y(fl + ([(m["end"], m["value"])] if m["value"] else [])),
                             "bench": bench})
        holdings.sort(key=lambda h: (not h["open"], -h["value"], h["name"]))

        eq_flows = [f for r in res for f in r["flows_equity"]]
        eq_value = sum(r["value_equity"] for r in res)
        benches = []
        for n, s in series.items():
            row = {"name": n, "fund": n == mp.INDEX_FUND, "from": s[0][0].isoformat(), "to": s[-1][0].isoformat(),
                   "gaps": [[a.isoformat(), b.isoformat()] for (a, _), (b, _) in zip(s, s[1:]) if (b - a).days > 10]}
            for tag, fl, v in (("all", flows, value), ("equity", eq_flows, eq_value)):
                b = mp.pme(fl, end, s) if fl else None
                row[tag] = {"actual": round(v, 2), "actual_xirr": mp.xirr1y(fl + [(end, v)]), "value": round(b[0], 2),
                            "xirr": b[1], "ks": mp.ks_pme(fl, end, v, s)} if b else None
            row["starts_late"] = bool(flows) and s[0][0] > flows[0][0]
            row["stale"] = (end - s[-1][0]).days > 7
            benches.append(row)

        baskets, classes = defaultdict(float), defaultdict(float)
        for r in res:
            for h in r["rows"]:
                if h["open"]:
                    baskets[h["basket"] or "?"] += h["value"]
                    classes[h["asset_class"] or "?"] += h["value"]
        for o in others:
            baskets[o["basket"] or "?"] += o["value"]
            classes[o["asset_class"] or "?"] += o["value"]
        fy = {}
        for r in res:
            for t in self.r["txs"][r["portfolio"]]:
                cf, ext, _ = mp.cash_flow(t)
                if cf and ext:
                    y, m = int(t["date"][:4]), int(t["date"][5:7])
                    fy.setdefault(y + 1 if m >= 4 else y, [0.0, 0.0])[0 if cf < 0 else 1] += abs(cf)
        persons = defaultdict(float)
        for r in res:
            persons[person_of(self.D, r["portfolio"])] += r["value"]
        for o in others:
            p = o["portfolio"]
            persons[(person_of(self.D, p) if p in sc["ports"] else p) or "Nobody in particular"] += o["value"]
        inv, wd = sum(r["invested"] for r in res), sum(r["withdrawn"] for r in res)
        return {"scope": sc["id"], "label": sc["label"], "end": end.isoformat(), "value": round(value, 2),
                "other_value": round(sum(o["value"] for o in others), 2), "others": others,
                "invested": round(inv, 2), "withdrawn": round(wd, 2), "gain": round(value + wd - inv, 2),
                "xirr": mp.xirr1y(flows + [(end, value)]),
                "xirr_current": mp.xirr1y([f for r in res for f in r["flows_current"]] + [(end, value)]),
                "first": flows[0][0].isoformat() if flows else "", "holdings": holdings, "bench": benches,
                "baskets": {k: round(v, 2) for k, v in sorted(baskets.items())},
                "classes": {k: round(v, 2) for k, v in sorted(classes.items(), key=lambda x: -x[1])},
                "goals": self.goals(sc, series),
                "persons": {k: round(v, 2) for k, v in persons.items()},
                "fy": [[k, round(v[0]), round(v[1])] for k, v in sorted(fy.items())],
                "curve": self.curve(res, series), "history": self.history(sc)}

    def history(self, sc) -> list:
        f = self.D / "history.csv"
        rows = mp.read_csv(f) if f.exists() else []
        days = defaultdict(dict)
        for r in rows:
            if r["portfolio"] in sc["ports"]:
                days[r["date"]][r["portfolio"]] = (float(r["value"]), float(r["net_in"]))
        full = [d for d in sorted(days) if len(days[d]) == len(sc["ports"])]
        return [[d, round(sum(v for v, _ in days[d].values())), round(sum(n for _, n in days[d].values()))] for d in full]

    def curve(self, res, series) -> dict | None:
        """Month-end value of the mutual funds from real past NAVs. Funds without NAV history, and
        all shares, are left out of every line and named, never estimated."""
        hist, missing, txs = {}, set(), []
        for r in res:
            for h in r["rows"]:
                k = h["isin"]
                if k.startswith("IBKR:"):
                    missing.add("shares")
                    continue
                code = h["amfi"] or (self.r["navs"].get(k) or {}).get("amfi", "")
                f = self.D / "nav_history" / f"{code}.csv"
                if code and f.exists():
                    if k not in hist:
                        with open(f, newline="", encoding="utf-8") as fh:
                            hist[k] = [(dt.date.fromisoformat(a), float(b)) for a, b in csv.reader(fh)]
                else:
                    missing.add(h["short_name"] or h["scheme"])
            txs += [t for t in self.r["txs"][r["portfolio"]]]
        for k in [k for k in hist if min((t["date"] for t in txs if t["isin"] == k), default="9") < hist[k][0][0].isoformat()]:
            missing.add(next(h["short_name"] or h["scheme"] for r in res for h in r["rows"] if h["isin"] == k))
            del hist[k]
        txs = sorted((t for t in txs if t["isin"] in hist), key=lambda t: t["date"])
        if not txs:
            return None
        end = min(max(r["end"] for r in res), max(s[-1][0] for s in hist.values()))
        d = dt.date.fromisoformat(txs[0]["date"])
        months = []
        while True:
            d = (d.replace(day=1) + dt.timedelta(days=32)).replace(day=1)
            m = d - dt.timedelta(days=1)
            if m >= end:
                months.append(end)
                break
            months.append(m)
        units, flows, i, pts = defaultdict(float), [], 0, []
        for m in months:
            while i < len(txs) and txs[i]["date"] <= m.isoformat():
                units[txs[i]["isin"]] += txs[i]["units"] or 0.0
                cf = mp.cash_flow(txs[i])[0]
                if cf:
                    flows.append((dt.date.fromisoformat(txs[i]["date"]), cf))
                i += 1
            val = 0.0
            for k, u in units.items():
                if u > 0.0005:
                    val += u * hist[k][bisect.bisect_right(hist[k], (m, float("inf"))) - 1][1]
            row = [m.isoformat(), round(val), round(-sum(c for _, c in flows))]
            for s in series.values():
                b = mp.pme(flows, m, s) if s[-1][0] >= m - dt.timedelta(days=10) else None
                row.append(round(b[0]) if b else None)
            pts.append(row)
        return {"points": pts, "index": list(series), "missing": sorted(missing)}

    # ------------------------------------------------------------------- checks
    def checks(self) -> list[dict]:
        out, D = [], self.D
        if self.error:
            out.append({"level": "bad", "text": self.error})
        if not self.r:
            return out
        today = dt.date.today()
        for p, i in self.r["infos"].items():
            if i.get("source") == "IBKR" and not i.get("app_book"):
                if "foreign" not in i:  # imported before 0.7.2, when pounds and dollars were taken for rupees
                    if self.foreign_before(p, i):
                        out.append({"level": "bad", "text": f"{p}: this statement holds trades in {' and '.join(sorted(self.fx[p]))}, and an older version "
                                                           "read them as rupees, so its figures are wrong. Remove the portfolio, or import the statement again."})
                elif i["foreign"]:
                    out.append({"level": "warn", "text": f"{p}: {sum(i['foreign'].values())} trades or transfers in {' and '.join(sorted(i['foreign']))} are not counted. "
                                                         "SameMoney works in rupees only. You can add today's value of those holdings in rupees under Add data."})
            to = mp.statement_date(i.get("period_to", ""))
            if i.get("app_book"):
                for k, d, u in short_positions(self.r["txs"][p]):
                    out.append({"level": "bad", "text": f"{p}: {k} goes to {u:g} on {d:%d %b %Y}. More was sold than bought, so an "
                                                       "earlier purchase, a split or a bonus is missing."})
            elif to and (today - to).days > 45:
                out.append({"level": "warn", "text": f"{p}: statement ends {to:%d %b %Y}, {(today - to).days} days ago. "
                                                    "Anything since then is missing; import a newer one."})
        for r in self.r["results"]:
            for h in r["rows"]:
                if h["open"] and not h["nav"]:
                    new = any(x["symbol"] == h["isin"].split(":", 1)[-1] and x["group_with"] for x in recorded(D, r["portfolio"]))
                    out.append({"level": "bad", "text": f"{h['scheme']}: no price, so it counts as zero."
                                + (" Shares from a demerger have none until they are listed, usually one to three months later. "
                                   "If they are trading already, refresh prices." if new else "")})
                elif h["open"] and h["nav_source"] == "CAS" and (today - h["nav_date"]).days <= 4:
                    continue
                elif h["open"] and h["nav_source"] not in ("AMFI", "NSE", "cash", "manual", "AMFI (cached)", "NSE (cached)"):
                    out.append({"level": "warn", "text": f"{h['short_name'] or h['scheme']}: priced from the {h['nav_source']} of "
                                                        f"{h['nav_date']:%d %b %Y}, not a current price. Refresh prices, or "
                                                        + ("check its NSE symbol." if h["isin"].startswith("IBKR:") else "check its ISIN.")})
                elif h["open"] and (today - h["nav_date"]).days > 7:
                    out.append({"level": "warn", "text": f"{h['short_name'] or h['scheme']}: last price is from {h['nav_date']:%d %b %Y}."})
        for line in self.log.splitlines():
            if line.startswith("!!") and re.search(r"history ignored|counted twice|MISC with|workbook|Falling back|FAILED", line):
                out.append({"level": "warn", "text": line.strip("! ")})
        seen, uniq = set(), []
        for c in out:
            if c["text"] not in seen:
                seen.add(c["text"])
                uniq.append(c)
        return uniq

    def foreign_before(self, p, info) -> dict:
        """Other currencies in the statements kept from an earlier import; looked up once."""
        if p not in self.fx:
            files = sorted((self.D / "ibkr" / (info.get("account") or p)).glob("*.csv"))
            try:
                self.fx[p] = mp.rupees_only(src.read_ibkr_csv(files)[0])[1] if files else {}
            except Exception:
                self.fx[p] = {}
        return self.fx[p]

    def actions(self) -> dict:
        """What the corporate-actions screen shows: gaps per stock, and splits/bonuses to record."""
        if not self.r:
            return {"stocks": [], "proposals": [], "recorded": [], "ask": []}
        D = self.D
        eq_map = mp.load_eq_map(D)
        with contextlib.redirect_stdout(io.StringIO()):
            acts = mp.load_corporate_actions(D, [])
        now = mp.load_symbol_changes(D)
        acts = [{**a, "symbol": now.get(a["symbol"], a["symbol"])} for a in acts]
        cover, today, stocks, props, done, ask, nse = mp.ca_coverage(D, acts), dt.date.today(), {}, [], [], {}, nse_names(D)
        for p, i in self.r["infos"].items():
            if i.get("source") != "IBKR":
                continue
            txs, fmap = self.r["txs"][p], mp.load_fund_map(D)
            props += proposals(D, p, txs, acts, eq_map)
            done += [{k: r[k] for k in ("i", "date", "symbol", "units", "group_with", "note")} | {"portfolio": p} for r in recorded(D, p)]
            short = {k for k, _, _ in short_positions(txs)}
            res = next((r["rows"] for r in self.r["results"] if r["portfolio"] == p), [])
            for h in res:
                m = eq_map.get(h["isin"])
                if not m or mp.is_cash(h["isin"]) or fmap.get(h["isin"], {}).get("asset_class") not in mp.EQUITY_CLASSES:
                    continue
                x = ask.setdefault(m["nse_symbol"], {"symbol": m["nse_symbol"], "name": m["name"] or nse.get(m["nse_symbol"], ""), "why": ""})
                if h["scheme"] in short or m["symbol"] in short:
                    x["why"] = "more was sold than bought"
                elif h["open"] and nse and m["nse_symbol"] not in nse:
                    x["why"] = "NSE's latest price file doesn't have this symbol"
            for k in {t["isin"] for t in txs}:
                if mp.is_cash(k) or k not in eq_map or fmap.get(k, {}).get("asset_class") not in mp.EQUITY_CLASSES:
                    continue
                buys = [t["date"] for t in txs if t["isin"] == k and (t["units"] or 0) > 0]
                if not buys:
                    continue
                held = sum(t["units"] or 0 for t in txs if t["isin"] == k) > 1e-9
                a = dt.date.fromisoformat(min(buys))
                b = today if held else dt.date.fromisoformat(max(t["date"] for t in txs if t["isin"] == k))
                s = eq_map[k]["nse_symbol"]
                gaps = mp.uncovered(cover.get(s, []), a, b)
                o = stocks.setdefault(s, {"symbol": s, "name": eq_map[k]["name"] or s, "held": False, "gaps": []})
                o["held"] |= held
                o["gaps"] += [[x.isoformat(), y.isoformat()] for x, y in gaps if [x.isoformat(), y.isoformat()] not in o["gaps"]]
        for x in props:
            if x["units"] is None and not x["adds"] and x["kind"] != "renamed":
                m = eq_map.get(f"IBKR:{x['symbol']}", {}).get("nse_symbol", x["symbol"])
                ask.setdefault(m, {"symbol": m, "name": "", "why": ""})["why"] = f"NSE's text on {day(x['date'])} doesn't say enough"
        f = D / "symbol_changes.csv"
        done += [{"i": i, "date": r["date"], "symbol": r["old"], "units": 0, "group_with": "", "note": f"{r['old']} is now {r['new']}", "portfolio": ""}
                 for i, r in enumerate(mp.read_csv(f) if f.exists() else [])]
        return {"stocks": sorted(stocks.values(), key=lambda s: (not s["gaps"], s["symbol"])), "proposals": props,
                "recorded": sorted(done, key=lambda r: r["date"], reverse=True),
                "ask": sorted(ask.values(), key=lambda x: (not x["why"], x["symbol"]))}

    def state(self) -> dict:
        D, ports = self.D, []
        for p in mp.portfolios_in(D):
            i = json.loads((D / f"{p}_info.json").read_text(encoding="utf-8"))
            to, meta = mp.statement_date(i.get("period_to", "")), book_meta(D, p)
            ports.append({"name": p, "person": person_of(D, p), "pan": people(D).get(p, {}).get("pan", ""),
                          "kind": ("trades" if meta else "ibkr" if i.get("source") == "IBKR" else "cas"),
                          "holds": meta.get("kind", ""), "to": to.isoformat() if to else "", "broker": meta.get("broker", ""),
                          "files": [{"file": f, "rows": len(b), "from": b[0]["date"] if b else "", "to": b[-1]["date"] if b else ""}
                                    for f, b in read_batches(D, p).items()] if meta else []})
        manual = [{**t, "portfolio": p["name"], "i": n} for p in ports if p["kind"] == "trades"
                  for n, t in enumerate(read_batches(D, p["name"]).get("manual.csv", []))]
        return {"scopes": [{k: v for k, v in s.items() if k != "ports"} for s in self.scopes()] if ports else [],
                "portfolios": ports, "people": sorted({p["person"] for p in ports}), "checks": self.checks(),
                "actions": self.actions(), "manual": manual, "others": mp.load_other_assets(D) if D.exists() else [], "version": __version__, "hidden": Tabs.hidden,
                "prices_at": settings(D).get("prices_at", ""), "data_dir": str(D), "art": load_art(D),
                "nav_history": len(list((D / "nav_history").glob("*.csv"))) if (D / "nav_history").is_dir() else 0,
                "workbook": str(self.r["status"]["workbook"]) if self.r else "", "demo": DEMO,
                **(self.sets.describe(self.set_id) if self.sets else {})}


def nse_names(D: Path) -> dict:
    """symbol -> name from the latest NSE price file; empty until prices have been refreshed once."""
    f = D / "nse_symbols.csv"
    return {r["symbol"]: r["name"] for r in mp.read_csv(f)} if f.exists() else {}


def short_positions(txs):
    """[(symbol, first date below zero, units)]: more sold than was ever bought."""
    by, out = defaultdict(list), []
    for t in txs:
        if t["units"]:
            by[t["isin"]].append((t["date"], -(t["units"] or 0), t))
    for k, rows in by.items():
        run, day = 0.0, defaultdict(float)
        for d, _, t in rows:
            day[d] += t["units"]
        for d in sorted(day):
            run += day[d]
            if run < -1e-6:
                out.append((rows[0][2]["scheme"], dt.date.fromisoformat(d), run))
                break
    return out


DEMO = False


# ============================================================== what the page can do ====
class Api:
    def __init__(self, book: Book):
        self.b, self.D = book, book.D

    def changed(self, **out):
        self.b.run(offline=True)
        return {"ok": True, **out, "state": self.b.state()}

    # ---- separate sets -----------------------------------------------------------
    def new_set(self, q):
        if DEMO:
            raise UserError("The demo has no separate sets.")
        return {"ok": True, "set": self.b.sets.new(q.get("name"), bool(q.get("copy")))}

    def forget_set(self, q):
        """Only takes it off the list. The folder and everything in it stay."""
        self.b.sets.forget(str(q["id"]))
        return {"ok": True}

    # ---- files -------------------------------------------------------------------
    def upload(self, name: str, blob: bytes) -> dict:
        """Work out what a dropped file is. Files that need nothing more are filed at once."""
        name = Path(name.replace("\\", "/")).name or "file"
        low = name.lower()
        tok = secrets.token_urlsafe(12)
        if blob[:5] == b"%PDF-":
            self.keep(tok, kind="cas", name=name, blob=blob)
            return {"token": tok, "kind": "cas", "name": name, "locked": b"/Encrypt" in blob}
        if low.endswith((".xlsx", ".xlsm")) or blob[:2] == b"PK":
            rows = read_table(name if low.endswith((".xlsx", ".xlsm")) else name + ".xlsx", blob)
            return self.preview_trades(tok, name, rows)
        if low.endswith(".xls"):
            raise UserError(f"{name} is the old Excel format. Open it and save it as .xlsx or .csv first.")
        rows = read_table(name, blob)
        if not any(any(c.strip() for c in r) for r in rows):
            raise UserError(f"{name} is empty.")
        head = [KEY(c) for c in next(r for r in rows if any(c.strip() for c in r))]
        if rows[0][:1] == ["Statement"] or re.search(r"U\d+_\d{8}_\d{8}", name):
            self.keep(tok, kind="ibkr", name=name, blob=blob)
            m = re.search(r"(U\d+)_\d{8}_\d{8}", name)
            acct = m[1] if m else ""
            known = next((p for p in mp.portfolios_in(self.D) if acct and json.loads(
                (self.D / f"{p}_info.json").read_text(encoding="utf-8")).get("account") == acct), "")
            return {"token": tok, "kind": "ibkr", "name": name, "account": acct, "portfolio": known}
        if "purpose" in head and any(h.startswith("exdate") for h in head):
            backup(self.D)
            folder = self.D / "corporate_actions"
            folder.mkdir(parents=True, exist_ok=True)
            ours = name if name.startswith("CF-CA-") and low.endswith(".csv") else f"corporate_actions_{Path(name).stem}.csv"
            (folder / re.sub(r"[^\w.\- ]", "_", ours)).write_bytes(blob)
            n = len(src.read_ca_csv(folder / re.sub(r"[^\w.\- ]", "_", ours)))
            return self.changed(kind="actions", name=name, rows=n)
        flat = "".join(head)
        if "date" in head and ("totalreturn" in flat or "tri" in head or "indexname" in flat):
            self.D.mkdir(parents=True, exist_ok=True)
            backup(self.D)
            got = file_index(self.D, name, blob)
            if got.get("ask_index"):
                self.keep(tok, kind="index", name=name, blob=blob)
                return {"token": tok, "kind": "index", "name": name}
            return self.changed(kind="index_done", name=name, **got)
        return self.preview_trades(tok, name, rows)

    def keep(self, tok, **what):
        while len(self.b.pending) > 12:
            self.b.pending.pop(next(iter(self.b.pending)))
        self.b.pending[tok] = what

    def held(self, tok, kind):
        w = self.b.pending.get(tok)
        if not w or w["kind"] != kind:
            raise UserError("That file is no longer in memory. Add it again.")
        return w

    def preview_trades(self, tok, name, rows, header=None, cols=None, order=None, holds=None) -> dict:
        if header is None:
            header, cols = find_header(rows)
            if header < 0:  # not recognised: let the person map the widest early row
                header = max(range(min(len(rows), 30)), key=lambda i: sum(bool(c.strip()) for c in rows[i]))
                cols = {}
        body = rows[header + 1:]
        if order is None and "date" in cols:
            order = date_order([r[cols["date"]] for r in body if len(r) > cols["date"]])
        if holds is None:
            isins = [r[cols["isin"]].strip().upper() for r in body if "isin" in cols and len(r) > cols["isin"]]
            sym = "symbol" in cols and any(len(r) > cols["symbol"] and r[cols["symbol"]].strip() for r in body)
            holds = "funds" if isins and not sym and sum(i.startswith("INF") for i in isins) > len(isins) / 2 else "shares"
        self.keep(tok, kind="trades", name=name, rows=rows)
        ready = {"date", "qty"} <= set(cols) and ({"price", "amount"} & set(cols)) and ({"symbol", "isin"} & set(cols))
        got = parse_trades(rows, header, cols, (order or "dmy").rstrip("?"), holds, mp.load_eq_map(self.D)) if ready else {
            "trades": [], "skipped": []}
        t = got["trades"]
        guess = next((b for b in ("Zerodha", "Groww", "Upstox", "Fyers", "ICICI", "HDFC", "Kotak", "Angel", "Dhan", "Kuvera")
                      if b.lower() in name.lower()), "")
        heads = {KEY(c) for c in rows[header]}
        if not guess:
            guess = ("Zerodha" if {"orderexecutiontime", "tradeid", "series"} <= heads else
                     "Upstox" if {"tradenum", "scripname"} <= heads else
                     "Groww" if {"executiondateandtime", "stockname"} <= heads else "")
        return {"token": tok, "kind": "trades", "name": name, "header": header, "headings": rows[header][:40], "cols": cols,
                "sample": [r[:40] for r in body[:3]], "order": order or "dmy", "holds": holds, "ready": bool(ready),
                "count": len(t), "sells": sum(x["side"] == "sell" for x in t), "from": min((x["date"] for x in t), default=""),
                "to": max((x["date"] for x in t), default=""), "bought": round(sum(x["amount"] for x in t if x["side"] == "buy"), 2),
                "sold": round(sum(x["amount"] for x in t if x["side"] == "sell"), 2), "has_fees": "fees" in cols,
                "skipped": got["skipped"][:200], "skipped_count": len(got["skipped"]),
                "foreign": sum(x["why"].startswith(FOREIGN) for x in got["skipped"]), "first": t[:5], "broker": guess}

    def remap(self, q):
        w = self.held(q["token"], "trades")
        width = len(w["rows"][q["header"]])
        cols = {k: int(v) for k, v in q["cols"].items() if k in SYN and v not in ("", None) and 0 <= int(v) < width}
        return self.preview_trades(q["token"], w["name"], w["rows"], int(q["header"]), cols,
                                   q.get("order") if q.get("order") in ("dmy", "mdy", "ymd") else None,
                                   q.get("holds") if q.get("holds") in ("shares", "funds") else None)

    def import_trades(self, q):
        w, p = self.held(q["token"], "trades"), clean_name(q["portfolio"])
        cols = {k: int(v) for k, v in q["cols"].items() if k in SYN and v not in ("", None)}
        kind = "funds" if q.get("holds") == "funds" else "shares"
        got = parse_trades(w["rows"], int(q["header"]), cols, q["order"].rstrip("?"), kind, mp.load_eq_map(self.D))
        if not got["trades"]:
            raise UserError("There are no trades to import in this file.")
        self.D.mkdir(parents=True, exist_ok=True)
        backup(self.D)
        if not (self.D / f"{p}_info.json").exists() or book_meta(self.D, p):
            set_person(self.D, p, q.get("person"))
        stem = re.sub(r"[^\w\-]", "_", Path(w["name"]).stem)[:50]
        r = add_trades(self.D, p, (q.get("broker") or "Broker").strip()[:30], kind, got["trades"], f"{dt.date.today()}_{stem}.csv")
        self.b.pending.pop(q["token"], None)
        return self.changed(**r, skipped=len(got["skipped"]), portfolio=p)

    def drop_file(self, q):
        p, f = clean_name(q["portfolio"]), Path(q["file"]).name
        path = book_dir(self.D, p) / f
        if path.suffix != ".csv" or not path.exists():
            raise UserError("That import is no longer there.")
        backup(self.D)
        path.unlink()
        rebuild_book(self.D, p)
        return self.changed()

    def open_cas(self, q):
        """Read the PDF and say whose folios are in it; nothing is stored yet."""
        w = self.held(q["token"], "cas")
        tmp = self.D / f"tmp_{secrets.token_hex(4)}.pdf"
        self.D.mkdir(parents=True, exist_ok=True)
        tmp.write_bytes(w["blob"])
        try:
            import casparser
        except ImportError:
            tmp.unlink(missing_ok=True)
            raise UserError("casparser is not installed. Start the app with its start file, or with uv.")
        seen, real = {}, casparser.read_cas_pdf

        def spy(*a, **k):
            seen["data"] = real(*a, **k)
            return seen["data"]

        casparser.read_cas_pdf = spy
        try:
            with quiet():
                txs, schemes, info = src.read_cas(tmp, "?", q.get("password") or "")
        except UserError as e:
            msg = str(e).replace(tmp.name, w["name"])
            raise UserError("Wrong password. Use the one you set when you asked for this CAS." if msg.startswith("Wrong") else msg)
        except AttributeError:
            raise UserError(f"{w['name']} is not a CAMS/KFintech CAS. A demat CAS (NSDL or CDSL) has no purchase history.")
        except Exception as e:
            raise UserError(f"{w['name']} could not be read as a CAMS/KFintech CAS ({type(e).__name__}).")
        finally:
            casparser.read_cas_pdf = real
            tmp.unlink(missing_ok=True)
        info["source_file"] = w["name"]
        data = seen["data"]
        pan_of, holder = {}, {}
        for fo in data.folios:
            pan = (fo.PAN or "").upper()
            pan_of[(str(fo.folio).replace(" ", ""), fo.amc)] = pan
            if fo.name:
                holder.setdefault(pan, fo.name)
        who = {(s["folio"], s["amc"]): pan_of.get((s["folio"], s["amc"]), "") for s in schemes}
        pans = sorted({x for x in who.values() if x}) or [""]
        if len(pans) == 1:  # folios without a printed PAN belong to the only investor there is
            who = {k: pans[0] for k in who}
        elif "" in who.values():
            pans.append("")
        w.update(txs=txs, schemes=schemes, info=info, who=who, pans=pans)
        known = {}
        for p in mp.portfolios_in(self.D):
            f = self.D / f"{p}_schemes.csv"
            if f.exists() and not book_meta(self.D, p):
                known[p] = {(r["folio"], r["isin"]) for r in mp.read_csv(f)}
        groups = []
        for pan in pans:
            mine = [s for s in schemes if who[(s["folio"], s["amc"])] == pan]
            keys = {(s["folio"], s["isin"]) for s in mine}
            old = max(known, key=lambda p: len(known[p] & keys), default="")
            old = old if old and known[old] & keys else ""
            groups.append({"pan": mask_pan(pan), "funds": len({s["isin"] for s in mine}), "portfolio": old,
                           "holder": (person_of(self.D, old) if old else (holder.get(pan) or (info["investor"] if len(pans) == 1 else "")).title()),
                           "rows": sum(who[(t["folio"], t["amc"])] == pan for t in txs)})
        return {"kind": "cas_open", "token": q["token"], "name": w["name"], "from": info["period_from"], "to": info["period_to"],
                "groups": groups}

    def import_cas(self, q):
        w = self.held(q["token"], "cas")
        if "txs" not in w:
            raise UserError("Open the PDF with its password first.")
        names = [clean_name(g["portfolio"]) for g in q["groups"]]
        if len(names) != len(w["pans"]) or len(set(names)) != len(names):
            raise UserError("Each PAN needs a portfolio name of its own.")
        for p in names:
            if book_meta(self.D, p):
                raise UserError(f"'{p}' holds trades from a broker file. Use another name for the CAS.")
            f = self.D / f"{p}_info.json"
            if f.exists() and json.loads(f.read_text(encoding="utf-8")).get("source") == "IBKR":
                raise UserError(f"'{p}' is a broker portfolio. Use another name for the CAS.")
        backup(self.D)
        rows = 0
        for pan, p, g in zip(w["pans"], names, q["groups"]):
            mine = lambda r, pan=pan: w["who"][(r["folio"], r["amc"])] == pan  # noqa: E731
            txs = [{**t, "portfolio": p} for t in w["txs"] if mine(t)]
            schemes = [{**s, "portfolio": p} for s in w["schemes"] if mine(s)]
            info = {**w["info"], "portfolio": p}
            if len(names) > 1 and g.get("person"):
                info["investor"] = g["person"]
            old = self.D / f"{p}_transactions.csv"
            if old.exists() and not q.get("force"):
                first = min((t["date"] for t in mp.read_csv(old)), default="")
                if first and txs and min(t["date"] for t in txs) > first:
                    raise UserError(f"This CAS starts later than the one already in '{p}' ({first}), so importing it would drop "
                                    "the earlier years. Ask for a CAS from your first investment onwards.")
            with quiet():
                mp.import_cas(Path(w["name"]), p, self.D, parsed=(txs, schemes, info))
            set_person(self.D, p, g.get("person"), pan)
            rows += len(txs)
        self.b.pending.pop(q["token"], None)
        return self.changed(added=rows, portfolio=", ".join(names))

    def import_ibkr(self, q):
        toks = [self.held(t, "ibkr") for t in q["tokens"]]
        p = clean_name(q["portfolio"])
        if book_meta(self.D, p) or ((self.D / f"{p}_info.json").exists() and json.loads(
                (self.D / f"{p}_info.json").read_text(encoding="utf-8")).get("source") != "IBKR"):
            raise UserError(f"'{p}' already holds something else. Use another name for the IBKR account.")
        m = re.search(r"(U\d+)_\d{8}_\d{8}", toks[0]["name"])
        self.D.mkdir(parents=True, exist_ok=True)
        backup(self.D)
        folder = self.D / "ibkr" / (m[1] if m else p)
        folder.mkdir(parents=True, exist_ok=True)
        for w in toks:
            (folder / re.sub(r"[^\w.\- ]", "_", w["name"])).write_bytes(w["blob"])
        with quiet() as buf:
            mp.import_ibkr(sorted(folder.glob("*.csv")), p, self.D)
        set_person(self.D, p, q.get("person"))
        for t in q["tokens"]:
            self.b.pending.pop(t, None)
        return self.changed(portfolio=p, notes=[x.strip("! ") for x in buf.getvalue().splitlines() if "!!" in x])

    def name_index(self, q):
        w = self.held(q["token"], "index")
        if not index_slug(q.get("index", "")):
            raise UserError("Say which index this is, for example NIFTY 500.")
        got = file_index(self.D, w["name"], w["blob"], q["index"])
        self.b.pending.pop(q["token"], None)
        return self.changed(kind="index_done", name=w["name"], **got)

    def remove_portfolio(self, q):
        """Take a whole portfolio out. Its files are zipped into app_backups/removed first."""
        p = clean_name(q["portfolio"])
        if p not in mp.portfolios_in(self.D):
            raise UserError("No such portfolio.")
        names = ("_transactions.csv", "_schemes.csv", "_info.json", "_adjustments.csv", "_dividends.csv", "_dividends_auto.csv",
                 "_history.csv")
        files = [self.D / f"{p}{n}" for n in names] + [self.D / f"holdings_{p}.csv", *book_dir(self.D, p).glob("*")]
        files = [f for f in files if f.is_file()]
        backup(self.D)
        out = self.D / "app_backups" / "removed" / f"{p}_{dt.datetime.now():%Y%m%d_%H%M%S}.zip"
        out.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for f in files:
                z.write(f, f.relative_to(self.D).as_posix())
        for f in files:
            f.unlink()
        with contextlib.suppress(OSError):
            book_dir(self.D, p).rmdir()
        g = load_goals(self.D)
        if any(k.startswith(p + "|") for k in g["of"]):
            save_goals(self.D, {**g, "of": {k: v for k, v in g["of"].items() if not k.startswith(p + "|")}})
        who = people(self.D)
        if who.pop(p, None):
            (self.D / "app_people.json").write_text(json.dumps(who, indent=1, ensure_ascii=False), encoding="utf-8")
        return self.changed(saved=str(out))

    def set_fund(self, q):
        """Short name, asset class and basket of one holding, kept in fund_map.csv."""
        fmap = mp.load_fund_map(self.D)
        if q["id"] not in fmap:
            raise UserError("That holding is no longer there.")
        if q.get("cls") not in ("", *mp.CLASS_ORDER) or q.get("basket") not in ("", "1", "2", "3"):
            raise UserError("Pick a class and a basket from the lists.")
        backup(self.D)
        fmap[q["id"]].update(short_name=re.sub(r"\s+", " ", q.get("name") or "").strip()[:60], asset_class=q["cls"], basket=q["basket"])
        mp.write_csv(self.D / "fund_map.csv", list(fmap.values()), mp.FUND_MAP_FIELDS)
        return self.changed()

    # ---- pictures ---
    def set_art(self, q):
        i, kind = str(q.get("id")), q.get("kind")
        if i not in {s["id"] for s in self.b.scopes()}:
            raise UserError("That portfolio is no longer there.")
        if kind == "own":
            new = {"kind": "own", "data": check_picture(str(q.get("data")))}
        elif kind == "art":
            new = {"kind": "art", "n": max(0, int(num(q.get("n")) or 0)) % 100000}
        elif kind == "none":
            new = {"kind": "none"}
        else:
            raise UserError("Choose a design, a picture of your own, or none.")
        save_art(self.D, {**load_art(self.D), i: new})
        return {"ok": True, "state": self.b.state()}

    # ---- goals ---
    def set_goal(self, q):
        """Add or change a goal. `items` is the full list of its holdings; one that was in another goal moves here."""
        saved = load_goals(self.D)
        name = re.sub(r"\s+", " ", str(q.get("name") or "")).strip()[:40]
        target, year = num(q.get("target")), num(q.get("year"))
        this = dt.date.today().year
        if not name:
            raise UserError("Give the goal a name.")
        if any(g["name"].lower() == name.lower() and g["id"] != q.get("id") for g in saved["goals"]):
            raise UserError(f"There is already a goal called {name}.")
        if str(q.get("target") or "").strip() and not (target and target > 0):
            raise UserError("The target must be an amount in rupees, such as 3,00,00,000. Leave it empty if you don't have one.")
        if str(q.get("year") or "").strip() and not (year and year == int(year) and this <= year <= this + 80):
            raise UserError(f"The year must be from {this} to {this + 80}. Leave it empty if you don't have one.")
        if q.get("id"):
            goal = next((g for g in saved["goals"] if g["id"] == q["id"]), None)
            if not goal:
                raise UserError("That goal is no longer there.")
        else:
            goal = {"id": secrets.token_hex(4)}
            saved["goals"].append(goal)
        goal.update(name=name, target=target, year=int(year) if year else None)
        there = {x["id"] for x in self.b.goals({"id": "all", "ports": [], "label": ""}, {})["items"]} if self.b.r else set()
        chosen = [str(x) for x in q.get("items") or []]
        if not set(chosen) <= there:
            raise UserError("One of those holdings is no longer there. Open the goal again.")
        # a fund that is sold for now keeps its goal, so it returns there if it is bought again
        saved["of"] = {k: v for k, v in saved["of"].items() if not (v == goal["id"] and k in there)} | {k: goal["id"] for k in chosen}
        backup(self.D)
        save_goals(self.D, saved)
        return {"ok": True, "state": self.b.state()}

    def drop_goal(self, q):
        saved = load_goals(self.D)
        backup(self.D)
        save_goals(self.D, {"goals": [g for g in saved["goals"] if g["id"] != q["id"]],
                            "of": {k: v for k, v in saved["of"].items() if v != q["id"]}})
        return {"ok": True, "state": self.b.state()}

    # ---- typed in ------------------------------------------------------------------
    def add_manual(self, q):
        p = clean_name(q["portfolio"])
        kind = "funds" if q.get("holds") == "funds" else "shares"
        d, qty, price = iso(q["date"]), num(q["qty"]), num(q["price"])
        if d > dt.date.today():
            raise UserError("The date is in the future.")
        if not qty or qty <= 0 or not price or price <= 0:
            raise UserError("Quantity and price must be more than zero.")
        code = clean_symbol(q["code"])
        if kind == "funds" and not re.fullmatch(r"INF[0-9A-Z]{9}", code):
            raise UserError("Give the fund's ISIN: 12 characters, starting INF. It is on your statement and on AMFI's site.")
        if kind == "shares" and not re.fullmatch(r"[A-Z0-9&\-]{1,20}", code):
            raise UserError("Give the NSE symbol, for example RELIANCE.")
        if kind == "shares" and (ask := self.unknown_symbol(code, {x["isin"].split(":", 1)[-1] for x in (self.b.r["txs"].get(p, []) if self.b.r else [])}, q)):
            return ask
        t = {"date": d.isoformat(), "symbol": code if kind == "shares" else "", "isin": code if kind == "funds" else "",
             "name": (q.get("name") or "").strip()[:80], "side": "sell" if q.get("side") == "sell" else "buy", "qty": qty,
             "price": price, "amount": round(qty * price, 2), "fees": abs(num(q.get("fees")) or 0), "trade_id": "",
             "note": (q.get("note") or "").strip()[:120]}
        self.D.mkdir(parents=True, exist_ok=True)
        backup(self.D)
        meta = book_meta(self.D, p)
        if not (self.D / f"{p}_info.json").exists():
            set_person(self.D, p, q.get("person"))
        add_trades(self.D, p, meta.get("broker") or "Typed in", kind, [t], "manual.csv")
        return self.changed(portfolio=p)

    def drop_manual(self, q):
        p, i = clean_name(q["portfolio"]), int(q["i"])
        f = book_dir(self.D, p) / "manual.csv"
        rows = mp.read_csv(f) if f.exists() else []
        if not 0 <= i < len(rows) or rows[i]["date"] != q.get("date"):
            raise UserError("That row has changed. Reload the page.")
        backup(self.D)
        rows.pop(i)
        if rows:
            mp.write_csv(f, rows, TRADE_FIELDS)
        else:
            f.unlink()
        rebuild_book(self.D, p)
        return self.changed()

    def add_other(self, q):
        name, value = (q.get("name") or "").strip()[:60], num(q.get("value"))
        if not name or value is None:
            raise UserError("Give a name and today's value.")
        if q.get("basket") not in ("1", "2", "3"):
            raise UserError("Pick a basket.")
        iso(q["as_of"])
        self.D.mkdir(parents=True, exist_ok=True)
        backup(self.D)
        rows = [r for r in mp.load_other_assets(self.D) if (r["name"], r["portfolio"]) != (name, q.get("person") or "")]
        rows.append({"name": name, "portfolio": q.get("person") or "", "basket": q["basket"], "asset_class": q.get("cls") or "FD",
                     "value": value, "as_of": q["as_of"], "note": (q.get("note") or "").strip()[:120]})
        mp.write_csv(self.D / "other_assets.csv", rows, mp.OTHER_FIELDS)
        return self.changed()

    def drop_other(self, q):
        backup(self.D)
        rows = [r for r in mp.load_other_assets(self.D) if (r["name"], r["portfolio"]) != (q["name"], q["portfolio"])]
        mp.write_csv(self.D / "other_assets.csv", rows, mp.OTHER_FIELDS)
        return self.changed()

    def set_price(self, q):
        sym, price = clean_symbol(q["symbol"]), num(q["price"])
        if not price or price <= 0:
            raise UserError("The price must be more than zero.")
        iso(q["date"])
        backup(self.D)
        f = self.D / "prices.csv"
        rows = [r for r in (mp.read_csv(f) if f.exists() else []) if r["symbol"].strip() != sym]
        mp.write_csv(f, rows + [{"symbol": sym, "price": price, "date": q["date"], "note": "typed in"}], mp.PRICE_FIELDS)
        return self.changed()

    def move_person(self, q):
        p = clean_name(q["portfolio"])
        if p not in mp.portfolios_in(self.D):
            raise UserError("No such portfolio.")
        was, before = person_of(self.D, p), {s["id"] for s in self.b.scopes()}
        set_person(self.D, p, q["person"])
        now, art = person_of(self.D, p), load_art(self.D)
        # a person who is only renamed keeps the picture
        if f"person:{was}" in art and f"person:{now}" not in before and f"person:{was}" not in {s["id"] for s in self.b.scopes()}:
            art[f"person:{now}"] = art.pop(f"person:{was}")
            save_art(self.D, art)
        if book_meta(self.D, p):
            rebuild_book(self.D, p)
        return self.changed()

    # ---- corporate actions -------------------------------------------------------------
    def find_proposal(self, q):
        for x in self.b.actions()["proposals"]:
            if all(x[k] == q.get(k) for k in ("portfolio", "symbol", "date", "kind")):
                return x
        raise UserError("That one has already been dealt with.")

    def accept_action(self, q):
        x = self.find_proposal(q)
        if x["kind"] == "renamed":
            return self.rename(x["change"])
        if x["adds"]:
            self.write_rows(x["portfolio"], x["date"], [(a["symbol"], a["units"], x["symbol"], f"demerger: {a['words']} ({x['held']:g} held)") for a in x["adds"]])
            return self.changed()
        if x["units"] is None:
            raise UserError("The number of shares can't be worked out from NSE's text. Enter it by hand, or ask your AI.")
        self.write_rows(x["portfolio"], x["date"], [(x["symbol"], x["units"], "", f"{x['kind']}: {x['words']} ({x['held']:g} -> {x['held'] + x['units']:g})")])
        return self.changed()

    def ignore_action(self, q):
        x = self.find_proposal(q)
        s = settings(self.D).get("ignored_actions", [])
        save_settings(self.D, ignored_actions=s + [[x["portfolio"], x["symbol"], x["date"], x["kind"]]])
        return {"ok": True, "state": self.b.state()}

    def add_adjustment(self, q):
        p, units = clean_name(q["portfolio"]), num(q["units"])
        info = self.b.r["infos"].get(p) if self.b.r else None
        if not info or info.get("source") != "IBKR":
            raise UserError("Pick a portfolio that holds shares.")
        if not units:
            raise UserError("Give the number of shares added, or a minus number for shares that went away.")
        date, sym, group = iso(q["date"]), clean_symbol(q["symbol"]), clean_symbol(q.get("group_with"))
        if not ch.SYMBOL.fullmatch(sym):
            raise UserError("Give the NSE symbol, for example RELIANCE.")
        if date > dt.date.today():
            raise UserError("The date is in the future.")
        if group == sym:
            raise UserError("The new company and the one it came from can't be the same.")
        mine = {t["isin"].split(":", 1)[-1] for t in self.b.r["txs"][p]}
        if group and group not in mine:
            raise UserError(f"{p} has never held {group}. Check the symbol it was demerged from.")
        if ask := self.unknown_symbol(sym, mine, q):
            return ask
        self.write_rows(p, date.isoformat(), [(sym, units, group, (q.get("note") or "typed in").strip()[:120])])
        return self.changed()

    def unknown_symbol(self, sym, mine, q) -> dict | None:
        """A question for the page if NSE's latest price file doesn't have a symbol that is new to this portfolio."""
        names = nse_names(self.D)
        if names and sym not in names and sym not in mine and not q.get("sure"):
            return {"ok": False, "ask": f"NSE's latest price file has no {sym}. It may be misspelt, or not trading any more. Record it anyway?"}

    def write_rows(self, p, date, rows):
        """rows: (symbol, units, group_with, note). New shares are shown together with the ones they came from."""
        backup(self.D)
        f = self.D / f"{p}_adjustments.csv"
        old = mp.read_csv(f) if f.exists() else []
        old += [{"date": date, "symbol": s, "units": f"{u:g}" if abs(u) < 1e5 else u, "group_with": g, "note": n} for s, u, g, n in rows]
        mp.write_csv(f, sorted(old, key=lambda r: r["date"]), mp.ADJ_FIELDS)
        fmap, touched = mp.load_fund_map(self.D), False
        gone = {s for s, u, g, _ in rows if u < 0 and not g}
        for s, _, g, _ in rows:
            child, parent = fmap.get(f"IBKR:{s}"), fmap.get(f"IBKR:{g}")
            if g and child and parent:  # both were there before; the engine only groups shares that are new to it
                if g in gone and not parent.get("xirr_group"):
                    parent["xirr_group"], touched = child.get("xirr_group") or child["isin"], True
                elif g not in gone and not child.get("xirr_group"):
                    child["xirr_group"], touched = parent.get("xirr_group") or parent["isin"], True
        if touched:
            mp.write_csv(self.D / "fund_map.csv", list(fmap.values()), mp.FUND_MAP_FIELDS)

    def rename(self, c, note=""):
        """The same share under a new NSE symbol: everything recorded under the old one moves over."""
        old, new = c["symbol"], c["new_symbol"]
        if mp.load_symbol_changes(self.D).get(new) == old:
            raise UserError(f"{new} is already recorded as the old symbol of {old}. Undo that first.")
        backup(self.D)
        f = self.D / "symbol_changes.csv"
        rows = [r for r in (mp.read_csv(f) if f.exists() else []) if r["old"] != old]
        mp.write_csv(f, rows + [{"old": old, "new": new, "date": c["date"], "note": note or c.get("source", "")}], mp.SYMBOL_FIELDS)
        fmap, goals = mp.load_fund_map(self.D), load_goals(self.D)
        a, b = f"IBKR:{old}", f"IBKR:{new}"
        if a in fmap and b not in fmap:
            fmap[b] = {**fmap[a], "isin": b, "scheme": new}
        self.regroup(fmap, a, b)
        moved = {k.removesuffix(a) + b: g for k, g in goals["of"].items() if k.endswith("|" + a)}
        if moved:
            save_goals(self.D, {**goals, "of": {**moved, **goals["of"]}})
        return self.changed()

    def regroup(self, fmap, a, b):
        """What was shown together with a is shown together with b from now on."""
        for m in fmap.values():
            if m.get("xirr_group") == a and m["isin"] != b:
                m["xirr_group"] = b
        mp.write_csv(self.D / "fund_map.csv", list(fmap.values()), mp.FUND_MAP_FIELDS)

    def drop_adjustment(self, q):
        """Undo a recorded change. Both halves of a merger go together."""
        p, i = q.get("portfolio") or "", int(q["i"])
        f = self.D / (f"{clean_name(p)}_adjustments.csv" if p else "symbol_changes.csv")
        rows = mp.read_csv(f) if f.exists() else []
        if not 0 <= i < len(rows) or rows[i]["date"] != q.get("date"):
            raise UserError("That row has changed. Reload the page.")
        backup(self.D)
        r = rows[i]
        pair = lambda a, b: (a["date"], a["note"]) == (b["date"], b["note"]) and a["group_with"] == b["symbol"] and num(b["units"]) < 0  # noqa: E731
        gone = {i} | ({n for n, x in enumerate(rows) if pair(r, x) or pair(x, r)} if p else set())
        mp.write_csv(f, [x for n, x in enumerate(rows) if n not in gone], mp.ADJ_FIELDS if p else mp.SYMBOL_FIELDS)
        if not p:
            self.regroup(mp.load_fund_map(self.D), f"IBKR:{r['new']}", f"IBKR:{r['old']}")
        return self.changed()

    # ---- facts from somebody's AI, by copy and paste -------------------------------------
    def ai_question(self, q):
        """The text to copy. It names companies and NSE's own dates, never quantities, amounts, portfolios or people."""
        A = self.b.actions()
        pick = {str(s) for s in q.get("symbols") or []}
        eq = mp.load_eq_map(self.D)
        items = []
        for x in A["ask"]:
            if x["symbol"] in pick:
                seen = {(day(o["date"]), o["words"]) for o in A["proposals"] if o["units"] is None and not o["adds"] and o["kind"] != "renamed"
                        and eq.get(f"IBKR:{o['symbol']}", {}).get("nse_symbol", o["symbol"]) == x["symbol"]}
                items.append({**x, "seen": sorted(seen)})
        if not items:
            raise UserError("Tick at least one share.")
        return {"ok": True, "text": ch.question(items)}

    def judge(self, c) -> list[dict]:
        """Hold one change against the books, NSE's own files and the built-in list. One result for each portfolio."""
        D, r = self.D, self.b.r
        now, eq, names = mp.load_symbol_changes(D), mp.load_eq_map(D), nse_names(D)
        c = {**c, "symbol": now.get(c["symbol"], c["symbol"]), "asked": c["symbol"]}
        out = []
        say = lambda state, text, p="", **k: out.append({"portfolio": p, "state": state, "change": c, "text": text, "notes": [], **k})  # noqa: E731
        if c["kind"] == "renamed" and now.get(c["asked"]) == now.get(c["new_symbol"], c["new_symbol"]):
            say("done", "Already recorded.")
            return out
        with contextlib.redirect_stdout(io.StringIO()):
            acts = [{**a, "symbol": now.get(a["symbol"], a["symbol"])} for a in mp.load_corporate_actions(D, [])]
        cover = mp.ca_coverage(D, [])
        for p in [p for p, i in (r["infos"] if r else {}).items() if i.get("source") == "IBKR"]:
            txs, adj = r["txs"][p], recorded(D, p)
            mine = {t["isin"] for t in txs}
            key = next((k for k in mine if eq.get(k, {}).get("nse_symbol") == c["symbol"]), f"IBKR:{c['symbol']}")
            if key not in mine:
                continue
            sym, d, notes = key.split(":", 1)[1], dict(c), []
            d["symbol"] = sym
            good, warn = (lambda x: notes.append(["good", x])), (lambda x: notes.append(["warn", x]))
            if c["kind"] == "renamed":
                if c["new_symbol"] in names:
                    good(f"NSE has {c['new_symbol']}: {names[c['new_symbol']]}.")
                elif names:
                    warn(f"NSE's latest price file has no {c['new_symbol']}. It may be misspelt, or not trading any more.")
                if sym in names:
                    warn(f"NSE still trades {sym}, so it may not have been renamed.")
                if not c["source"]:
                    warn("No source was given.")
                out.append({"portfolio": p, "state": "warn" if any(x[0] == "warn" for x in notes) else "ready", "change": c, "notes": notes,
                            "text": f"{up(ch.words(d))}. Everything recorded under {sym} moves to {c['new_symbol']}, in every portfolio."})
                break  # once is enough: it holds for all portfolios
            known = [k for k in ch.KNOWN if c["symbol"] in (k["symbol"], *k["also"]) and near(c["date"], k["date"], 45, 200)]
            if c["kind"] == "demerger" and known:
                k = next((k for k in known if k["new_symbol"] == c["new_symbol"]), None)
                if not k or abs(k["new"] / k["old"] - c["new"] / c["old"]) > 1e-9:
                    say("bad", "The app's own checked list says otherwise: " + "; ".join(ch.words(x) for x in known)
                        + f", {day(known[0]['date'])}. It is offered under To record.", p)
                    continue
                d["date"] = k["date"]
                good("The app's own list says the same.")
            listed = [(a, x) for a in acts if a["symbol"] == eq.get(key, {}).get("nse_symbol", sym) and near(a["ex_date"], d["date"])
                      for x in split_bonus(a["purpose"])]
            same = [(a, x) for a, x in listed if x[0] == c["kind"] or c["kind"] in ("demerger", "merger") and x[0] not in ("split", "bonus")]
            ratio = 1 + c["new"] / c["old"] if c["kind"] == "bonus" else c["new"] / c["old"]
            if same:
                a, x = same[0]
                if c["kind"] in ("split", "bonus") and x[1] and abs(x[1] - ratio) > 1e-6:
                    say("bad", f"NSE's own file says otherwise: {x[2]} on {day(a['ex_date'])}.", p)
                    continue
                good(f"NSE's own file lists it: \u201c{a['purpose']}\u201d, ex-date {day(a['ex_date'])}.")
                if a["ex_date"] != d["date"]:
                    d["date"] = a["ex_date"]
                    good("NSE's date is used.")
            elif any(a <= iso(d["date"]) <= b and (b - a).days > 1 for a, b in cover.get(sym, [])):
                warn("NSE's file covers this date and lists no such change.")
            held = sum(t["units"] or 0 for t in txs if t["isin"] == key and t["date"] < d["date"])
            if held <= 1e-9:
                say("none", f"You held no {sym} before {day(d['date'])}, so there is nothing to record.", p)
                continue
            rows = [x for x in ch.effect(d, held) if abs(x[1]) > 1e-9]
            if c["kind"] in ("demerger", "merger"):
                have = has_child(c["new_symbol"], d["date"], known[0]["listed"] if c["kind"] == "demerger" and known else "", adj, txs)
            else:
                have = any(x["symbol"] == sym and near(x["date"], d["date"]) and (c["kind"] in x["note"].lower() or rows and abs(x["units"] - rows[0][1]) < 1e-6)
                           for x in adj)
            if have:
                say("done", "Already recorded.", p)
                continue
            if not rows or c["kind"] == "demerger" and rows[0][1] < 1:
                say("none", f"With {held:g} {sym} you got no whole share, only cash.", p)
                continue
            if c["new_symbol"] in names:
                good(f"NSE has {c['new_symbol']}: {names[c['new_symbol']]}.")
            elif c["new_symbol"] and names:
                warn(f"NSE's latest price file has no {c['new_symbol']}. It may be misspelt, not listed yet, or not trading any more.")
            elif c["new_symbol"]:
                warn("The new symbol could not be checked. Press Refresh prices once, then check the answer again.")
            if not c["source"]:
                warn("No source was given.")
            was = {"demerger": f"{held:g} {sym} stay, and {rows[0][1]:g} {c['new_symbol']} are added", "merger": f"{held:g} {sym} become {rows[-1][1]:g} {c['new_symbol']}",
                   }.get(c["kind"], f"{held:g} shares become {held + rows[0][1]:g}")
            out.append({"portfolio": p, "state": "warn" if any(x[0] == "warn" for x in notes) else "ready", "change": c, "date": d["date"], "notes": notes,
                        "text": f"{up(ch.words(d))}. {was}.", "rows": rows, "note": f"{c['kind']}: {ch.words(d)} ({held:g} held)"})
        if not out:
            say("none", f"You have never held {c['asked']}, so there is nothing to record.")
        return out

    def ai_check(self, q):
        """Read a pasted answer. Nothing is stored."""
        try:
            got = ch.read_answer(q.get("text"))
        except ValueError as e:
            raise UserError(str(e)) from None
        res = [{k: v for k, v in x.items() if k not in ("rows", "note")} for c in got["changes"] for x in self.judge(c)]
        return {"ok": True, "results": res, "unsure": got["unsure"], "wrong": got["wrong"]}

    def ai_accept(self, q):
        """Record one checked change. It is worked out afresh here, so the page can't pass on anything unchecked."""
        try:
            c = ch.clean(q.get("change"))
        except ValueError as e:
            raise UserError(str(e)) from None
        x = next((x for x in self.judge(c) if x["portfolio"] == q.get("portfolio") and x["state"] in ("ready", "warn")), None)
        if not x:
            raise UserError("That change can't be recorded, or is recorded already. Check the answer again.")
        src = f", from your AI: {c['source'] or 'no source'}"
        if c["kind"] == "renamed":
            return self.rename(c, "from your AI: " + (c["source"] or "no source"))
        self.write_rows(x["portfolio"], x["date"], [(s, u, g, (x["note"] + src)[:300]) for s, u, g in x["rows"]])
        return self.changed()

    # ---- network, only when asked ---------------------------------------------------------
    def refresh(self, q):
        if DEMO:
            raise UserError("The demo uses fixed prices and never goes online.")
        notes, use = [], settings(self.D).get("index_fund")
        # the index fund comes along by itself for those who have no index of their own, until they say no
        if mp.portfolios_in(self.D) and (use or use is None and not bench_folders(self.D)):
            try:
                fetch_index_fund(self.D)
            except Exception as e:
                notes.append(f"{mp.INDEX_FUND}, used for the comparison: FAILED ({e}). The last known prices stay.")
        self.b.run(offline=False)
        if self.b.r:
            save_settings(self.D, prices_at=dt.datetime.now().isoformat(timespec="minutes"))
        return {"ok": True, "state": self.b.state(), "notes": notes + (self.b.r["status"]["notes"] if self.b.r else [])}

    def index_fund(self, q):
        """Compare with the index fund from now on, or stop."""
        if DEMO:
            raise UserError("The demo compares with invented index levels and never goes online.")
        if q.get("use"):
            try:
                fetch_index_fund(self.D)
            except Exception as e:
                raise UserError(f"mfapi.in did not answer, so the prices of {mp.INDEX_FUND} could not be fetched ({e}). Try again later.")
        else:
            (self.D / "benchmark_fund" / f"{mp.INDEX_FUND_CODE}.csv").unlink(missing_ok=True)
        save_settings(self.D, index_fund=bool(q.get("use")))
        return self.changed()

    def past_navs(self, q):
        """Daily NAV history per fund from mfapi.in. This tells that site which funds you ask about."""
        if DEMO:
            raise UserError("The demo already has its past NAVs.")
        if not self.b.r:
            raise UserError("Import something first.")
        codes = {}
        for r in self.b.r["results"]:
            for h in r["rows"]:
                if not h["isin"].startswith("IBKR:"):
                    code = h["amfi"] or (self.b.r["navs"].get(h["isin"]) or {}).get("amfi", "")
                    codes[code or h["isin"]] = h["short_name"] or h["scheme"]
        folder, failed = self.D / "nav_history", []
        folder.mkdir(exist_ok=True)
        for code, name in codes.items():
            try:
                if not code.isdigit():
                    raise ValueError("no AMFI code")
                req = urllib.request.Request(f"{MFAPI}/{code}", headers={"User-Agent": "Mozilla/5.0 samemoney"})
                with urllib.request.urlopen(req, timeout=40) as f:
                    write_nav_history(folder / f"{code}.csv", json.load(f))
            except Exception as e:
                failed.append(f"{name}: {e}")
        return {"ok": True, "state": self.b.state(), "fetched": len(codes) - len(failed), "failed": failed}


def write_nav_history(path: Path, data: dict):
    rows = {}
    for x in data.get("data") or []:
        d, n = dt.datetime.strptime(x["date"], "%d-%m-%Y").date(), float(x["nav"])
        if n > 0:
            rows[d.isoformat()] = n
    if not rows:
        raise ValueError("no NAVs returned")
    with open(path, "w", newline="", encoding="utf-8") as fh:
        csv.writer(fh).writerows(sorted(rows.items()))


ACTIONS = {"index_fund", "set_art", "new_set", "forget_set", "set_goal", "drop_goal", "remove_portfolio", "set_fund", "remap", "import_trades", "drop_file", "open_cas", "import_cas", "import_ibkr", "name_index", "add_manual",
           "drop_manual", "add_other", "drop_other", "set_price", "move_person", "accept_action", "ignore_action",
           "add_adjustment", "drop_adjustment", "ai_question", "ai_check", "ai_accept", "refresh", "past_navs"}


# ======================================================================== web server ====
def manual_html() -> str:
    """docs/MANUAL.md as HTML. Only the Markdown that file uses: headings, lists, tables, code, bold, links."""
    f = next(x for x in (HERE / "MANUAL.md", HERE.parent / "docs" / "MANUAL.md") if x.exists())

    def inline(t):
        t = html.escape(t, quote=True)
        t = re.sub(r"`([^`]+)`", r"<code>\1</code>", t)
        t = re.sub(r"\*\*([^*]+)\*\*", r"<b>\1</b>", t)
        t = re.sub(r"\[([^\]]+)\]\((https://[^)\s]+)\)", r'<a href="\2" target="_blank" rel="noopener noreferrer">\1</a>', t)
        return re.sub(r"\[([^\]]+)\]\(#([\w-]+)\)", r'<a href="#\2">\1</a>', t)

    out, para, kind = [], [], ""

    def flush():
        nonlocal kind
        if para:
            if kind == "p":
                out.append(f"<p>{inline(' '.join(para))}</p>")
            elif kind == "table":
                rows = [[c.strip() for c in r.strip("|").split("|")] for r in para if not re.fullmatch(r"[|\s:-]+", r)]
                out.append('<div class="wrap"><table class="text">' + "".join(
                    "<tr>" + "".join(f"<{'td' if i else 'th'}>{inline(c)}</{'td' if i else 'th'}>" for c in r) + "</tr>"
                    for i, r in enumerate(rows)) + "</table></div>")
            else:
                out.append(f"<{kind}>" + "".join(f"<li>{inline(x)}</li>" for x in para) + f"</{kind}>")
        para.clear()
        kind = ""

    code = None
    for line in f.read_text(encoding="utf-8").splitlines():
        if line.startswith("```"):
            flush()
            if code is None:
                code = []
            else:
                out.append(f"<pre>{html.escape(chr(10).join(code))}</pre>")
                code = None
            continue
        if code is not None:
            code.append(line)
            continue
        m = re.match(r"(#{1,3}) (.+)", line)
        li = re.match(r"(?:(-)|\d+\.) (.+)", line)
        new = "table" if line.startswith("|") else ("ul" if li[1] else "ol") if li else "p"
        if m:
            flush()
            n, slug = len(m[1]) + 1, re.sub(r"[^a-z0-9]+", "-", m[2].lower()).strip("-")
            out.append(f'<h{n} id="{slug}">{inline(m[2])}</h{n}>')
        elif not line.strip():
            flush()
        elif kind in ("ul", "ol") and line.startswith("  "):
            para[-1] += " " + line.strip()
        else:
            if new != kind:
                flush()
                kind = new
            para.append(li[2] if li else line.strip())
    flush()
    return "\n".join(out)


class Server(ThreadingHTTPServer):
    daemon_threads = True
    # On Windows "reuse" would let a second copy take the same port silently.
    allow_reuse_address = os.name != "nt"

    def server_bind(self):
        """HTTPServer's own version also looks up this computer's full name, which nothing here uses and which can take
        half a minute on a Mac."""
        socketserver.TCPServer.server_bind(self)
        self.server_name, self.server_port = self.server_address[:2]

    def handle_error(self, request, client_address):
        if not isinstance(sys.exception(), ConnectionError):  # a tab closed while its answer was on the way
            super().handle_error(request, client_address)


class Tabs:
    """With --hidden there is no window to close, so the app stops by itself once its page has been closed for a while.
    An open tab holds one request to /api/open; that works even when the browser slows down timers in background tabs."""
    hidden = False
    count, seen = 0, 0.0
    lock = threading.Lock()

    @classmethod
    def change(cls, by: int):
        with cls.lock:
            cls.count += by
            cls.seen = time.monotonic()

    @classmethod
    def watch(cls, httpd, idle: float):
        while cls.count or time.monotonic() - cls.seen < idle:
            time.sleep(min(2, idle / 4))
        with LOCK:  # never in the middle of an import or a refresh
            httpd.shutdown()


def tell(text: str):
    """The message box for a start without a window. Elsewhere the text goes where errors go."""
    print(text, file=sys.stderr)
    if os.name == "nt":
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, text, "SameMoney", 0x10)


def ask_running(port: int, key: str, name: str, body=None) -> dict:
    """Ask whatever answers on this port; empty if it isn't SameMoney with this key."""
    try:
        req = urllib.request.Request(f"http://127.0.0.1:{port}/api/{name}", data=body,
                                     headers={"Cookie": f"mfkey={key}; samemoney_{port}={key}", "X-MF": "1"})
        with urllib.request.build_opener(urllib.request.ProxyHandler({})).open(req, timeout=20) as r:
            return json.load(r)
    except Exception:
        return {}


def take_over(port: int, key: str, state: dict):
    """Another version is running on the same data, usually the one from before an update. It quits, and this one takes its port."""
    if not state.get("hidden"):
        raise SystemExit(f"SameMoney {state.get('version')} is still running in a window of its own. Close that window, then start this one again.")
    ask_running(port, key, "quit", b"{}")
    for _ in range(60):
        try:
            return Server(("127.0.0.1", port), Handler)
        except OSError:
            time.sleep(0.25)
    if not ask_running(port, key, "state"):
        return None  # it has quit, but Windows hasn't given the port back yet: the next one will do
    raise SystemExit(f"SameMoney {state.get('version')} is still running and did not quit. Close its page in the browser, wait a minute, and start again.")


class Handler(BaseHTTPRequestHandler):
    sets: Sets = None
    key = ""
    hosts: set = set()
    server_version, sys_version = "samemoney", ""

    def log_message(self, *a):
        pass

    def reply(self, code, body, ctype="application/json; charset=utf-8", **headers):
        body = body if isinstance(body, bytes) else (json.dumps(body, ensure_ascii=False) if not isinstance(body, str) else body).encode()
        self.send_response(code)
        for k, v in {"Content-Type": ctype, "Content-Length": len(body), "Cache-Control": "no-store",
                     "X-Content-Type-Options": "nosniff", "Referrer-Policy": "no-referrer", "X-Frame-Options": "DENY",
                     **{k.replace("_", "-"): v for k, v in headers.items()}}.items():
            self.send_header(k, str(v))
        self.end_headers()
        self.wfile.write(body)

    def host_ok(self) -> bool:
        """Stops DNS rebinding: only the names this app was started for."""
        if (self.headers.get("Host") or "").lower() in self.hosts:
            return True
        self.close_connection = True
        self.reply(403, {"error": "This address is not allowed. Start the app with --allow-host for it."})
        return False

    def key_ok(self) -> bool:
        # Browsers share cookies between ports, so each running copy has a cookie name of its own; with one name for all, opening
        # a second copy locked the first one out. "mfkey" is the name used up to 0.4.0.
        names = f"samemoney_{self.server.server_port}|mfkey"
        sent = re.findall(rf"(?:^|;\s*)(?:{names})=([\w-]+)", self.headers.get("Cookie") or "")
        return any(secrets.compare_digest(x, self.key) for x in sent)

    def do_GET(self):
        url = urllib.parse.urlsplit(self.path)
        q = dict(urllib.parse.parse_qsl(url.query))
        if not self.host_ok():
            return
        if url.path == "/" and q.get("key") and secrets.compare_digest(q["key"], self.key):
            return self.reply(302, b"", Location="/", Set_Cookie=f"samemoney_{self.server.server_port}={self.key}; Path=/; HttpOnly; SameSite=Lax; Max-Age=31536000")
        if not self.key_ok():
            return self.reply(401, "<!doctype html><meta name=viewport content='width=device-width'><p style='font:16px system-ui;margin:2rem'>"
                                   "Open the link printed in the app's window. It carries the key for this browser.", "text/html; charset=utf-8")
        if url.path == "/":
            nonce = secrets.token_urlsafe(12)
            page = (HERE / "index.html").read_text(encoding="utf-8").replace("__NONCE__", nonce)
            csp = (f"default-src 'none'; script-src 'nonce-{nonce}'; style-src 'unsafe-inline'; img-src 'self' data:; "
                   "connect-src 'self'; form-action 'none'; base-uri 'none'; frame-ancestors 'none'")
            return self.reply(200, page, "text/html; charset=utf-8", Content_Security_Policy=csp)
        if url.path == "/api/open" and Tabs.hidden:
            Tabs.change(1)
            try:
                self.send_response(200)
                self.send_header("Content-Type", "text/event-stream")
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                while True:
                    self.wfile.write(b": still here\n\n")
                    self.wfile.flush()
                    time.sleep(5)
            except OSError:  # the tab was closed
                return
            finally:
                Tabs.change(-1)
        with LOCK:
            if url.path == "/api/manual":
                return self.reply(200, {"html": manual_html()})
            try:
                book = self.sets.api(self.headers.get("X-Set") or q.get("set", "")).b
            except UserError as e:
                return self.reply(404, {"error": str(e)})
            if url.path == "/api/state":
                return self.reply(200, book.state())
            if url.path == "/api/view":
                return self.reply(200, book.view(q.get("scope", "all")))
            if url.path == "/api/workbook" and book.r:
                f = Path(book.r["status"]["workbook"])
                own = book.sets.describe(book.set_id)["set_name"]
                if f.exists():
                    return self.reply(200, f.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                      Content_Disposition=f'attachment; filename="{slug(own) + "_" if own else ""}{f.name}"')
        self.reply(404, {"error": "Not found."})

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        if not self.host_ok():
            return
        if not self.key_ok():
            self.close_connection = True
            return self.reply(401, {"error": "Open the link printed in the app's window first."})
        origin = self.headers.get("Origin")
        if self.headers.get("X-MF") != "1" or (origin and urllib.parse.urlsplit(origin).netloc.lower() not in self.hosts):
            self.close_connection = True
            return self.reply(403, {"error": "Refused."})
        if n > MAX_UPLOAD:
            self.close_connection = True
            return self.reply(413, {"error": "That file is too large."})
        body = self.rfile.read(n)
        name = self.path.removeprefix("/api/")
        if name == "quit" and Tabs.hidden:
            with LOCK:
                self.reply(200, {"closed": True})
                threading.Thread(target=self.server.shutdown).start()
            return
        try:
            with LOCK:
                api = self.sets.api(self.headers.get("X-Set") or "")
                if name == "upload":
                    out = api.upload(urllib.parse.unquote(self.headers.get("X-Name") or "file"), body)
                elif name in ACTIONS:
                    out = getattr(api, name)(json.loads(body or b"{}"))
                else:
                    return self.reply(404, {"error": "Not found."})
            self.reply(200, out)
        except UserError as e:
            self.reply(400, {"error": str(e)})
        except (KeyError, ValueError, TypeError, IndexError) as e:
            traceback.print_exc()
            self.reply(400, {"error": f"That didn't work ({type(e).__name__}: {e})."})
        except Exception as e:
            traceback.print_exc()
            self.reply(500, {"error": f"{type(e).__name__}: {e}"})


def main(argv=None):
    ap = argparse.ArgumentParser(description="SameMoney: your mutual funds and shares, on a page only you can open")
    ap.add_argument("--data-dir", default=mp.DEFAULT_DATA_DIR, help="where your data is kept (now %(default)s)")
    ap.add_argument("--version", action="version", version=f"SameMoney {__version__}")
    ap.add_argument("--port", type=int, default=8770)
    ap.add_argument("--no-open", action="store_true", help="don't open the browser")
    ap.add_argument("--allow-host", action="append", default=[], help="another name this page is reached by, e.g. through `tailscale serve`")
    ap.add_argument("--demo", action="store_true", help="invented data in a temporary folder")
    ap.add_argument("--hidden", nargs="?", type=float, const=300, metavar="SECONDS",
                    help="for a start without a window: errors go to app_errors.log in the data folder, the page has a Quit button, and the "
                         "app stops when its page has been closed for this long (300)")
    a = ap.parse_args(argv)
    if a.hidden is None:
        return run(a)
    Tabs.hidden = True
    try:
        run(a)
    except BaseException as e:
        traceback.print_exc()
        tell(f"SameMoney could not start.\n\n{e if isinstance(e, (SystemExit, OSError)) else f'{type(e).__name__}: {e}'}")
        raise SystemExit(1) from None


def errors_to(f: Path):
    """There may be no console at all, as under pythonw.exe. What is normally printed holds the page's key, so it is dropped."""
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
    mode = "w" if f.exists() and f.stat().st_size > 200_000 else "a"
    sys.stderr = open(f, mode, encoding="utf-8", errors="replace", buffering=1)


def run(a):
    global DEMO
    DEMO = a.demo
    if a.demo:
        import tempfile
        data = Path(tempfile.mkdtemp(prefix="samemoney_demo_"))
    else:
        data = Path(a.data_dir).expanduser()
        data.mkdir(parents=True, exist_ok=True)
    if Tabs.hidden:
        errors_to(data / "app_errors.log")
    key = settings(data).get("key")
    if not key:
        key = secrets.token_urlsafe(24)
        save_settings(data, key=key)

    def link(port):
        return f"http://127.0.0.1:{port}/?key={key}"

    for port in range(a.port, a.port + 10):
        try:
            httpd = Server(("127.0.0.1", port), Handler)
            break
        except OSError:
            state = {} if a.demo else ask_running(port, key, "state")
            if state.get("data_dir") != str(data):
                continue
            if state.get("version") != __version__:
                if httpd := take_over(port, key, state):
                    break
                continue
            print("SameMoney is already running. Opening its page.")
            if not a.no_open:
                webbrowser.open(link(port))
            return
    else:
        raise SystemExit(f"Ports {a.port} to {a.port + 9} are all in use.")
    book = Book(data)
    Handler.sets, Handler.key = Sets(data, book), key
    Handler.hosts = {f"127.0.0.1:{port}", f"localhost:{port}", *(h.lower() for h in a.allow_host)}
    with LOCK:  # the page opens at once and waits for its figures
        server = threading.Thread(target=httpd.serve_forever)
        server.start()
        try:
            print("Reading your portfolio ...", flush=True)
            if not a.no_open:
                webbrowser.open(link(port))
            if a.demo:
                from . import demo
                demo.build(data, sys.modules[__name__])
            book.run(offline=True)
        except BaseException:
            httpd.shutdown()
            raise
    print(f"\nData folder: {data}\nOpen:        {link(port)}")
    for h in a.allow_host:
        print(f"Other device: https://{h}/?key={key}")
    print("\nKeep this window open while you use the page. Close it (or press Ctrl+C) to stop.", flush=True)
    if a.hidden is not None:
        Tabs.seen = time.monotonic()
        threading.Thread(target=Tabs.watch, args=(httpd, a.hidden), daemon=True).start()
    try:
        while server.is_alive():
            server.join(1)
    except KeyboardInterrupt:
        httpd.shutdown()


if __name__ == "__main__":
    main()
