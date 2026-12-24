# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 reo-sam
"""
The figures: holdings, cash flows, XIRR, benchmark comparison and the Excel workbook. Also a command line,
described in docs/COMMAND_LINE.md:

    python -m samemoney.engine import "CAS.pdf" --portfolio ME
    python -m samemoney.engine import-ibkr <folder of IBKR Activity Statement CSVs> --portfolio IBKR
    python -m samemoney.engine update [--offline]
    python -m samemoney.engine run
    python -m samemoney.engine --self-test

Shares have the key "IBKR:<symbol>" and their portfolios "source": "IBKR", whichever broker they came from. Interactive
Brokers was the first one supported, and the names stay so that existing data folders keep working. They are never shown.

Data folder: --data-dir, else the MF_DATA_DIR environment variable, else ~/samemoney-data.
Keep it out of any git repo or shared folder: a CAS carries PAN, address and every transaction.

Files in the data folder:
    <P>_transactions.csv   every CAS row, normalised   (re-import replaces it - a CAS is full history)
    <P>_schemes.csv        CAS closing units / valuation per (folio, scheme)
    <P>_info.json          statement period, investor, source file
    nav_latest.csv         NAVs used in the last build (AMFI, else CAS), with AMFI category
    fund_map.csv           YOURS to edit: short_name, basket, asset_class, xirr_group per ISIN.
                           Blank basket/asset_class are filled once from the AMFI category;
                           anything you type is never overwritten.
    other_assets.csv       YOURS to fill: FDs or anything else to show on the Baskets sheet
    sleeves.csv            YOURS, optional: funds you pair and rebalance with new money only
                           (sleeve,side,portfolio,isin,start_date,note) -> a 'Pair ...' sheet
    holdings_<P>.csv       Python-computed holdings + XIRR (cross-check for the workbook)
  broker portfolios only:
    equity_map.csv         broker symbol -> NSE symbol (fix a row if a stock gets no price)
    <P>_adjustments.csv    YOURS: splits, bonuses, demergers (date,symbol,units,group_with,note)
    symbol_changes.csv     YOURS: shares that got a new NSE symbol (old,new,date,note)
    nse_symbols.csv        symbols and names in the latest NSE price file, to catch misspelt ones
    <P>_history.csv        YOURS, optional: original purchases of shares later transferred in
                           (date,symbol,units,amount,note); used instead of the transfer's market
                           value only if, with earlier adjustments, they add up to the shares moved
    <P>_dividends.csv      YOURS, optional: dividends NSE doesn't have, or corrections (date,symbol,amount,note);
                           a row here replaces the automatic one for the same symbol and ex-date
    <P>_dividends_auto.csv written each run: dividends worked out from NSE corporate actions
    nse_corporate_actions.csv  cache of NSE corporate actions (merged from every source)
    CF-CA-equities-*.csv   NSE's own corporate-action downloads, one per stock, saved as NSE names them
                           (here or in a corporate_actions sub-folder) - needed when NSE refuses the
                           automatic fetch, which it usually does
    prices.csv             YOURS, optional: manual prices (symbol,price,date,note)
  inbox/                   DROP new downloads here, then run `run`: CAS PDFs, IBKR CSVs,
                           CF-CA-*.csv and index CSVs are recognised and filed; anything else stays put
  cas/, ibkr/<account>/    where `run` files imported CAS PDFs and IBKR statements
  history.csv              one line per portfolio per build day: value, money in/out -> 'History' sheet
  optional, any portfolio:
    benchmark/*.csv        YOURS: daily index levels downloaded from niftyindices.com (Total Returns
                           Index), any number of files, merged -> a 'Benchmark' sheet
    MF_Portfolio_<date>.xlsx   the workbook, one per build day

Cash-flow rules (investor's view: money in = negative, money out = positive), checked against a
real CAMS CAS - see the Notes sheet:
    PURCHASE, SIP, SWITCH_IN, REDEMPTION, SWITCH_OUT, REVERSAL   cash flow = -amount
    STAMP_DUTY_TAX, charges (MISC with an amount)                 cash flow = -amount (paid on top
                                                                  of the purchase amount)
    STT_TAX, TDS_TAX                                              0 - already netted out of the
                                                                  redemption amount
    DIVIDEND_PAYOUT                                               +amount
    DIVIDEND_REINVEST, SEGREGATION                                0 (units only)
Switch legs are flows at fund level but internal at portfolio level (they net to zero on the
day); portfolio Invested/Withdrawn exclude them.
"""
from __future__ import annotations

import argparse
import csv
import getpass
import datetime as dt
import json
import os
import re
import sys
from collections import defaultdict
from pathlib import Path

from . import sources as src

DEFAULT_DATA_DIR = os.environ.get("MF_DATA_DIR") or str(Path.home() / "samemoney-data")
FUND_MAP_FIELDS = ["isin", "scheme", "short_name", "basket", "asset_class", "xirr_group", "category"]
OTHER_FIELDS = ["name", "portfolio", "basket", "asset_class", "value", "as_of", "note"]

UNIT_FLOW = {"PURCHASE", "PURCHASE_SIP", "SWITCH_IN", "SWITCH_IN_MERGER", "REDEMPTION",
             "SWITCH_OUT", "SWITCH_OUT_MERGER", "REVERSAL"}
SWITCH = {"SWITCH_IN", "SWITCH_IN_MERGER", "SWITCH_OUT", "SWITCH_OUT_MERGER"}
NETTED = {"STT_TAX", "TDS_TAX"}
UNITS_ONLY = {"DIVIDEND_REINVEST", "DIVIDEND_REINVESTMENT", "SEGREGATION", "EQ_UNITS"}

# Broker (IBKR) rows.  Amount sign as for MF rows: positive = investor pays.  Cash at the broker
# is modelled as a position of its own, so every buy/sell/fee is a pair of internal flows
# (stock <-> cash) that nets to zero on the day, and the portfolio XIRR is driven only by money
# crossing the account boundary: deposits, withdrawals, shares transferred in or out, and
# dividends paid to the bank.
EQ_INTERNAL = {"EQ_BUY", "EQ_SELL", "EQ_FEE", "CASH_IN", "CASH_OUT"}
EQ_EXTERNAL = {"EQ_XFER_IN", "EQ_XFER_OUT", "CASH_DEPOSIT", "CASH_WITHDRAWAL", "EQ_DIVIDEND", "EQ_HIST_BUY"}
# IBKR symbols that differ from the NSE ticker (generic, not account-specific)
IBKR_NSE_ALIAS = {"BAJAJHOIN": "BAJAJHLDNG", "HUL": "HINDUNILVR"}
EQ_MAP_FIELDS = ["key", "symbol", "nse_symbol", "isin", "name"]
ADJ_FIELDS = ["date", "symbol", "units", "group_with", "note"]
SYMBOL_FIELDS = ["old", "new", "date", "note"]
DIV_FIELDS = ["date", "symbol", "amount", "note"]
HIST_FIELDS = ["date", "symbol", "units", "amount", "note"]
PRICE_FIELDS = ["symbol", "price", "date", "note"]
SLEEVE_FIELDS = ["sleeve", "side", "portfolio", "isin", "start_date", "note"]

BASKET_LABELS = {"1": "Basket 1 - Cash-like (FD, liquid, arbitrage)",
                 "2": "Basket 2 - Short-term debt",
                 "3": "Basket 3 - Long-term (equity, longer debt)"}
BASKET_FILL = {"1": "DDEBF7", "2": "FFF2CC", "3": "E2EFDA"}
EQUITY_CLASSES = ("Equity", "Intl Equity")
CLASS_ORDER = ["Equity", "Intl Equity", "Hybrid", "Debt", "Arbitrage", "Gold/Silver", "Cash", "FD"]


# =========================================================================== logic ====
def cash_flow(tx: dict) -> tuple[float, bool, str]:
    """(cash flow in investor's view, is_external, warning)."""
    t, amt, units = tx["type"], tx["amount"], tx["units"]
    if t in EQ_INTERNAL or t in EQ_EXTERNAL:
        return (-(amt or 0.0), t in EQ_EXTERNAL, "")
    if t in UNIT_FLOW:
        return (-(amt or 0.0), t not in SWITCH, "" if amt is not None else "unit row without amount")
    if t == "STAMP_DUTY_TAX":
        return (-(amt or 0.0), True, "")
    if t in NETTED or t in UNITS_ONLY:
        return (0.0, True, "")
    if t == "DIVIDEND_PAYOUT":
        return (abs(amt or 0.0), True, "")
    if t == "MISC":
        if amt:
            return (-amt, True, "" if "charge" in tx["description"].lower()
                    else f"MISC with amount treated as a charge: {tx['description']}")
        return (0.0, True, "")
    if units:
        return (-(amt or 0.0), True, f"unknown type {t} with units - treated as a unit flow")
    return (0.0, True, f"unknown type {t} ignored" if amt else "")


def xirr(flows: list[tuple[dt.date, float]]) -> float | None:
    """Annualised IRR, Actual/365 like Excel's XIRR.  None if undefined."""
    flows = [(d, c) for d, c in flows if c]
    if not flows or min(c for _, c in flows) >= 0 or max(c for _, c in flows) <= 0:
        return None
    if len({d for d, _ in flows}) < 2:  # everything on one day: no time has passed, no rate exists
        return None
    d0 = min(d for d, _ in flows)
    ts = [((d - d0).days / 365.0, c) for d, c in flows]

    def npv(r):
        return sum(c / (1.0 + r) ** t for t, c in ts)

    lo, hi = -0.9999, 1.0
    f_lo = npv(lo)
    while npv(hi) * f_lo > 0 and hi < 1e6:
        hi *= 2
    if npv(hi) * f_lo > 0:
        return None
    for _ in range(300):
        mid = (lo + hi) / 2
        f_mid = npv(mid)
        if f_mid * f_lo > 0:
            lo, f_lo = mid, f_mid
        else:
            hi = mid
        if hi - lo < 1e-12:
            break
    return (lo + hi) / 2


MIN_XIRR_DAYS = 365  # under a year an annualised rate is noise (4 days at +1% shows as ~+150%)


def xirr1y(flows: list[tuple[dt.date, float]]) -> float | None:
    """XIRR, but None when the flows span less than a year - shown as '<1 yr'; use the gain instead."""
    ds = [d for d, c in flows if c]
    if not ds or (max(ds) - min(ds)).days < MIN_XIRR_DAYS:
        return None
    return xirr(flows)


def default_class(category: str, scheme: str) -> tuple[str, str]:
    """(asset_class, basket) suggested from the AMFI/SEBI category.  ('', '') if unsure."""
    c, n = (category or "").lower(), (scheme or "").lower()
    if not c:
        return "", ""
    if "arbitrage" in c:
        return "Arbitrage", "1"
    if "debt scheme" in c:
        if any(k in c for k in ("overnight", "liquid", "money market")):
            return "Debt", "1"
        if any(k in c for k in ("ultra short", "low duration", "short duration", "banking and psu",
                                "corporate bond", "floater", "credit risk")):
            return "Debt", "2"
        return "Debt", "3"
    if "equity scheme" in c:
        return "Equity", "3"
    if "hybrid scheme" in c or "solution oriented" in c:
        return "Hybrid", "3"
    if "overseas" in c:
        return "Intl Equity", "3"
    if "gold" in c or "silver" in c or "gold" in n or "silver" in n:
        return "Gold/Silver", "3"
    if "index" in c or "etf" in c:
        if any(k in n for k in ("gilt", "g-sec", "gsec", "sdl", "bond", "debt", "crisil ibx", "target maturity")):
            return "Debt", "3"
        return "Equity", "3"
    return "", ""


def segregation_parent(scheme: dict, schemes: list[dict]) -> str:
    """ISIN of the main portfolio a segregated portfolio was carved out of (same folio,
    longest common name prefix)."""
    best, best_len = "", 0
    for s in schemes:
        if s["folio"] != scheme["folio"] or "segregat" in s["scheme"].lower():
            continue
        a, b = s["scheme"].lower(), scheme["scheme"].lower()
        n = 0
        while n < min(len(a), len(b)) and a[n] == b[n]:
            n += 1
        if n > best_len:
            best, best_len = s["isin"], n
    return best


def build_funds(txs, schemes, fund_map) -> list[dict]:
    """One row per ISIN (folios of the same scheme merged)."""
    funds = {}
    for s in schemes:
        f = funds.setdefault(s["isin"], {
            "isin": s["isin"], "amfi": s["amfi"], "amc": s["amc"], "scheme": s["scheme"],
            "folios": [], "close_units": 0.0, "cas_cost": 0.0, "cas_nav": None, "cas_nav_date": ""})
        f["folios"].append(s["folio"])
        f["close_units"] += s["close_units"] or 0.0
        f["cas_cost"] += s["cas_cost"] or 0.0
        if s["cas_nav"] and s["cas_nav_date"] >= f["cas_nav_date"]:
            f["cas_nav"], f["cas_nav_date"] = s["cas_nav"], s["cas_nav_date"]
    by_isin = defaultdict(list)
    for t in txs:
        by_isin[t["isin"]].append(t)
    for isin, f in funds.items():
        rows = by_isin.get(isin, [])
        f["units"] = round(sum(t["units"] or 0.0 for t in rows), 3)
        f["first"] = min((t["date"] for t in rows), default="")
        f["last"] = max((t["date"] for t in rows), default="")
        f["open"] = (abs(f["close_units"]) >= 1.0 if is_cash(isin) else f["close_units"] > 0.0005)
        m = fund_map.get(isin, {})
        f["short_name"] = m.get("short_name") or ""
        f["basket"] = (m.get("basket") or "").strip()
        f["asset_class"] = (m.get("asset_class") or "").strip()
        f["category"] = m.get("category") or ""
        f["group"] = m.get("xirr_group") or isin
    return list(funds.values())


def is_cash(key: str) -> bool:
    return key.endswith(":CASH")


def pick_navs(funds, amfi: dict, cache: dict, extra: dict | None = None) -> dict:
    """isin -> {nav, date, source, amfi, name, category}.  Newest wins; AMFI on ties.
    `extra`: further candidates per key (NSE close, manual price, cash at 1.0)."""
    out = {}
    for f in funds:
        cands = list((extra or {}).get(f["isin"], []))
        if f["isin"] in amfi:
            a = amfi[f["isin"]]
            cands.append({"nav": a["nav"], "date": a["date"], "source": "AMFI", "amfi": a["amfi"],
                          "name": a["name"], "category": a.get("category", "")})
        if f["isin"] in cache:
            c = cache[f["isin"]]
            cands.append({**c, "source": c["source"] + " (cached)"})
        if f["cas_nav"]:
            broker = f["isin"].startswith("IBKR:")
            cands.append({"nav": f["cas_nav"], "date": dt.date.fromisoformat(f["cas_nav_date"]),
                          "source": "last trade" if broker else "CAS", "amfi": f["amfi"],
                          "name": f["scheme"], "category": ""})
        if cands:
            rank = {"AMFI": 3, "NSE": 3, "cash": 3, "manual": 2}
            best = max(cands, key=lambda c: (c["date"], rank.get(c["source"], 0)))
            if not best.get("category"):
                best = {**best, "category": next((c["category"] for c in cands if c.get("category")), "")}
            out[f["isin"]] = best
    return out


def compute(portfolio, txs, funds, navs) -> dict:
    """Python-side numbers: per fund and portfolio.  The workbook recomputes these with
    formulas; this is the cross-check and the console report."""
    group_of = {f["isin"]: f["group"] for f in funds}
    open_groups = {f["group"] for f in funds if f["open"]}
    flows_by_group = defaultdict(list)
    port_flows, cur_flows = [], []
    inv, wd = defaultdict(float), defaultdict(float)
    ext_in = ext_out = 0.0
    for t in txs:
        cf, ext, _ = cash_flow(t)
        if not cf:
            continue
        d = dt.date.fromisoformat(t["date"])
        g = group_of[t["isin"]]
        flows_by_group[g].append((d, cf))
        port_flows.append((d, cf))
        if g in open_groups:
            cur_flows.append((d, cf))
        if cf < 0:
            inv[t["isin"]] += -cf
            ext_in += -cf if ext else 0.0
        else:
            wd[t["isin"]] += cf
            ext_out += cf if ext else 0.0
    rows, total_value, end_dates = [], 0.0, []
    for f in funds:
        n = navs.get(f["isin"])
        value = f["units"] * n["nav"] if (n and f["open"]) else 0.0
        total_value += value
        if f["open"] and n:
            end_dates.append(n["date"])
        rows.append({**f, "nav": n["nav"] if n else None, "nav_date": n["date"] if n else None,
                     "nav_source": n["source"] if n else "", "value": value,
                     "invested": inv[f["isin"]], "withdrawn": wd[f["isin"]],
                     "gain": value + wd[f["isin"]] - inv[f["isin"]]})
    last_tx = max(dt.date.fromisoformat(t["date"]) for t in txs)
    end = max(end_dates + [last_tx])
    eq_groups = {r["group"] for r in rows if r["open"] and r["asset_class"] in EQUITY_CLASSES}
    flows_eq = [(dt.date.fromisoformat(t["date"]), cash_flow(t)[0]) for t in txs
                if cash_flow(t)[0] and group_of[t["isin"]] in eq_groups]
    value_eq = sum(r["value"] for r in rows if r["group"] in eq_groups)
    group_x, group_end = {}, {}
    for g, fl in flows_by_group.items():
        members = [r for r in rows if r["group"] == g]
        gv = sum(r["value"] for r in members)
        g_end = max([r["nav_date"] for r in members if r["open"] and r["nav_date"]] + [max(d for d, _ in fl)])
        group_end[g] = g_end
        if is_cash(g):  # cash has no return of its own; it only carries the account's flows
            group_x[g] = None
            continue
        group_x[g] = xirr1y(fl + ([(g_end, gv)] if gv else []))
    for r in rows:
        r["xirr"] = group_x.get(r["group"])
    return {"portfolio": portfolio, "rows": rows, "value": total_value, "invested": ext_in,
            "withdrawn": ext_out, "gain": total_value + ext_out - ext_in,
            "xirr": xirr1y(port_flows + [(end, total_value)]),
            "xirr_current": xirr1y(cur_flows + [(end, total_value)]),
            "end": end, "flows": port_flows, "flows_current": cur_flows,
            "flows_by_group": flows_by_group, "group_end": group_end,
            "flows_equity": flows_eq, "value_equity": value_eq, "equity_groups": eq_groups}


# =================================================================== files / state ====
def write_csv(path: Path, rows: list[dict], fields: list[str]):
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


def read_csv(path: Path) -> list[dict]:
    with open(path, newline="", encoding="utf-8-sig") as fh:
        return list(csv.DictReader(fh))


def broker_name(info: dict) -> str:
    return info.get("broker") or "Interactive Brokers"


def load_symbol_changes(data_dir: Path) -> dict:
    """symbol_changes.csv: old NSE symbol -> the one in use now, followed through several changes."""
    path = data_dir / "symbol_changes.csv"
    step = {r["old"].strip(): r["new"].strip() for r in read_csv(path) if r.get("old") and r.get("new")} if path.exists() else {}
    out = {}
    for old in step:
        new, seen = step[old], {old}
        while new in step and new not in seen:
            seen.add(new)
            new = step[new]
        if new != old:
            out[old] = new
    return out


def load_portfolio(data_dir: Path, p: str):
    info = json.loads((data_dir / f"{p}_info.json").read_text(encoding="utf-8"))
    txs = read_csv(data_dir / f"{p}_transactions.csv")
    for t in txs:
        for k in ("amount", "units", "nav", "balance"):
            t[k] = float(t[k]) if t[k] not in ("", None) else None
    if info.get("source") == "IBKR":
        txs += [{**r, "amc": broker_name(info)} for r in ibkr_extra_rows(data_dir, p, info)]
        now = load_symbol_changes(data_dir)
        for t in txs:
            sym = t["isin"].split(":", 1)[-1]
            if t["isin"].startswith("IBKR:") and sym in now:
                t.update(isin=f"IBKR:{now[sym]}", scheme=now[sym] if t["scheme"] == sym else t["scheme"])
        if info.get("open_positions"):
            info["open_positions"] = {now.get(k, k): v for k, v in info["open_positions"].items()}
        for msg in apply_history(txs):
            print("  ", msg)
        schemes = ibkr_schemes(txs, info, load_eq_map(data_dir))
    else:
        schemes = read_csv(data_dir / f"{p}_schemes.csv")
        for s in schemes:
            for k in ("close_units", "cas_nav", "cas_value", "cas_cost"):
                s[k] = float(s[k]) if s[k] not in ("", None) else None
    txs.sort(key=lambda t: (t["date"], t["folio"], t["scheme"]))
    return txs, schemes, info


# ------------------------------------------------------------------ broker (IBKR) ----
def _num(s) -> float:
    s = str(s or "").replace(",", "").strip()
    return float(s) if s not in ("", "--") else 0.0


def _row(portfolio, folio, key, name, date, typ, desc, amount, units, nav):
    return {"portfolio": portfolio, "folio": folio, "amc": "Interactive Brokers", "scheme": name,
            "isin": key, "amfi": "", "date": date, "type": typ, "description": desc,
            "amount": amount, "units": units, "nav": nav, "balance": None}


def rupees_only(sections: dict) -> tuple[dict, dict]:
    """(sections without the rows in other currencies, {currency: number of trades and transfers left out}).
    Nothing here converts currencies: a trade in pounds must not be read as one in rupees."""
    out, foreign = {}, {}
    for sec, rows in sections.items():
        keep = []
        for r in rows:
            cur = (r.get("Currency") or "INR").strip()
            if cur.upper() == "INR":
                keep.append(r)
            elif not cur.lower().startswith("total") and (
                    sec == "Trades" and r.get("DataDiscriminator") in ("Order", "Trade") or sec == "Transfers" and r.get("Symbol")):
                foreign[cur] = foreign.get(cur, 0) + 1
        out[sec] = keep
    return out, foreign


def ibkr_transactions(sections: dict, portfolio: str, account: str) -> tuple[list[dict], list[str]]:
    """IBKR activity-statement sections -> transaction rows (see EQ_INTERNAL / EQ_EXTERNAL).

    Checked on real IBKR India exports: the 'Transaction Fees' row that carries the security's
    name is already inside the trade's Comm/Fee; rows starting 'IN ' (stamp duty, STT) are
    charged on top.  With that rule the reconstructed cash balance came to ₹0.00.
    """
    folio, ck, cn = account or "IBKR", "IBKR:CASH", "Cash at Interactive Brokers"
    rows, notes = [], []

    def cash(date, delta, desc):
        rows.append(_row(portfolio, folio, ck, cn, date, "CASH_IN" if delta > 0 else "CASH_OUT",
                         desc, delta, delta, 1.0))

    def excluded(date, delta, sym, what="Derivatives"):
        """Derivatives (and rupees changed into another currency) are not part of this book: the cash they used is treated as money moved out
        of the account (and any money they returned as moved in), so cash still reconciles and the
        option's profit or loss stays out of every XIRR here."""
        if delta:
            rows.append(_row(portfolio, folio, ck, cn, date, "CASH_DEPOSIT" if delta > 0 else "CASH_WITHDRAWAL",
                             f"{what}: {sym} excluded from this book - cash treated as moved out",
                             delta, delta, 1.0))
        msg = f"{what} excluded: {sym}"
        if msg not in notes:
            notes.append(msg)

    for r in sections.get("Trades", []):
        if r.get("DataDiscriminator") not in ("Order", "Trade") or not r.get("Symbol"):
            continue
        sym, d = r["Symbol"], r["Date/Time"].split(",")[0].strip()
        qty, comm = _num(r["Quantity"]), _num(r["Comm/Fee"])
        if r.get("Asset Category", "").lower().startswith("forex"):
            excluded(d, _num(r["Proceeds"]), sym, "Currency conversion")
            continue
        delta = _num(r["Proceeds"]) + comm
        if is_derivative(r.get("Asset Category", "")):
            excluded(d, delta, sym)
            continue
        typ = "EQ_BUY" if qty > 0 else "EQ_SELL"
        rows.append(_row(portfolio, folio, f"IBKR:{sym}", sym, d, typ,
                         f"{r.get('Asset Category', '')}: {'buy' if qty > 0 else 'sell'} {abs(qty):g} @ "
                         f"{r.get('T. Price', '')}, comm {comm:.2f} {r.get('Code', '')}".strip(),
                         -delta, qty, _num(r.get("T. Price"))))
        cash(d, delta, f"{typ} {sym}")
    for r in sections.get("Transaction Fees", []):
        desc = r.get("Description", "")
        if not desc.startswith("IN ") or not r.get("Symbol"):
            continue
        sym, d, amt = r["Symbol"], r["Date/Time"].split(",")[0].strip(), _num(r["Amount"])
        if is_derivative(r.get("Asset Category", "")):
            excluded(d, amt, sym)
            continue
        rows.append(_row(portfolio, folio, f"IBKR:{sym}", sym, d, "EQ_FEE", desc, -amt, None, None))
        cash(d, amt, f"{desc} {sym}")
    for r in sections.get("Transfers", []):
        sym = r.get("Symbol")
        if not sym:
            continue
        sign = 1 if r.get("Direction", "In") == "In" else -1
        qty, mv, d = sign * _num(r.get("Qty")), _num(r.get("Market Value")), r["Date"]
        src_acct = f"{r.get('Xfer Company', '')} {r.get('Xfer Account', '')}".strip()
        if abs(qty - round(qty)) > 1e-9:
            rows.append(_row(portfolio, folio, f"IBKR:{sym}", sym, d, "EQ_UNITS",
                             f"Fractional transfer {r.get('Direction')} {abs(qty):g} units (value {mv:,.2f}) "
                             f"from {src_acct}: treated as IDCW reinvestment, no cash", None, qty, None))
            notes.append(f"{d} {sym}: fractional transfer {qty:g} treated as IDCW reinvestment (units only)")
            continue
        if not mv:
            notes.append(f"!! {d} {sym}: transfer of {qty:g} with no market value - counted at zero cost")
        rows.append(_row(portfolio, folio, f"IBKR:{sym}", sym, d, "EQ_XFER_IN" if qty > 0 else "EQ_XFER_OUT",
                         f"Transfer {r.get('Direction')} at market value, {src_acct}",
                         mv if qty > 0 else -mv, qty, mv / abs(qty) if qty and mv else None))
    for r in sections.get("Deposits & Withdrawals", []):
        amt = _num(r.get("Amount"))
        if amt:
            rows.append(_row(portfolio, folio, ck, cn, r["Settle Date"],
                             "CASH_DEPOSIT" if amt > 0 else "CASH_WITHDRAWAL", r.get("Description", ""),
                             amt, amt, 1.0))
    for sec in ("Dividends", "Withholding Tax", "Corporate Actions", "Interest", "Fees", "Other Fees"):
        if sections.get(sec):
            notes.append(f"!! Section '{sec}' is in the export but NOT used - record what matters in "
                         f"{portfolio}_adjustments.csv / {portfolio}_dividends.csv")
    return rows, notes


def is_derivative(asset_category: str) -> bool:
    a = asset_category.lower()
    return "option" in a or "future" in a


def ibkr_open_positions(sections: dict) -> dict:
    out = {}
    for r in sections.get("Open Positions", []):
        if r.get("Symbol") and r.get("DataDiscriminator", "Summary") in ("Summary", ""):
            out[r["Symbol"]] = out.get(r["Symbol"], 0.0) + _num(r.get("Quantity"))
    return out


def ibkr_extra_rows(data_dir: Path, p: str, info: dict) -> list[dict]:
    """Rows from the two hand-kept files: corporate actions and dividends paid to the bank."""
    folio, out = info.get("account") or "IBKR", []
    adj, div = data_dir / f"{p}_adjustments.csv", data_dir / f"{p}_dividends.csv"
    hist = data_dir / f"{p}_history.csv"
    for path, fields in ((adj, ADJ_FIELDS), (div, DIV_FIELDS), (hist, HIST_FIELDS)):
        if not path.exists():
            write_csv(path, [], fields)
    for r in read_csv(adj):
        if r.get("symbol") and r.get("units") and r.get("date"):
            out.append(_row(p, folio, f"IBKR:{r['symbol'].strip()}", r["symbol"].strip(), r["date"].strip(),
                            "EQ_UNITS", f"Adjustment: {r.get('note', '')}".strip(), None, _num(r["units"]), None))
    for r in read_csv(hist):
        if r.get("symbol") and r.get("units") and r.get("amount") and r.get("date"):
            out.append(_row(p, folio, f"IBKR:{r['symbol'].strip()}", r["symbol"].strip(), r["date"].strip(),
                            "EQ_HIST_BUY", f"Bought before the transfer: {r.get('note', '')}".strip(),
                            abs(_num(r["amount"])), _num(r["units"]),
                            abs(_num(r["amount"])) / _num(r["units"]) if _num(r["units"]) else None))
    for r in read_csv(div):
        if r.get("symbol") and r.get("amount") and r.get("date"):
            out.append(_row(p, folio, f"IBKR:{r['symbol'].strip()}", r["symbol"].strip(), r["date"].strip(),
                            "EQ_DIVIDEND", f"Dividend to bank: {r.get('note', '')}".strip(),
                            -abs(_num(r["amount"])), None, None))
    return out


def apply_history(txs: list[dict]) -> list[str]:
    """Where <P>_history.csv documents how shares that were later transferred in were bought,
    use those purchases instead of the transfer's market value.  Only when they add up: history
    units + adjustments dated before the transfer (splits, bonuses) must equal the shares
    transferred.  Otherwise the history rows are dropped and the transfer-at-market-value stays,
    so nothing is ever counted twice.  Edits `txs` in place; returns messages."""
    msgs = []
    hist_keys = {t["isin"] for t in txs if t["type"] == "EQ_HIST_BUY"}
    for key in sorted(hist_keys):
        xfers = [t for t in txs if t["isin"] == key and t["type"] == "EQ_XFER_IN"]
        hist = [t for t in txs if t["isin"] == key and t["type"] == "EQ_HIST_BUY"]
        sym = key.split(":", 1)[1]
        if len(xfers) != 1:
            msgs.append(f"!! {sym}: history ignored - expected exactly one transfer-in, found {len(xfers)}")
            for t in hist:
                txs.remove(t)
            continue
        x = xfers[0]
        late = [t for t in hist if t["date"] > x["date"]]
        pre = sum(t["units"] for t in hist) + sum(
            t["units"] or 0 for t in txs if t["isin"] == key and t["type"] == "EQ_UNITS" and t["date"] < x["date"])
        if late or abs(pre - x["units"]) > 1e-6:
            why = "a purchase is dated after the transfer" if late else \
                f"history + earlier adjustments = {pre:g} shares, transfer = {x['units']:g}"
            msgs.append(f"!! {sym}: history ignored ({why}); transfer kept at market value")
            for t in hist:
                txs.remove(t)
            continue
        cost = sum(t["amount"] for t in hist)
        x.update(type="EQ_UNITS", units=0.0, nav=None, amount=None,
                 description=f"Transfer in of {x['units']:g} shares (market value {x['amount']:,.2f}) - "
                             f"cost taken from history: {len(hist)} purchase(s), {cost:,.2f}")
        msgs.append(f"{sym}: original purchases used ({len(hist)} purchase{'s' if len(hist) > 1 else ''} from {min(t['date'] for t in hist)}, "
                    f"cost {fmt_inr(cost)}) instead of the {x['date']} transfer value")
    for key in sorted({t["isin"] for t in txs if t["type"] == "EQ_XFER_IN"} - hist_keys):
        x = min((t for t in txs if t["isin"] == key and t["type"] == "EQ_XFER_IN"), key=lambda t: t["date"])
        early = [t for t in txs if t["isin"] == key and t["type"] == "EQ_UNITS" and t["date"] < x["date"]
                 and (t["description"] or "").startswith("Adjustment")]
        if early:
            msgs.append(f"!! {key.split(':', 1)[1]}: an adjustment is dated before the shares were transferred in - "
                        "the transferred quantity already includes it, so it is counted twice. Remove it, or "
                        "add the original purchases to the history file.")
    return msgs


def ibkr_schemes(txs: list[dict], info: dict, eq_map: dict) -> list[dict]:
    """One pseudo-scheme per broker position.  Closing units come from IBKR's Open Positions when
    the export has them (so 'Units check' is a real check), else from the transactions."""
    reported = info.get("open_positions") or {}
    by = defaultdict(list)
    for t in txs:
        by[t["isin"]].append(t)
    out = []
    for key, rows in by.items():
        sym = key.split(":", 1)[1]
        units = sum(t["units"] or 0.0 for t in rows)
        close = reported.get(sym, units) if reported and not is_cash(key) else units
        priced = sorted((t for t in rows if t["nav"]), key=lambda t: t["date"])
        m = eq_map.get(key, {})
        out.append({"portfolio": rows[0]["portfolio"], "folio": rows[0]["folio"], "amc": rows[0]["amc"],
                    "scheme": m.get("name") or rows[0]["scheme"], "isin": key, "amfi": "",
                    "close_units": close, "cas_nav": priced[-1]["nav"] if priced else None,
                    "cas_nav_date": priced[-1]["date"] if priced else "", "cas_value": None, "cas_cost": None})
    return out


def dividend_per_share(purpose: str, face_value: float = 0.0) -> float:
    """Rupees per share declared in an NSE corporate-action purpose, summing every dividend in it:
    'Interim Dividend - Rs 5.25 Per Share' -> 5.25;  'Final Dividend - Rs 2 / Special Dividend - Rs 3'
    -> 5.0;  'Dividend Final Rs 16 + Special Rs 5 Per Share' -> 21.0;  'Dividend - 50%' with face
    value 10 -> 5.0.  A face-value mention ('of face value Rs 2') is not a dividend.  Non-dividend
    actions (splits, bonuses, AGMs) -> 0."""
    total = 0.0
    for seg in re.split(r"\s*/\s*|;|\band\b", purpose, flags=re.I):
        if "dividend" not in seg.lower():
            continue
        found = False
        for m in re.finditer(r"(?:rs|re|inr|₹)\s*\.?\s*[-:]?\s*(\d+(?:\.\d+)?)", seg, re.I):
            if re.search(r"(face\s*value|\bf\.?\s*v\.?)\W*(of\W*)?$", seg[:m.start()], re.I):
                continue
            total += float(m.group(1))
            found = True
        if not found:
            m = re.search(r"(\d+(?:\.\d+)?)\s*%", seg)
            if m and face_value:
                total += float(m.group(1)) * face_value / 100
    return round(total, 6)


def auto_dividends(p: str, txs: list[dict], actions: list[dict], eq_map: dict, eligible: set,
                   manual_keys: set, folio: str) -> tuple[list[dict], list[str]]:
    """Dividend rows from NSE corporate actions: rupees per share x shares held at the close of the
    day before the ex-date (from the transactions, including adjustments).  Dated on the ex-date.
    Gross of TDS - the TDS is tax already paid on your behalf, not a cost of the investment."""
    by_nse = {m["nse_symbol"]: key for key, m in eq_map.items() if key in eligible}
    held = defaultdict(list)
    for t in txs:
        if t["isin"] in eligible and t["units"]:
            held[t["isin"]].append((t["date"], t["units"]))
    rows, log, seen = [], [], set()
    today = dt.date.today().isoformat()
    for a in sorted(actions, key=lambda a: a["ex_date"]):
        key = by_nse.get(a["symbol"])
        dps = dividend_per_share(a["purpose"], a["face_value"])
        if not key or dps <= 0 or a["ex_date"] > today:
            continue
        if (key, a["ex_date"], a["purpose"]) in seen:
            continue
        seen.add((key, a["ex_date"], a["purpose"]))
        if (key, a["ex_date"]) in manual_keys:
            log.append(f"{a['ex_date']} {a['symbol']}: in {p}_dividends.csv - auto value skipped")
            continue
        shares = round(sum(u for d, u in held[key] if d < a["ex_date"]), 6)
        if shares <= 0:
            continue
        amt = round(dps * shares, 2)
        sym = key.split(":", 1)[1]
        rows.append(_row(p, folio, key, sym, a["ex_date"], "EQ_DIVIDEND",
                         f"Auto: {a['purpose']} x {shares:g} shares (NSE corporate action, ex-date)",
                         -amt, None, None))
        log.append(f"{a['ex_date']} {sym:<12} {dps:>8.2f}/sh x {shares:>8g} = {fmt_inr(amt)}")
    return rows, log


def ca_files(data_dir: Path) -> list[Path]:
    """NSE corporate-action downloads: CF-CA-equities-<SYMBOL>-<date>.csv as NSE names them (or
    corporate_actions*.csv), in the data folder or its corporate_actions sub-folder."""
    found = set()
    for d in (data_dir, data_dir / "corporate_actions"):
        for pat in ("CF-CA-*.csv", "corporate_actions*.csv"):
            found.update(d.glob(pat))
    return sorted(found)


def load_corporate_actions(data_dir: Path, fetched: list[dict]) -> list[dict]:
    """Merge: freshly fetched + cache (nse_corporate_actions.csv) + any CSVs downloaded from
    nseindia.com saved as corporate_actions*.csv in the data folder.  The cache is rewritten."""
    cache = data_dir / "nse_corporate_actions.csv"
    rows = list(fetched)
    if cache.exists():
        rows += [{**r, "face_value": _num(r.get("face_value"))} for r in read_csv(cache)]
    for f in ca_files(data_dir):
        rows += src.read_ca_csv(f)
    uniq = {(r["symbol"], r["ex_date"], r["purpose"]): r for r in rows}
    out = sorted(uniq.values(), key=lambda r: (r["symbol"], r["ex_date"]))
    write_csv(cache, out, ["symbol", "purpose", "ex_date", "face_value"])
    return out


def ibkr_default_class(key: str, rows: list[dict]) -> tuple[str, str]:
    sym = key.split(":", 1)[1]
    if is_cash(key):
        return "Cash", "1"
    if "LIQUID" in sym.upper():
        return "Debt", "1"
    if any("Options" in (t.get("description") or "") for t in rows) or sym.endswith((" P", " C")):
        return "Options", ""
    return "Equity", "3"


def load_eq_map(data_dir: Path) -> dict:
    path = data_dir / "equity_map.csv"
    return {r["key"]: {k: (r.get(k) or "") for k in EQ_MAP_FIELDS} for r in read_csv(path)} if path.exists() else {}


def extend_eq_map(data_dir: Path, keys, nse: dict | None = None):
    """Add broker symbols to equity_map.csv; fill ISIN/name from the NSE file where blank."""
    em = load_eq_map(data_dir)
    for key in keys:
        if is_cash(key) or not key.startswith("IBKR:"):
            continue
        sym = key.split(":", 1)[1]
        em.setdefault(key, {"key": key, "symbol": sym, "nse_symbol": IBKR_NSE_ALIAS.get(sym, sym),
                            "isin": "", "name": ""})
    for m in em.values():
        rec = (nse or {}).get(m["nse_symbol"])
        if rec:
            m["isin"] = m["isin"] or rec["isin"]
            m["name"] = m["name"] or rec["name"]
    write_csv(data_dir / "equity_map.csv", list(em.values()), EQ_MAP_FIELDS)
    return em


# ---------------------------------------------------------------- paired sleeves ----
def load_sleeves(data_dir: Path) -> list[dict]:
    """sleeves.csv: one row per fund in a pair you rebalance with new money only.
    sleeve,side,portfolio,isin,start_date,note  - e.g. two sides 'Fund A' and 'Fund B'."""
    path = data_dir / "sleeves.csv"
    if not path.exists():
        return []
    return [{k: (r.get(k) or "").strip() for k in SLEEVE_FIELDS} for r in read_csv(path)
            if r.get("sleeve") and r.get("isin") and r.get("start_date")]


def sleeve_fund(rows: list[dict], start: str) -> tuple[float, list]:
    """Units still held from purchases dated on/after `start`, and the cash flows that belong to
    them.  Redemptions use first-in-first-out, as the tax rules do within a folio: they draw on
    the oldest (pre-start) units first, and only the part that reaches post-start units counts."""
    lots, flows = [], []
    for t in sorted(rows, key=lambda t: t["date"]):
        cf, _, _ = cash_flow(t)
        u = t["units"] or 0.0
        d = dt.date.fromisoformat(t["date"])
        if u > 0:
            lots.append([t["date"], u])
            if t["date"] >= start and cf:
                flows.append((d, cf))
        elif u < 0:
            need, from_sleeve = -u, 0.0
            while need > 1e-9 and lots:
                take = min(lots[0][1], need)
                if lots[0][0] >= start:
                    from_sleeve += take
                lots[0][1] -= take
                need -= take
                if lots[0][1] <= 1e-9:
                    lots.pop(0)
            if from_sleeve and cf:
                flows.append((d, cf * from_sleeve / -u))
        elif t["date"] >= start and cf:  # stamp duty / charges on a post-start purchase
            flows.append((d, cf))
    return round(sum(q for dd, q in lots if dd >= start), 3), flows


def compute_sleeves(sleeves: list[dict], txs_by_p: dict, navs: dict, end_default: dt.date) -> list[dict]:
    out = []
    for name in dict.fromkeys(s["sleeve"] for s in sleeves):
        rows = [s for s in sleeves if s["sleeve"] == name]
        start = min(s["start_date"] for s in rows)
        sides = []
        for side in dict.fromkeys(s["side"] for s in rows):
            funds = []
            for s in (x for x in rows if x["side"] == side):
                txs = [t for t in txs_by_p.get(s["portfolio"], []) if t["isin"] == s["isin"]]
                units, flows = sleeve_fund(txs, s["start_date"])
                n = navs.get(s["isin"], {})
                value = units * n.get("nav", 0.0)
                end = n.get("date", end_default)
                funds.append({"isin": s["isin"], "portfolio": s["portfolio"], "start": s["start_date"],
                              "scheme": txs[0]["scheme"] if txs else s["isin"], "units": units,
                              "value": value, "flows": flows, "end": end,
                              "invested": -sum(c for _, c in flows if c < 0),
                              "xirr": xirr1y(flows + [(end, value)]) if flows else None})
            fl = [f for fu in funds for f in fu["flows"]]
            end = max([f["end"] for f in funds] + [end_default])
            v = sum(f["value"] for f in funds)
            sides.append({"side": side, "funds": funds, "value": v, "flows": fl, "end": end,
                          "invested": sum(f["invested"] for f in funds),
                          "xirr": xirr1y(fl + [(end, v)]) if fl else None})
        allf = [f for sd in sides for f in sd["flows"]]
        end = max(sd["end"] for sd in sides)
        v = sum(sd["value"] for sd in sides)
        out.append({"name": name, "start": start, "sides": sides, "value": v, "end": end, "flows": allf,
                    "xirr": xirr1y(allf + [(end, v)]) if allf else None})
    return out


# -------------------------------------------------------------------- benchmark ----
# A real index fund as the yardstick, for everyone who hasn't downloaded the index itself (NSE doesn't allow its index data to be
# passed on, so it can't come with the app). AMFI code 120716: UTI Nifty 50 Index Fund, Direct Plan, Growth.
INDEX_FUND, INDEX_FUND_CODE = "UTI Nifty 50 Index Fund", "120716"


def load_index_fund(data_dir: Path) -> list:
    """Its NAVs, if they were fetched: [(date, nav)]."""
    path = data_dir / "benchmark_fund" / f"{INDEX_FUND_CODE}.csv"
    if not path.exists():
        return []
    with open(path, newline="", encoding="utf-8") as fh:
        return [(dt.date.fromisoformat(d), float(v)) for d, v in csv.reader(fh)]


def load_benchmark(data_dir: Path) -> tuple[str, list]:
    """Every CSV in the data folder's 'benchmark' sub-folder, merged into one daily series; without any, the index fund."""
    folder = data_dir / "benchmark"
    if not any(folder.glob("*.csv")):
        fund = load_index_fund(data_dir)
        return (INDEX_FUND, fund) if fund else ("", [])
    levels, name = {}, ""
    for f in sorted(folder.glob("*.csv")):
        try:
            n, rows = src.read_index_csv(f)
        except ValueError as e:
            print(f"!! benchmark: {e}")
            continue
        name = name or n or f.stem.split("_")[0].strip()
        levels.update(dict(rows))
    if not name:
        name = "the index"
    series = sorted(levels.items())
    for (a, _), (b, _) in zip(series, series[1:]):
        if (b - a).days > 10:   # markets never shut this long: a file is missing
            print(f"!! benchmark: no index values between {a:%d-%b-%Y} and {b:%d-%b-%Y} - download that period too.")
    return name, series


def level_on(series: list, d: dt.date):
    """Index level at the close of `d`, or of the last trading day before it."""
    import bisect
    i = bisect.bisect_right(series, (d, float("inf"))) - 1
    return series[i] if i >= 0 else None


def pme(flows: list, end: dt.date, series: list):
    """Public-market equivalent: every rupee in goes into the index on that day, every rupee out
    comes out of it.  Returns (value of that index position at `end`, its XIRR, end level date) -
    or None when the index history doesn't reach back to the first cash flow."""
    if not flows or not series or min(d for d, _ in flows) < series[0][0]:
        return None
    units = 0.0
    for d, cf in flows:
        units += -cf / level_on(series, d)[1]
    le = level_on(series, end)
    value = units * le[1]
    return value, (xirr1y(flows + [(end, value)]) if value > 0 else None), le[0]


def ks_pme(flows: list, end: dt.date, value: float, series: list):
    """Kaplan-Schoar PME: (money taken out + value now) / money put in, each grown at the index
    from its date to `end`.  1.00 = matched the index; 1.25 = 25% more than the index would have
    given.  Never negative, so it still works when big withdrawals drive the index position below 0."""
    if not flows or not series or min(d for d, _ in flows) < series[0][0]:
        return None
    le = level_on(series, end)[1]
    grow = lambda d: le / level_on(series, d)[1]
    put_in = sum(-cf * grow(d) for d, cf in flows if cf < 0)
    taken = sum(cf * grow(d) for d, cf in flows if cf > 0)
    return (taken + value) / put_in if put_in else None


def benchmark_rows(results, sleeves, series) -> list[dict]:
    """The comparisons: each portfolio (since start, held today, equity held today), each equity
    holding, each side of a pair, and all portfolios together."""
    out = []

    def add(p, what, flows, end, value):
        if not flows:
            return
        b = pme(flows, end, series)
        first = min(d for d, _ in flows)
        out.append({"portfolio": p, "what": what, "from": first, "to": end, "flows": len(flows),
                    "value": value, "xirr": xirr1y(flows + [(end, value)]), "ks": ks_pme(flows, end, value, series),
                    "b_value": b[0] if b else None, "b_xirr": b[1] if b else None,
                    "b_date": b[2] if b else None,
                    "note": "" if b else f"index data starts after {first:%d-%b-%Y}"})

    for res in results:
        p = res["portfolio"]
        add(p, "Whole portfolio since start, incl. closed", res["flows"], res["end"], res["value"])
        add(p, "Held today (all asset classes)", res["flows_current"], res["end"], res["value"])
        if res["flows_equity"] and len(res["flows_equity"]) != len(res["flows_current"]):
            add(p, "Equity held today", res["flows_equity"], res["end"], res["value_equity"])
        for g in sorted(res["equity_groups"], key=lambda g: -sum(r["value"] for r in res["rows"] if r["group"] == g)):
            members = [r for r in res["rows"] if r["group"] == g]
            add(p, "  " + " + ".join(m["short_name"] or m["scheme"] for m in members),
                res["flows_by_group"].get(g, []), res["group_end"].get(g, res["end"]), sum(m["value"] for m in members))
    if len(results) > 1:
        end = max(r["end"] for r in results)
        add("All", "All portfolios since start", [f for r in results for f in r["flows"]], end,
            sum(r["value"] for r in results))
        add("All", "All portfolios, held today", [f for r in results for f in r["flows_current"]], end,
            sum(r["value"] for r in results))
    for slv in sleeves or []:
        for sd in slv["sides"]:
            add(f"Pair {slv['name']}", f"{sd['side']} (since {slv['start']})", sd["flows"], sd["end"], sd["value"])
    return out


# ---------------------------------------------------------------------- history ----
HISTORY_FIELDS = ["date", "portfolio", "value", "money_in", "money_out", "net_in", "gain", "xirr",
                  "value_equity", "prices_as_of"]


def history_rows(results: list[dict], day: dt.date) -> list[dict]:
    """One row per portfolio (and ALL, when there is more than one) for the snapshot on `day`.
    net_in = money put in minus money taken out (redemptions, withdrawals, dividends) since the start."""
    rows = []
    for r in results:
        rows.append({"date": day.isoformat(), "portfolio": r["portfolio"], "value": round(r["value"], 2),
                     "money_in": round(r["invested"], 2), "money_out": round(r["withdrawn"], 2),
                     "net_in": round(r["invested"] - r["withdrawn"], 2), "gain": round(r["gain"], 2),
                     "xirr": "" if r["xirr"] is None else round(r["xirr"], 6),
                     "value_equity": round(r["value_equity"], 2), "prices_as_of": r["end"].isoformat()})
    if len(results) > 1:
        end, v = max(r["end"] for r in results), sum(r["value"] for r in results)
        x = xirr1y([fl for r in results for fl in r["flows"]] + [(end, v)])
        tot = lambda k: round(sum(float(rr[k]) for rr in rows), 2)
        rows.append({"date": day.isoformat(), "portfolio": "ALL", "value": tot("value"),
                     "money_in": tot("money_in"), "money_out": tot("money_out"), "net_in": tot("net_in"),
                     "gain": tot("gain"), "xirr": "" if x is None else round(x, 6),
                     "value_equity": tot("value_equity"), "prices_as_of": end.isoformat()})
    return rows


def merge_history(old: list[dict], new: list[dict]) -> list[dict]:
    """A rebuild on the same day replaces that day's snapshot; other days are kept."""
    days = {r["date"] for r in new}
    return sorted([r for r in old if r["date"] not in days] + new, key=lambda r: (r["date"], r["portfolio"]))


def record_history(data_dir: Path, results: list[dict], day: dt.date) -> list[dict]:
    """Append today's snapshot to history.csv (one line per portfolio per build day)."""
    path = data_dir / "history.csv"
    rows = merge_history(read_csv(path) if path.exists() else [], history_rows(results, day))
    write_csv(path, rows, HISTORY_FIELDS)
    return rows


def load_manual_prices(data_dir: Path) -> dict:
    path = data_dir / "prices.csv"
    if not path.exists():
        write_csv(path, [], PRICE_FIELDS)
        return {}
    out = {}
    for r in read_csv(path):
        try:
            out[r["symbol"].strip()] = {"nav": _num(r["price"]), "date": dt.date.fromisoformat(r["date"].strip()),
                                        "source": "manual", "amfi": "", "name": r.get("note", ""), "category": ""}
        except (ValueError, KeyError):
            continue
    return out


def portfolios_in(data_dir: Path) -> list[str]:
    return sorted(p.name[: -len("_info.json")] for p in data_dir.glob("*_info.json"))


def load_fund_map(data_dir: Path) -> dict:
    path = data_dir / "fund_map.csv"
    if not path.exists():
        return {}
    return {r["isin"]: {k: (r.get(k) or "") for k in FUND_MAP_FIELDS} for r in read_csv(path)}


def extend_fund_map(data_dir: Path, schemes: list[dict]):
    """Append ISINs not yet in fund_map.csv.  Existing rows are left exactly as they are."""
    fmap = load_fund_map(data_dir)
    added = 0
    for s in schemes:
        if s["isin"] in fmap:
            continue
        grp = segregation_parent(s, schemes) if "segregat" in s["scheme"].lower() else ""
        fmap[s["isin"]] = {"isin": s["isin"], "scheme": s["scheme"], "short_name": "",
                           "basket": s.get("default_basket", ""), "asset_class": s.get("default_class", ""),
                           "xirr_group": s.get("default_group", grp), "category": ""}
        added += 1
    write_csv(data_dir / "fund_map.csv", list(fmap.values()), FUND_MAP_FIELDS)
    return added


def classify_fund_map(data_dir: Path, navs: dict) -> list[str]:
    """Record the AMFI category; fill basket/asset_class only where BOTH are blank."""
    fmap = load_fund_map(data_dir)
    filled = []
    for isin, m in fmap.items():
        cat = (navs.get(isin) or {}).get("category", "")
        if cat:
            m["category"] = cat
        if not m["basket"] and not m["asset_class"] and m["category"]:
            ac, b = default_class(m["category"], m["scheme"])
            if b:
                m["asset_class"], m["basket"] = ac, b
                filled.append(f"{m['scheme'][:50]} -> basket {b}, {ac}")
    write_csv(data_dir / "fund_map.csv", list(fmap.values()), FUND_MAP_FIELDS)
    return filled


def load_other_assets(data_dir: Path) -> list[dict]:
    path = data_dir / "other_assets.csv"
    if not path.exists():
        write_csv(path, [], OTHER_FIELDS)
        return []
    out = []
    for r in read_csv(path):
        try:
            v = float(str(r.get("value", "")).replace(",", "").replace("₹", ""))
        except ValueError:
            continue
        out.append({**{k: (r.get(k) or "").strip() for k in OTHER_FIELDS}, "value": v})
    return out


def load_nav_cache(data_dir: Path) -> dict:
    path = data_dir / "nav_latest.csv"
    if not path.exists():
        return {}
    out = {}
    for r in read_csv(path):
        if r["source"].startswith(("AMFI", "NSE")):
            out[r["isin"]] = {"nav": float(r["nav"]), "date": dt.date.fromisoformat(r["date"]),
                              "source": r["source"], "amfi": r["amfi"], "name": r["name"],
                              "category": r.get("category", "")}
    return out


# ======================================================================== workbook ====
def indian_grouping(wb, inr_format: str):
    """Conditional number formats on every rupee cell: crore grouping at +/- 1 crore and lakh
    grouping for negatives of 1 lakh or more (single-section formats, so Excel adds the minus)."""
    from openpyxl.formatting.rule import Rule
    from openpyxl.styles.differential import DifferentialStyle
    from openpyxl.styles.numbers import NumberFormat

    crore = DifferentialStyle(numFmt=NumberFormat(numFmtId=190, formatCode="##\\,##\\,##\\,##0"))
    lakh = DifferentialStyle(numFmt=NumberFormat(numFmtId=191, formatCode="##\\,##\\,##0"))
    for ws in wb.worksheets:
        cols = defaultdict(list)
        for row in ws.iter_rows():
            for c in row:
                if c.number_format == inr_format:
                    cols[c.column_letter].append(c.row)
        ranges = []
        for col, rows in cols.items():
            start = prev = rows[0]
            for r in rows[1:] + [None]:
                if r is not None and r == prev + 1:
                    prev = r
                    continue
                ranges.append(f"{col}{start}:{col}{prev}" if prev > start else f"{col}{start}")
                if r is not None:
                    start = prev = r
        if not ranges:
            continue
        sq = " ".join(ranges)
        ws.conditional_formatting.add(sq, Rule(type="cellIs", operator="notBetween",
                                               formula=["-9999999.5", "9999999.5"], dxf=crore))
        ws.conditional_formatting.add(sq, Rule(type="cellIs", operator="lessThanOrEqual",
                                               formula=["-99999.5"], dxf=lakh))


def build_workbook(path: Path, results: list[dict], infos: dict, txs_by_p: dict,
                   navs: dict, nav_note: str, others: list[dict], sleeves: list[dict] | None = None,
                   bench: tuple | None = None, history: list[dict] | None = None):
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L

    built = dt.datetime.now()
    nav_asof = max(r["end"] for r in results)
    FONT = "Arial"
    f_norm = Font(name=FONT, size=10)
    f_bold = Font(name=FONT, size=10, bold=True)
    f_head = Font(name=FONT, size=10, bold=True, color="FFFFFF")
    f_grey = Font(name=FONT, size=10, color="808080")
    f_blue = Font(name=FONT, size=10, color="0000FF")
    f_green = Font(name=FONT, size=10, color="008000")
    f_title = Font(name=FONT, size=13, bold=True)
    fill = lambda c: PatternFill("solid", fgColor=c)
    fill_head, fill_total = fill("305496"), fill("D9E1F2")
    POS = dict(font=Font(name=FONT, color="006100"), fill=fill("C6EFCE"))
    NEG = dict(font=Font(name=FONT, color="9C0006"), fill=fill("FFC7CE"))
    AMBER = dict(fill=fill("FFEB9C"), font=Font(name=FONT, color="9C5700"))
    top = Border(top=Side(style="thin", color="000000"))
    # Excel prints the last section of a conditional format WITHOUT the minus sign, so the
    # sections are: lakh grouping for >= 1 lakh, plain below that, and an explicit '-' for every
    # negative. Crores and big negatives get their grouping from conditional formats (end of build).
    INR = '[>=100000]##\\,##\\,##0;[>=0]##,##0;-##,##0'
    INR_AXIS = '[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;##,##0'
    UNITS, NAVF, PCT, DATE = "#,##0.000", "#,##0.0000", "0.00%;-0.00%;-", "dd-mmm-yyyy"
    stamp = f"NAV as of {nav_asof:%d-%b-%Y}  |  built {built:%d-%b-%Y %H:%M}"

    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_bsk = wb.create_sheet("Baskets")

    def header(ws, row, names, widths=None):
        for i, n in enumerate(names, 1):
            c = ws.cell(row=row, column=i, value=n)
            c.font, c.fill = f_head, fill_head
            c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[row].height = 30
        if widths:
            for i, w in enumerate(widths, 1):
                ws.column_dimensions[L(i)].width = w

    def style_row(ws, row, ncols, font=f_norm, fmts=None, rowfill=None):
        for i in range(1, ncols + 1):
            c = ws.cell(row=row, column=i)
            c.font = font
            if rowfill:
                c.fill = rowfill
            if fmts and i in fmts:
                c.number_format = fmts[i]

    def posneg(ws, rng, first_cell):
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({first_cell}),{first_cell}>0.000001)"], **POS))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({first_cell}),{first_cell}<-0.000001)"], **NEG))

    # ---------------- NAV sheet
    ws_nav_rows = sorted(navs.items(), key=lambda kv: kv[1]["name"])
    nav_last = max(2, len(ws_nav_rows) + 1)

    # ---------------- per-portfolio sheets
    hcols = ["Basket", "Asset class", "AMC", "Fund", "ISIN / ID", "AMFI code", "Folio(s)", "Status",
             "Units", "NAV", "NAV date", "NAV source", "Current value (₹)", "Invested (₹)",
             "Withdrawn (₹)", "Gain (₹)", "XIRR group", "XIRR", "Cost of units held, CAS (₹)",
             "First txn", "Last txn", "CAS closing units", "Units check"]
    hwidths = [8, 11, 22, 52, 14, 9, 22, 8, 13, 11, 12, 11, 15, 15, 15, 15, 14, 9, 15, 12, 12, 13, 9]
    hfmts = {9: UNITS, 10: NAVF, 11: DATE, 13: INR, 14: INR, 15: INR, 16: INR, 18: PCT, 19: INR,
             20: DATE, 21: DATE, 22: UNITS, 23: UNITS}
    tcols = ["Date", "Folio", "AMC", "Scheme", "ISIN", "Type", "Description", "Amount (₹)",
             "Units", "NAV", "Balance units", "Cash flow (₹)", "External", "XIRR group"]
    twidths = [12, 16, 22, 50, 14, 16, 46, 14, 13, 11, 13, 14, 9, 14]

    sheets = {}   # p -> dict(cur, all, tx, cur_rows, all_rows, cur_total, all_total, tlast)

    def write_holdings(ws, title, rows, tn, tlast, note):
        ws.cell(row=1, column=1, value=title).font = f_title
        ws.cell(row=2, column=1, value=stamp + "   " + note).font = f_grey
        header(ws, 3, hcols, hwidths)
        first, rowmap = 4, {}
        for i, f in enumerate(rows):
            r = first + i
            rowmap[f["isin"]] = r
            E = f"$E{r}"
            look = lambda col, dflt: (f"=IFERROR(INDEX(NAV!${col}$2:${col}${nav_last},"
                                      f"MATCH({E},NAV!$A$2:$A${nav_last},0)),{dflt})")
            vals = [
                f["basket"], f["asset_class"], f["amc"], f["short_name"] or f["scheme"], f["isin"],
                f["amfi"], ", ".join(f["folios"]), "Open" if f["open"] else "Closed",
                f"=ROUND(SUMIFS({tn}!$I$2:$I${tlast},{tn}!$E$2:$E${tlast},{E}),3)",
                look("D", 0), look("E", '""'), look("F", '"none"'),
                f"=I{r}*J{r}",
                f"=-SUMIFS({tn}!$L$2:$L${tlast},{tn}!$E$2:$E${tlast},{E},{tn}!$L$2:$L${tlast},\"<0\")",
                f"=SUMIFS({tn}!$L$2:$L${tlast},{tn}!$E$2:$E${tlast},{E},{tn}!$L$2:$L${tlast},\">0\")",
                f"=M{r}+O{r}-N{r}",
                f["group"], None,
                f["cas_cost"] if f["open"] else 0,
                dt.date.fromisoformat(f["first"]) if f["first"] else None,
                dt.date.fromisoformat(f["last"]) if f["last"] else None,
                f["close_units"], f"=ROUND(I{r}-V{r},3)",
            ]
            for c, v in enumerate(vals, 1):
                ws.cell(row=r, column=c, value=v)
            style_row(ws, r, len(hcols), font=f_norm if f["open"] else f_grey, fmts=hfmts)
            b = f["basket"]
            if b in BASKET_FILL:
                ws.cell(row=r, column=1).fill = fill(BASKET_FILL[b])
            elif f["open"]:
                ws.cell(row=r, column=1).fill = fill("F8CBAD")  # open fund with no basket
            ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
        last = first + max(len(rows), 1) - 1
        tr = last + 1
        ws.cell(row=tr, column=4, value="Total")
        for c in (13, 14, 15, 16, 19):
            ws.cell(row=tr, column=c, value=f"=SUM({L(c)}{first}:{L(c)}{last})")
        style_row(ws, tr, len(hcols), font=f_bold, fmts=hfmts, rowfill=fill_total)
        for c in range(1, len(hcols) + 1):
            ws.cell(row=tr, column=c).border = top
        notes = [
            "Fund Invested/Withdrawn include switches between funds; Summary's portfolio totals exclude them.",
            "Basket / asset class / short name / XIRR group come from fund_map.csv in the data folder - edit "
            "there and run `update`. Colours: see Notes.",
        ]
        for k, t in enumerate(notes):
            ws.cell(row=tr + 2 + k, column=4, value=t).font = f_grey
        ws.freeze_panes = "E4"
        ws.auto_filter.ref = f"A3:{L(len(hcols))}{last}"
        ws.cell(row=3, column=18).comment = Comment(
            "Excel XIRR over this fund's cash flows (CashFlows sheet) with today's value as the final "
            "inflow. Funds in one XIRR group (a segregated portfolio and its parent) share one XIRR.",
            "samemoney")
        posneg(ws, f"P{first}:P{tr}", f"P{first}")
        posneg(ws, f"R{first}:R{tr}", f"R{first}")
        ws.conditional_formatting.add(f"K{first}:L{last}",
                                      FormulaRule(formula=[f'AND($H{first}="Open",$L{first}<>"AMFI",$L{first}<>"NSE",$L{first}<>"cash")'], **AMBER))
        ws.conditional_formatting.add(f"W{first}:W{last}",
                                      FormulaRule(formula=[f"ABS(W{first})>0.0005"], **NEG))
        return rowmap, tr

    for res in results:
        p = res["portfolio"]
        txs = txs_by_p[p]
        group_of = {r["isin"]: r["group"] for r in res["rows"]}
        ws_cur = wb.create_sheet(f"{p} Holdings"[:31])
        ws_all = wb.create_sheet(f"{p} All funds"[:31])
        wt = wb.create_sheet(f"{p} Transactions"[:31])
        header(wt, 1, tcols, twidths)
        for r, t in enumerate(txs, 2):
            cf, ext, _ = cash_flow(t)
            vals = [dt.date.fromisoformat(t["date"]), t["folio"], t["amc"], t["scheme"], t["isin"],
                    t["type"], t["description"], t["amount"], t["units"], t["nav"], t["balance"],
                    cf if cf else 0, "Y" if ext else "N", group_of.get(t["isin"], t["isin"])]
            for c, v in enumerate(vals, 1):
                wt.cell(row=r, column=c, value=v)
            style_row(wt, r, len(tcols), fmts={1: DATE, 8: INR, 9: UNITS, 10: NAVF, 11: UNITS, 12: INR})
        wt.freeze_panes = "A2"
        tlast = len(txs) + 1
        wt.auto_filter.ref = f"A1:{L(len(tcols))}{tlast}"
        posneg(wt, f"L2:L{tlast}", "L2")
        tn = f"'{wt.title}'"

        open_rows = sorted([r for r in res["rows"] if r["open"]], key=lambda r: -r["value"])
        closed_rows = sorted([r for r in res["rows"] if not r["open"]], key=lambda r: r["last"], reverse=True)
        inv = infos[p]
        cur_map, cur_tr = write_holdings(
            ws_cur, f"{p} - current holdings ({inv['investor']})", open_rows, tn, tlast,
            "Funds held today only; total XIRR = these funds' full cash-flow history.")
        all_map, all_tr = write_holdings(
            ws_all, f"{p} - all funds incl. closed ({inv['investor']}), CAS {inv['period_from']} to {inv['period_to']}",
            open_rows + closed_rows, tn, tlast, "Total XIRR = whole portfolio since the first transaction.")
        sheets[p] = dict(cur=ws_cur, all=ws_all, tx=wt, cur_map=cur_map, all_map=all_map,
                         cur_tr=cur_tr, all_tr=all_tr)

    # ---------------- paired sleeves (sleeves.csv)
    pair_sheets = []   # (ws, sleeve, {key: row}) - XIRR filled in once the XIRR sheet exists
    pcols = ["Side", "Fund", "ISIN", "Counted from", "Units bought since", "NAV", "NAV date",
             "Current value (₹)", "Invested (₹)", "Withdrawn (₹)", "Gain (₹)", "XIRR", "Share of pair"]
    for slv in sleeves or []:
        ws = wb.create_sheet(f"Pair {slv['name']}"[:31], index=2 + len(pair_sheets))
        ws.sheet_properties.tabColor = "C00000"
        ws.cell(row=1, column=1, value=f"{slv['name']} - funds paired for rebalancing with new money").font = f_title
        ws.cell(row=2, column=1, value=f"{stamp}.  Only units bought on/after the start date count; "
                                       "older units are excluded.").font = f_grey
        header(ws, 4, pcols, [14, 50, 14, 12, 14, 11, 12, 16, 15, 14, 15, 9, 10])
        r, keyrow, side_rows = 5, {}, []
        for sd in slv["sides"]:
            first = r
            for f in sd["funds"]:
                E = f"$C{r}"
                key = f"SLV|{slv['name']}|{f['isin']}"
                vals = [sd["side"], f["scheme"], f["isin"], dt.date.fromisoformat(f["start"]), f["units"],
                        f"=IFERROR(INDEX(NAV!$D$2:$D${nav_last},MATCH({E},NAV!$A$2:$A${nav_last},0)),0)",
                        f"=IFERROR(INDEX(NAV!$E$2:$E${nav_last},MATCH({E},NAV!$A$2:$A${nav_last},0)),\"\")",
                        f"=E{r}*F{r}",
                        f'=-SUMIFS(CashFlows!$D:$D,CashFlows!$A:$A,"{key}",CashFlows!$D:$D,"<0",CashFlows!$E:$E,"txn")',
                        f'=SUMIFS(CashFlows!$D:$D,CashFlows!$A:$A,"{key}",CashFlows!$D:$D,">0",CashFlows!$E:$E,"txn")',
                        f"=H{r}+J{r}-I{r}", None, None]
                for c, v in enumerate(vals, 1):
                    ws.cell(row=r, column=c, value=v)
                style_row(ws, r, len(pcols), fmts={4: DATE, 5: UNITS, 6: NAVF, 7: DATE, 8: INR, 9: INR,
                                                  10: INR, 11: INR, 12: PCT, 13: "0.0%"})
                keyrow[key] = r
                r += 1
            ws.cell(row=r, column=1, value=sd["side"])
            ws.cell(row=r, column=2, value=f"{sd['side']} - total")
            for c in (8, 9, 10):
                ws.cell(row=r, column=c, value=f"=SUM({L(c)}{first}:{L(c)}{r - 1})")
            ws.cell(row=r, column=11, value=f"=H{r}+J{r}-I{r}")
            style_row(ws, r, len(pcols), font=f_bold, fmts={8: INR, 9: INR, 10: INR, 11: INR, 12: PCT,
                                                            13: "0.0%"}, rowfill=fill_total)
            keyrow[f"SLV|{slv['name']}|{sd['side']}"] = r
            side_rows.append(r)
            r += 2
        tot = r
        ws.cell(row=tot, column=2, value="Pair - total")
        for c in (8, 9, 10):
            ws.cell(row=tot, column=c, value="=" + "+".join(f"{L(c)}{x}" for x in side_rows))
        ws.cell(row=tot, column=11, value=f"=H{tot}+J{tot}-I{tot}")
        style_row(ws, tot, len(pcols), font=f_bold, fmts={8: INR, 9: INR, 10: INR, 11: INR, 12: PCT, 13: "0.0%"})
        for c in range(1, len(pcols) + 1):
            ws.cell(row=tot, column=c).border = top
        keyrow[f"SLV|{slv['name']}|ALL"] = tot
        for x in list(keyrow.values()):
            ws.cell(row=x, column=13, value=f"=IFERROR(H{x}/$H${tot},0)")
        posneg(ws, f"K5:L{tot}", "K5")
        if len(side_rows) == 2:
            a, b = side_rows
            na, nb = slv["sides"][0]["side"], slv["sides"][1]["side"]
            r = tot + 3
            ws.cell(row=r, column=2, value="Next money (new money only, no selling)").font = f_title
            calc = [
                ("Lower-valued side - gets the next money", f'=IF(H{a}<=H{b},"{na}","{nb}")', None),
                ("Gap between the two sides (₹)", f"=ABS(H{a}-H{b})", INR),
                ("Amount you are about to invest (₹) - type it here", 0, INR),
                (None, None, INR),
                (None, None, INR),
                ("Split after this investment (lower side : higher side)", None, None),
            ]
            for k, (lab, val, fm) in enumerate(calc):
                rr = r + 1 + k
                if lab:
                    ws.cell(row=rr, column=2, value=lab).font = f_norm
                if val is not None:
                    ws.cell(row=rr, column=8, value=val)
                if fm:
                    ws.cell(row=rr, column=8).number_format = fm
            low, gap, amt = r + 1, r + 2, r + 3
            ws.cell(row=amt, column=8).fill = fill("FFFF00")
            ws.cell(row=amt, column=8).font = f_blue
            ws.cell(row=amt + 1, column=2, value=f'="  to "&H{low}')
            ws.cell(row=amt + 1, column=8, value=f"=MIN(H{amt},H{gap})+MAX(0,H{amt}-H{gap})/2")
            ws.cell(row=amt + 2, column=2, value=f'="  to "&IF(H{low}="{na}","{nb}","{na}")')
            ws.cell(row=amt + 2, column=8, value=f"=MAX(0,H{amt}-H{gap})/2")
            ws.cell(row=amt + 3, column=8,
                    value=f'=IFERROR(TEXT((MIN(H{a},H{b})+H{amt+1})/(H{tot}+H{amt}),"0.0%")&" : "&'
                          f'TEXT((MAX(H{a},H{b})+H{amt+2})/(H{tot}+H{amt}),"0.0%"),"")')
            ws.cell(row=amt + 3, column=8).alignment = Alignment(horizontal="right")
            notes = [
                "Rule: new money goes to the lower-valued side until the two are equal; anything beyond the gap "
                "is split equally. No selling. The workbook is rebuilt on every update, so the amount you type "
                "is not kept.",
                "Units bought before the start date are left out. Redemptions are taken oldest-first (as tax "
                "rules do within a folio), so they use up the older units before touching these.",
                "Which fund within a side gets its share (e.g. Flexi Cap or ELSS) is your call; the pair "
                "treats a side as one strategy.",
            ]
            for k, t in enumerate(notes):
                ws.cell(row=amt + 5 + k, column=2, value=t).font = f_grey
        ws.freeze_panes = "A5"
        pair_sheets.append((ws, slv, keyrow))

    # ---------------- CashFlows + XIRR
    wc = wb.create_sheet("CashFlows")
    header(wc, 1, ["Key", "Label", "Date", "Cash flow (₹)", "Kind"], [26, 56, 12, 15, 10])
    wx = wb.create_sheet("XIRR")
    header(wx, 1, ["Key", "Label", "XIRR", "Cash flows", "From", "To", "CashFlows rows"],
           [26, 56, 9, 10, 12, 12, 14])
    st = {"c": 2, "x": 2}

    def add_block(key, label, flows, terminal_date, terminal_formula):
        if not flows:  # everything in this portfolio has been sold
            return
        start = st["c"]
        for d, cf in sorted(flows):
            for c, v in enumerate([key, label, d, cf, "txn"], 1):
                wc.cell(row=st["c"], column=c, value=v)
            style_row(wc, st["c"], 5, fmts={3: DATE, 4: INR})
            st["c"] += 1
        if terminal_formula:
            for c, v in enumerate([key, label, terminal_date, terminal_formula, "value"], 1):
                wc.cell(row=st["c"], column=c, value=v)
            style_row(wc, st["c"], 5, fmts={3: DATE, 4: INR})
            wc.cell(row=st["c"], column=4).font = f_green
            st["c"] += 1
        end = st["c"] - 1
        span_from = min(d for d, _ in flows)
        span_to = terminal_date if terminal_formula else max(d for d, _ in flows)
        xf = (f'=IFERROR(XIRR(CashFlows!$D${start}:$D${end},CashFlows!$C${start}:$C${end}),"n/a")'
              if (span_to - span_from).days >= MIN_XIRR_DAYS else '="<1 yr"')
        vals = [key, label, xf,
                end - start + 1, min(d for d, _ in flows),
                terminal_date if terminal_formula else max(d for d, _ in flows), f"{start}-{end}"]
        for c, v in enumerate(vals, 1):
            wx.cell(row=st["x"], column=c, value=v)
        style_row(wx, st["x"], 7, fmts={3: PCT, 5: DATE, 6: DATE})
        st["x"] += 1
        st["c"] += 1

    for res in results:
        p = res["portfolio"]
        sh = sheets[p]
        hs_all, hs_cur = f"'{sh['all'].title}'", f"'{sh['cur'].title}'"
        groups = defaultdict(list)
        for r in res["rows"]:
            groups[r["group"]].append(r)
        for g, members in groups.items():
            fl = res["flows_by_group"].get(g)
            if not fl or is_cash(g):
                continue
            label = " + ".join((m["short_name"] or m["scheme"]) for m in members)
            is_open = any(m["open"] for m in members)
            a = sh["all_tr"] - 1
            t_formula = (f"=SUMIFS({hs_all}!$M$4:$M${a},{hs_all}!$Q$4:$Q${a},\"{g}\")" if is_open else None)
            add_block(f"{p}|{g}", label, fl, res["group_end"][g], t_formula)
        add_block(f"{p}|CURRENT", f"{p} - funds held today", res["flows_current"], res["end"],
                  f"={hs_cur}!$M${sh['cur_tr']}")
        add_block(f"{p}|ALL", f"{p} - whole portfolio incl. closed funds", res["flows"], res["end"],
                  f"={hs_all}!$M${sh['all_tr']}")
    for ws_p, slv, keyrow in pair_sheets:
        pn = f"'{ws_p.title}'"
        for sd in slv["sides"]:
            for f in sd["funds"]:
                k = f"SLV|{slv['name']}|{f['isin']}"
                if f["flows"]:
                    add_block(k, f"{slv['name']}: {f['scheme']} (since {f['start']})", f["flows"], f["end"],
                              f"={pn}!$H${keyrow[k]}")
            k = f"SLV|{slv['name']}|{sd['side']}"
            if sd["flows"]:
                add_block(k, f"{slv['name']}: {sd['side']} side", sd["flows"], sd["end"], f"={pn}!$H${keyrow[k]}")
        k = f"SLV|{slv['name']}|ALL"
        if slv["flows"]:
            add_block(k, f"{slv['name']}: pair total", slv["flows"], slv["end"], f"={pn}!$H${keyrow[k]}")
    s_total = 5 + len(results)
    if len(results) > 1:
        add_block("ALL|CURRENT", "All portfolios - funds held today",
                  [fl for r in results for fl in r["flows_current"]], nav_asof, f"=Summary!$E${s_total}")
        add_block("ALL", "All portfolios incl. closed funds",
                  [fl for r in results for fl in r["flows"]], nav_asof, f"=Summary!$E${s_total}")
    wc.freeze_panes = wx.freeze_panes = "A2"
    xlast = st["x"] - 1
    xl = lambda key_expr: f'=IFERROR(INDEX(XIRR!$C$2:$C${xlast},MATCH({key_expr},XIRR!$A$2:$A${xlast},0)),"n/a")'

    for res in results:
        p = res["portfolio"]
        sh = sheets[p]
        for ws, rowmap, tr, tot_key in ((sh["cur"], sh["cur_map"], sh["cur_tr"], "CURRENT"),
                                        (sh["all"], sh["all_map"], sh["all_tr"], "ALL")):
            for isin, r in rowmap.items():
                ws.cell(row=r, column=18, value=xl(f'"{p}|"&Q{r}'))
            ws.cell(row=tr, column=18, value=xl(f'"{p}|{tot_key}"'))
    for ws_p, slv, keyrow in pair_sheets:
        for k, row in keyrow.items():
            ws_p.cell(row=row, column=12, value=xl(f'"{k}"'))

    # ---------------- Summary
    ws = ws_sum
    ws.cell(row=1, column=1, value="Mutual fund portfolios - summary").font = f_title
    ws.cell(row=2, column=1, value=f"{stamp}.  {nav_note}").font = f_grey
    scols = ["Portfolio", "Investor", "Statement to", "Prices as of", "Current value (₹)", "XIRR - funds held today",
             "Invested since start (₹)", "Withdrawn since start (₹)", "Gain since start (₹)",
             "XIRR - since start incl. closed", "Open funds", "Cash flows"]
    header(ws, 4, scols, [12, 22, 13, 13, 16, 12, 16, 16, 16, 13, 9, 10])
    ws.row_dimensions[4].height = 45
    for i, res in enumerate(results):
        r = 5 + i
        p = res["portfolio"]
        sh = sheets[p]
        tn = f"'{sh['tx'].title}'"
        pt = infos[p]["period_to"]
        try:
            pt = dt.date.fromisoformat(pt).strftime("%d-%b-%Y")
        except ValueError:
            pass
        vals = [p, infos[p]["investor"], pt, res["end"],
                f"='{sh['cur'].title}'!$M${sh['cur_tr']}", xl(f'"{p}|CURRENT"'),
                f"=-SUMIFS({tn}!$L:$L,{tn}!$L:$L,\"<0\",{tn}!$M:$M,\"Y\")",
                f"=SUMIFS({tn}!$L:$L,{tn}!$L:$L,\">0\",{tn}!$M:$M,\"Y\")",
                f"=E{r}+H{r}-G{r}", xl(f'"{p}|ALL"'),
                sum(1 for x in res["rows"] if x["open"]), len(res["flows"])]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        style_row(ws, r, len(scols), fmts={4: DATE, 5: INR, 6: PCT, 7: INR, 8: INR, 9: INR, 10: PCT})
    if len(results) > 1:
        r = s_total
        ws.cell(row=r, column=1, value="All")
        for c in (5, 7, 8, 9, 11, 12):
            ws.cell(row=r, column=c, value=f"=SUM({L(c)}5:{L(c)}{r-1})")
        ws.cell(row=r, column=6, value=xl('"ALL|CURRENT"'))
        ws.cell(row=r, column=10, value=xl('"ALL"'))
        style_row(ws, r, len(scols), font=f_bold, fmts={5: INR, 6: PCT, 7: INR, 8: INR, 9: INR, 10: PCT},
                  rowfill=fill_total)
    last_s = 5 + len(results) - (0 if len(results) > 1 else 1)
    for col in ("F", "I", "J"):
        posneg(ws, f"{col}5:{col}{last_s}", f"{col}5")
    n = last_s + 2
    for k, t in enumerate([
        "XIRR - funds held today: the full cash-flow history of the funds you still hold (incl. their past "
        "partial redemptions), ending in today's value. This is the number for the portfolio as it stands.",
        "XIRR - since start: every fund ever held, closed ones included. Invested / Withdrawn / Gain are on "
        "the same basis; switches between funds are excluded (they net to zero on the day).",
        "Per-fund XIRR: 'Holdings' (held today, the default view) and 'All funds' (incl. closed). "
        "Every XIRR's cash flows are on CashFlows.  Not modelled: tax on redemptions.",
    ]):
        ws.cell(row=n + k, column=1, value=t).font = f_grey

    # ---------------- Baskets (household view: all portfolios together)
    wbk = ws_bsk
    wbk.cell(row=1, column=1, value="Baskets - current holdings by basket and asset class").font = f_title
    wbk.cell(row=2, column=1, value=stamp + "   All portfolios together. Basket / asset class: fund_map.csv; "
                                            "FDs and other assets: other_assets.csv.").font = f_grey
    header(wbk, 4, ["Basket / asset class / holding", "Portfolio", "Value (₹)", "% of total", "XIRR",
                    "Note", "tag: basket", "tag: class", "tag: level", "tag: value"], [58, 12, 16, 10, 9, 30, 10, 12, 9, 12])
    items = []
    for res in results:
        p = res["portfolio"]
        sh = sheets[p]
        cs = f"'{sh['cur'].title}'"
        for r in res["rows"]:
            if not r["open"]:
                continue
            hr = sh["cur_map"][r["isin"]]
            items.append({"basket": r["basket"], "cls": r["asset_class"], "label": r["short_name"] or r["scheme"],
                          "p": p, "value": f"={cs}!$M${hr}", "xirr": f"={cs}!$R${hr}", "note": "", "input": False,
                          "sortv": r["value"]})
    for o in others:
        items.append({"basket": o["basket"], "cls": o["asset_class"], "label": o["name"], "p": o["portfolio"],
                      "value": o["value"], "xirr": None, "input": True, "sortv": o["value"],
                      "note": " ".join(x for x in (f"as of {o['as_of']}" if o["as_of"] else "", o["note"]) if x)})
    bkeys = sorted({i["basket"] for i in items}, key=lambda b: (b == "", b))
    corder = lambda c: (CLASS_ORDER.index(c) if c in CLASS_ORDER else len(CLASS_ORDER), c == "", c)
    row = 5
    grand_row_ref = "$C$GRAND"  # patched to the grand-total row once it is known
    pct = lambda r_: f"=IFERROR(C{r_}/{grand_row_ref},0)"
    item_rows = []
    for b in bkeys:
        bl = BASKET_LABELS.get(b, f"Basket {b}" if b else "Unassigned - set basket in fund_map.csv / other_assets.csv")
        bg = fill(BASKET_FILL.get(b, "F8CBAD" if not b else "EDEDED"))
        wbk.cell(row=row, column=1, value=bl)
        wbk.cell(row=row, column=3, value=f'=SUMIFS($J:$J,$G:$G,"{b}",$I:$I,"item")')
        wbk.cell(row=row, column=4, value=pct(row))
        wbk.cell(row=row, column=7, value=b)
        wbk.cell(row=row, column=9, value="basket")
        style_row(wbk, row, 9, font=f_bold, fmts={3: INR, 4: "0.0%"}, rowfill=bg)
        row += 1
        for cls in sorted({i["cls"] for i in items if i["basket"] == b}, key=corder):
            wbk.cell(row=row, column=1, value="   " + (cls or "(asset class not set)"))
            wbk.cell(row=row, column=3, value=f'=SUMIFS($J:$J,$G:$G,"{b}",$H:$H,"{cls}",$I:$I,"item")')
            wbk.cell(row=row, column=4, value=pct(row))
            wbk.cell(row=row, column=7, value=b)
            wbk.cell(row=row, column=8, value=cls)
            wbk.cell(row=row, column=9, value="class")
            style_row(wbk, row, 9, font=f_bold, fmts={3: INR, 4: "0.0%"})
            row += 1
            for it in sorted([i for i in items if i["basket"] == b and i["cls"] == cls], key=lambda i: -i["sortv"]):
                vals = ["         " + it["label"], it["p"], it["value"], pct(row), it["xirr"], it["note"], b, cls, "item",
                        f"=C{row}"]
                for c, v in enumerate(vals, 1):
                    wbk.cell(row=row, column=c, value=v)
                style_row(wbk, row, 10, fmts={3: INR, 4: "0.0%", 5: PCT, 10: INR})
                wbk.cell(row=row, column=3).font = f_blue if it["input"] else f_green
                item_rows.append(row)
                row += 1
        row += 1
    grand = row
    wbk.cell(row=grand, column=1, value="Total (mutual funds + other assets)")
    wbk.cell(row=grand, column=3, value='=SUMIFS($J:$J,$I:$I,"item")')
    wbk.cell(row=grand, column=4, value=f"=IFERROR(C{grand}/C{grand},0)")
    style_row(wbk, grand, 9, font=f_bold, fmts={3: INR, 4: "0.0%"}, rowfill=fill_total)
    for c in range(1, 10):
        wbk.cell(row=grand, column=c).border = top
    for r_ in range(5, grand):
        c = wbk.cell(row=r_, column=4)
        if isinstance(c.value, str):
            c.value = c.value.replace(grand_row_ref, f"$C${grand}")
    row = grand + 2
    wbk.cell(row=row, column=1, value="By asset class").font = f_bold
    row += 1
    for cls in sorted({i["cls"] for i in items}, key=corder):
        wbk.cell(row=row, column=1, value="   " + (cls or "(not set)"))
        wbk.cell(row=row, column=3, value=f'=SUMIFS($J$5:$J${grand - 1},$H$5:$H${grand - 1},"{cls}",$I$5:$I${grand - 1},"item")')
        wbk.cell(row=row, column=4, value=f"=IFERROR(C{row}/$C${grand},0)")
        style_row(wbk, row, 9, fmts={3: INR, 4: "0.0%"})
        row += 1
    if len(results) > 1 or any(o["portfolio"] for o in others):
        row += 1
        wbk.cell(row=row, column=1, value="By portfolio").font = f_bold
        row += 1
        for p in sorted({i["p"] for i in items}):
            wbk.cell(row=row, column=1, value="   " + (p or "(not set)"))
            wbk.cell(row=row, column=3, value=f'=SUMIFS($J$5:$J${grand - 1},$B$5:$B${grand - 1},"{p}",$I$5:$I${grand - 1},"item")')
            wbk.cell(row=row, column=4, value=f"=IFERROR(C{row}/$C${grand},0)")
            style_row(wbk, row, 9, fmts={3: INR, 4: "0.0%"})
            row += 1
    row += 1
    wbk.cell(row=row, column=1, value="Green values link to the Holdings sheets; blue values are typed in other_assets.csv "
                                      "(not refreshed - check their as-of date).").font = f_grey
    for c in "GHIJ":
        for r_ in range(5, grand + 1):
            wbk[f"{c}{r_}"].font = f_grey
    if item_rows:
        posneg(wbk, f"E5:E{grand}", "E5")
    wbk.freeze_panes = "A5"

    # ---------------- Benchmark (public-market equivalent)
    if bench and bench[2]:
        bname, series, brows = bench
        wbm = wb.create_sheet("Benchmark", index=1)
        wbm.sheet_properties.tabColor = "7030A0"
        wbm.cell(row=1, column=1, value=f"Against the benchmark: the same cash flows put into {bname}").font = f_title
        wbm.cell(row=2, column=1, value=(
            f"{stamp}.  Index data {series[0][0]:%d-%b-%Y} to {series[-1][0]:%d-%b-%Y} "
            f"(last level {series[-1][1]:,.2f}).  Each rupee you put in is 'bought' into the index at that day's "
            "close and each rupee taken out is 'sold' from it; the column shows what that index position would "
            "be worth now.")).font = f_grey
        bcols = ["Portfolio", "What", "From", "To", "Cash flows", "Actual value (₹)", f"Same flows in {bname} (₹)",
                 "Ahead / behind (₹)", "Actual XIRR", "Index XIRR", "Ahead / behind (XIRR)",
                 "Index-adjusted multiple (KS-PME)", "Note"]
        header(wbm, 4, bcols, [16, 52, 12, 12, 9, 16, 18, 16, 10, 10, 12, 14, 40])
        r = 5
        for b in brows:
            xi = b["xirr"] if b["xirr"] is not None else ("<1 yr" if (b["to"] - b["from"]).days < MIN_XIRR_DAYS else "n/a")
            bx = b["b_xirr"] if b["b_xirr"] is not None else ("<1 yr" if (b["to"] - b["from"]).days < MIN_XIRR_DAYS else "n/a")
            note = b["note"] or (f"index level of {b['b_date']:%d-%b-%Y}" if b["b_date"] and (b["to"] - b["b_date"]).days > 5 else "")
            if b["b_value"] is not None and b["b_value"] <= 0:
                bx, note = "n/a", ("withdrawals exceed what the index position would have held - "
                                   "you beat the index by a wide margin; see the multiple")
            vals = [b["portfolio"], b["what"], b["from"], b["to"], b["flows"], b["value"], b["b_value"],
                    f'=IF(ISNUMBER(G{r}),F{r}-G{r},"")', xi, bx,
                    f'=IF(AND(ISNUMBER(I{r}),ISNUMBER(J{r})),I{r}-J{r},"")', b["ks"], note]
            for c, v in enumerate(vals, 1):
                wbm.cell(row=r, column=c, value=v)
            bold = not b["what"].startswith("  ")
            style_row(wbm, r, len(bcols), font=f_bold if bold else f_norm,
                      fmts={3: DATE, 4: DATE, 6: INR, 7: INR, 8: INR, 9: PCT, 10: PCT, 11: '+0.00%;-0.00%;-',
                            12: '0.00"x"'})
            r += 1
        posneg(wbm, f"H5:H{r}", "H5")
        posneg(wbm, f"K5:K{r}", "K5")
        wbm.conditional_formatting.add(f"L5:L{r}", FormulaRule(formula=["AND(ISNUMBER(L5),L5>1.0001)"], **POS))
        wbm.conditional_formatting.add(f"L5:L{r}", FormulaRule(formula=["AND(ISNUMBER(L5),L5<0.9999)"], **NEG))
        notes = [
            "Like for like only where the holding is equity: a whole MF portfolio with arbitrage and debt funds "
            "will trail an equity index in a bull market by design, and beat it in a crash. The rows marked "
            "'Equity held today' and the single funds/stocks are the fair comparisons.",
            *([f"{INDEX_FUND} (Direct, Growth) stands in for the Nifty 50 here. Its costs are already taken off."] if bname == INDEX_FUND else []),
            "Total Returns Index = price index with dividends reinvested, before tax. Stock dividends here are "
            "gross of TDS too, so both sides are on the same footing." + ("" if bname == INDEX_FUND else " Index funds' costs are not deducted."),
            "XIRR needs at least a year of cash flows; below that compare the rupee columns.",
            "Index-adjusted multiple (Kaplan-Schoar PME): what you took out plus what you hold now, divided by "
            "what you put in, with every amount grown at the index to today. Above 1.00x you beat the index; "
            "1.30x means 30% more than the index would have given on the same money. It still works when "
            "large withdrawals make the rupee comparison meaningless.",
            "Values are computed by SameMoney from the files in the data folder's 'benchmark' sub-folder.",
        ]
        for k, t in enumerate(notes):
            wbm.cell(row=r + 1 + k, column=1, value=t).font = f_grey
        wbm.freeze_panes = "C5"

    # ---------------- History: one point per build day (history.csv)
    if history:
        from openpyxl.chart import Reference, ScatterChart, Series
        from openpyxl.chart.series import SeriesLabel

        wh = wb.create_sheet("History", index=1)
        wh.sheet_properties.tabColor = "548235"
        wh.cell(row=1, column=1, value="History: value and net money in, on each day the workbook was built").font = f_title
        wh.cell(row=2, column=1, value=(
            "One point per build day (from history.csv in the data folder); nothing in between is estimated. "
            "Net money in = money put in minus money taken out (redemptions, withdrawals and, for stocks, "
            "dividends). The gap between the two lines is the gain.")).font = f_grey
        seen = [r["portfolio"] for r in results]
        names = seen + sorted({h["portfolio"] for h in history} - set(seen) - {"ALL"})
        names += ["ALL"] if any(h["portfolio"] == "ALL" for h in history) else []
        cols = ["Date"] + [f"{n} {w}" for n in names for w in ("value", "net money in", "gain")]
        header(wh, 4, cols, [13] + [14] * (len(cols) - 1))
        by = {(h["date"], h["portfolio"]): h for h in history}
        days = sorted({h["date"] for h in history})
        for i, d in enumerate(days):
            rr = 5 + i
            wh.cell(row=rr, column=1, value=dt.date.fromisoformat(d))
            fm = {1: DATE}
            for j, n in enumerate(names):
                cv, cn, cg = 2 + 3 * j, 3 + 3 * j, 4 + 3 * j
                h = by.get((d, n))
                if h:
                    wh.cell(row=rr, column=cv, value=float(h["value"]))
                    wh.cell(row=rr, column=cn, value=float(h["net_in"]))
                    wh.cell(row=rr, column=cg, value=f"={L(cv)}{rr}-{L(cn)}{rr}")
                fm.update({cv: INR, cn: INR, cg: INR})
            style_row(wh, rr, len(cols), fmts=fm,
                      font=f_bold if i == len(days) - 1 else f_norm)
        last = 4 + len(days)
        for j in range(len(names)):
            posneg(wh, f"{L(4 + 3 * j)}5:{L(4 + 3 * j)}{last}", f"{L(4 + 3 * j)}5")
        wh.freeze_panes = "B5"
        chart_col = L(len(cols) + 2)
        xref = Reference(wh, min_col=1, min_row=5, max_row=last)
        for j, n in enumerate(names):
            ch = ScatterChart()
            ch.title = f"{n}: value vs net money in"
            ch.height, ch.width = 7.5, 16
            ch.x_axis.number_format, ch.y_axis.number_format = "mmm-yy", INR_AXIS
            ch.x_axis.delete = ch.y_axis.delete = False
            ch.legend.position = "b"
            for col, label, colour, dash in ((2 + 3 * j, "Value", "305496", None),
                                             (3 + 3 * j, "Net money in", "808080", "dash")):
                ser = Series(Reference(wh, min_col=col, min_row=5, max_row=last), xref)
                ser.tx = SeriesLabel(v=label)
                ser.marker.symbol, ser.marker.size = "circle", 6
                ser.marker.graphicalProperties.solidFill = colour
                ser.marker.graphicalProperties.line.solidFill = colour
                ser.graphicalProperties.line.solidFill = colour
                ser.graphicalProperties.line.width = 22000
                if dash:
                    ser.graphicalProperties.line.dashStyle = "dash"
                ser.smooth = False
                ch.series.append(ser)
            wh.add_chart(ch, f"{chart_col}{4 + 16 * j}")
        if len(days) == 1:
            wh.cell(row=last + 2, column=1, value=(
                "Only one build so far: the charts become lines from the next build day on.")).font = f_grey

    # ---------------- NAV sheet
    ws_nav = wb.create_sheet("NAV")
    header(ws_nav, 1, ["ISIN / ID", "AMFI code", "Scheme (as named by source)", "NAV", "NAV date", "Source",
                       "AMFI category"], [15, 10, 70, 12, 13, 18, 50])
    for r, (isin, nv) in enumerate(ws_nav_rows, 2):
        for c, v in enumerate([isin, nv.get("amfi", ""), nv["name"], nv["nav"], nv["date"], nv["source"],
                               nv.get("category", "")], 1):
            ws_nav.cell(row=r, column=c, value=v)
        style_row(ws_nav, r, 7, fmts={4: NAVF, 5: DATE})
        ws_nav.cell(row=r, column=4).font = f_blue
    ws_nav.conditional_formatting.add(f"E2:F{nav_last}", FormulaRule(formula=['AND($F2<>"AMFI",$F2<>"NSE",$F2<>"cash")'], **AMBER))
    ws_nav.freeze_panes = "A2"
    ws_nav.cell(row=nav_last + 2, column=1, value=nav_note).font = f_grey

    # ---------------- Notes
    wn = wb.create_sheet("Notes")
    wn.column_dimensions["A"].width = 120
    lines = [
        ("This workbook", True),
        (f"{path.name} - {stamp}. Generated by SameMoney. Each build day writes a "
         "new dated file; a rebuild on the same day overwrites that day's file. Keep your own analysis in a "
         "separate workbook.", False),
        ("New data and fresh prices: use the SameMoney page (Add data, Refresh prices). It rebuilds this file.", False),
        ("", False),
        ("Colours", True),
        ("Green / red cells: gain or XIRR above / below zero.", False),
        ("Amber: NAV not from today's AMFI file (cached or CAS NAV) - the value may be stale.", False),
        ("Red in 'Units check': units built from transactions differ from the CAS closing units.", False),
        ("Basket column: blue = Basket 1, yellow = Basket 2, green = Basket 3, salmon = open fund with no basket.", False),
        ("Grey rows: closed funds.  Fonts: blue = typed input, green = link to another sheet, black = formula.", False),
        ("", False),
        ("Cash-flow rules (investor's view: money in negative, money out positive)", True),
        ("Purchase / SIP / switch-in / redemption / switch-out / reversal: cash flow = -(CAS amount).", False),
        ("Stamp duty and transaction charges: outflow on top of the purchase. Checked on a CAMS CAS: the "
         "purchase amount equals units x NAV, and stamp duty is paid in addition (₹99,995 + ₹5 = ₹1,00,000).", False),
        ("STT and TDS: zero. Checked: redemption amount = units x NAV - STT, so STT is already inside the "
         "amount. TDS assumed to work the same way.", False),
        ("Dividend reinvestment and segregation: units only, no cash. Dividend payout: inflow.", False),
        ("A segregated portfolio is grouped with its parent for XIRR (xirr_group in fund_map.csv).", False),
        ("", False),
        ("Baskets", True),
        ("Default basket and asset class come from the AMFI (SEBI) category and are written into fund_map.csv "
         "once, only where both are blank: arbitrage, liquid, overnight, money market -> 1; ultra short, low "
         "and short duration, banking & PSU, corporate bond, floater, credit risk -> 2; equity, hybrid, longer "
         "debt, overseas FoF, index -> 3. Change any of them in fund_map.csv - your entries are never overwritten.", False),
        ("", False),
        ("Broker portfolios", True),
        ("Cash at the broker is a position of its own. A buy moves money from cash into the stock and a sell "
         "moves it back, so those flows net to zero; the portfolio XIRR is driven only by money crossing the "
         "account: deposits, withdrawals, shares transferred in (at their market value on the transfer date) "
         "and dividends paid to your bank. Return before a transfer-in is not measured.", False),
        ("Fees: IBKR's Comm/Fee already includes the exchange charge shown under Transaction Fees; stamp duty "
         "and STT ('IN ...' rows) are charged on top. Checked: cash rebuilt this way came to ₹0.00.", False),
        ("Dividends: Indian companies pay them straight to your bank, so IBKR never sees them. They are worked "
         "out from NSE corporate actions: rupees per share x shares held at the close of the day before the "
         "ex-date, dated on the ex-date, gross of TDS (TDS is tax paid on your behalf, not a cost). Listed in "
         "<P>_dividends_auto.csv; <P>_dividends.csv overrides a row with the same symbol and ex-date.", False),
        ("Not in the export, so kept by hand: splits / bonuses / demergers (<P>_adjustments.csv).", False),
        ("Derivatives (options, futures) are left out of this book: the cash they used is treated as money "
         "moved out of the account, so their profit or loss is in no XIRR here.", False),
        ("A fractional-unit transfer-in (e.g. 0.266 LIQUIDBEES) is read as an IDCW reinvestment: units, no cash.", False),
        ("Shares transferred in count at their market value on the transfer date, unless <P>_history.csv lists "
         "how they were bought: then those purchases (date, shares, amount paid incl. charges) are used, but only "
         "if they plus any earlier split/bonus adjustments equal the shares transferred.", False),
        ("Stock prices: NSE cash-market bhavcopy (closing price, latest trading day); else prices.csv; else "
         "the last trade price (amber).", False),
        ("", False),
        ("NAVs", True),
        ("AMFI NAVAll.txt (portal.amfiindia.com). A scheme not in the AMFI file (closed, merged) uses the CAS "
         "valuation NAV; the source column says so.", False),
    ]
    for i, (t, b) in enumerate(lines, 1):
        c = wn.cell(row=i, column=1, value=t)
        c.font = f_bold if b else f_norm
        c.alignment = Alignment(wrap_text=True)

    for sh in wb.worksheets:
        sh.page_setup.orientation = "landscape"
        sh.page_setup.fitToWidth, sh.page_setup.fitToHeight = 1, 0
        sh.sheet_properties.pageSetUpPr.fitToPage = True
        sh.sheet_view.tabSelected = False
    first_mf = next((r["portfolio"] for r in results if infos[r["portfolio"]].get("source") != "IBKR"),
                    results[0]["portfolio"])
    default = sheets[first_mf]["cur"]
    wb.active = wb.worksheets.index(default)
    default.sheet_view.tabSelected = True
    for p in sheets:
        sheets[p]["cur"].sheet_properties.tabColor = "305496"
    ws_bsk.sheet_properties.tabColor = "70AD47"
    indian_grouping(wb, INR)
    try:
        wb.save(path)
        return path
    except PermissionError:
        alt = path.with_name(f"{path.stem}_{built:%H%M%S}{path.suffix}")
        wb.save(alt)
        print(f"!! {path.name} is open in Excel - wrote {alt.name} instead.")
        return alt


# ============================================================================ CLI ====
def fmt_inr(x: float) -> str:
    neg = x < 0
    s = f"{abs(x):.0f}"
    if len(s) > 3:
        head, tail = s[:-3], s[-3:]
        parts = []
        while len(head) > 2:
            parts.insert(0, head[-2:])
            head = head[:-2]
        if head:
            parts.insert(0, head)
        s = ",".join(parts) + "," + tail
    return ("-₹" if neg else "₹") + s


def fmt_pct(x):
    return f"{x * 100:6.2f}%" if x is not None else "   n/a"


def cmd_import(args, data_dir: Path):
    import_cas(Path(args.pdf), args.portfolio, data_dir, password=args.password, force=args.force)
    cmd_update(args, data_dir)


def import_cas(pdf: Path, portfolio: str, data_dir: Path, password=None, force=False, parsed=None) -> dict:
    """Check and store one CAS as `portfolio` (replacing it). No workbook build."""
    class args:  # the checks below were written against the command-line arguments
        pass
    args.portfolio, args.force = portfolio, force
    txs, schemes, info = parsed or src.read_cas(pdf, portfolio, password)
    by = defaultdict(float)
    for t in txs:
        by[(t["folio"], t["isin"])] += t["units"] or 0.0
    bad = [(s["folio"], s["scheme"], round(by[(s["folio"], s["isin"])], 3), s["close_units"])
           for s in schemes if abs(by[(s["folio"], s["isin"])] - (s["close_units"] or 0)) > 0.0015]
    if bad:
        print("!! Units from transactions do not match CAS closing units:")
        for b in bad:
            print("   ", b)
        if not args.force:
            raise SystemExit("Refusing to import. Check the CAS (or --force to import anyway).")
    # A CAS is consolidated by email/PAN: two people sharing an email can get the same folios in
    # both statements. Importing them under two portfolio names would count them twice.
    mine = {(s["folio"], s["isin"]) for s in schemes}
    for other in portfolios_in(data_dir) if data_dir.exists() else []:
        other_schemes = data_dir / f"{other}_schemes.csv"
        if other == args.portfolio or not other_schemes.exists():  # broker portfolios have no CAS schemes file
            continue
        dup = sorted({(s["folio"], s["scheme"][:50]) for s in read_csv(other_schemes)
                      if (s["folio"].replace(" ", ""), s["isin"]) in mine})
        if dup:
            print(f"!! {len(dup)} folio/scheme(s) in this CAS are already in portfolio '{other}':")
            for d in dup[:10]:
                print("   ", d)
            if not args.force:
                raise SystemExit("Refusing to import - they would be counted twice. Is this the same "
                                 f"person's CAS? Re-import it as --portfolio {other}, or --force.")
    for w in sorted({cash_flow(t)[2] for t in txs} - {""}):
        print("!! cash-flow rule:", w)
    data_dir.mkdir(parents=True, exist_ok=True)
    write_csv(data_dir / f"{args.portfolio}_transactions.csv", txs, src.TX_FIELDS)
    write_csv(data_dir / f"{args.portfolio}_schemes.csv", schemes,
              ["portfolio", "folio", "amc", "scheme", "isin", "amfi", "close_units", "cas_nav",
               "cas_nav_date", "cas_value", "cas_cost"])
    (data_dir / f"{args.portfolio}_info.json").write_text(json.dumps(info, indent=1), encoding="utf-8")
    added = extend_fund_map(data_dir, schemes)
    print(f"Imported {pdf.name} as '{args.portfolio}': {len(txs)} rows, {len(schemes)} schemes, "
          f"period {info['period_from']} to {info['period_to']}. Units reconcile: {'yes' if not bad else 'NO'}. "
          f"fund_map.csv: {added} new ISIN(s).")
    return info


def cmd_import_ibkr(args, data_dir: Path):
    import glob

    paths = []
    for a in args.files:  # Windows shells do not expand wildcards, so do it here
        pth = Path(a)
        paths += sorted(pth.glob("*.csv")) if pth.is_dir() else [Path(x) for x in sorted(glob.glob(a))] or [pth]
    missing = [str(x) for x in paths if not x.exists()]
    if missing or not paths:
        raise SystemExit(f"File(s) not found: {missing or args.files}")
    import_ibkr(paths, args.portfolio, data_dir, force=args.force)
    cmd_update(args, data_dir)


def import_ibkr(paths: list, p: str, data_dir: Path, force=False) -> dict:
    """Rebuild broker portfolio `p` from IBKR Activity Statement CSVs (all years). No workbook build."""
    sections, meta = src.read_ibkr_csv(paths)
    sections, foreign = rupees_only(sections)
    names = " and ".join(sorted(foreign))
    if foreign and not any(r.get("Symbol") for r in sections.get("Trades", []) + sections.get("Transfers", [])):
        raise SystemExit(f"This account trades in {names}. SameMoney works in rupees only, with Indian funds and shares listed at NSE, "
                         "so nothing was imported. To count it in your total, work out today's value in rupees and add it "
                         "under 'FD, PPF, gold or anything else'.")
    txs, notes = ibkr_transactions(sections, p, meta["account"])
    if not txs:
        raise SystemExit("No trades, transfers or deposits found - is this an IBKR Activity Statement CSV?")
    old_info = data_dir / f"{p}_info.json"
    if old_info.exists() and not force:
        before = json.loads(old_info.read_text(encoding="utf-8")).get("period_from", "")
        first = min(t["date"] for t in txs)
        if before and dt.date.fromisoformat(first) > dt.date.fromisoformat(before) + dt.timedelta(days=31):
            raise SystemExit(f"These IBKR files start {first}, but '{p}' goes back to {before}. Importing them "
                             "would drop the earlier years. Include every year's CSV (or --force).")
    if foreign:
        notes.append(f"!! {sum(foreign.values())} trades or transfers in {names} left out: only rupees are read")
    for n in notes:
        print("  ", n)
    data_dir.mkdir(parents=True, exist_ok=True)
    for other in portfolios_in(data_dir):
        if other == p:
            continue
        oi = json.loads((data_dir / f"{other}_info.json").read_text(encoding="utf-8"))
        if oi.get("source") == "IBKR" and meta["account"] and oi.get("account") == meta["account"]:
            raise SystemExit(f"IBKR account {meta['account']} is already imported as '{other}'. "
                             f"Re-import as --portfolio {other}.")
    pos = defaultdict(float)
    for t in txs:
        pos[t["isin"]] += t["units"] or 0.0
    cash = pos.pop("IBKR:CASH", 0.0)
    reported = ibkr_open_positions(sections)
    print(f"Positions rebuilt from {len(paths)} file(s) (before {p}_adjustments.csv):")
    for k, q in sorted(pos.items()):
        sym = k.split(":", 1)[1]
        chk = "" if not reported else ("  ok" if abs(reported.get(sym, 0) - q) < 1e-6 else
                                       f"  != IBKR Open Positions {reported.get(sym, 0):g}")
        if abs(q) > 1e-9 or chk.strip().startswith("!="):
            print(f"   {sym:<28}{q:>14,.3f}{chk}")
    print(f"   Cash rebuilt from trades, fees, deposits and withdrawals: {fmt_inr(cash)}"
          + ("" if abs(cash) < 100 else "  !! not ~0 - something is missing from the export "
             "(interest, fees, dividends credited to IBKR?)"))
    if not reported:
        print("   (No 'Open Positions' section in the export, so these quantities are not checked against "
              "IBKR. Splits, bonuses and demergers are NOT in this export - add them to "
              f"{p}_adjustments.csv.)")
    write_csv(data_dir / f"{p}_transactions.csv", txs, src.TX_FIELDS)
    info = {"portfolio": p, "investor": f"Interactive Brokers {meta['account']}".strip(),
            "period_from": min(t["date"] for t in txs), "period_to": meta["period_to"] or max(t["date"] for t in txs),
            "cas_type": "IBKR activity statement", "source": "IBKR", "account": meta["account"],
            "source_file": ", ".join(meta["files"]), "open_positions": reported, "foreign": foreign,
            "imported_at": dt.datetime.now().isoformat(timespec="seconds")}
    (data_dir / f"{p}_info.json").write_text(json.dumps(info, indent=1), encoding="utf-8")
    print(f"Imported {len(paths)} IBKR file(s) as '{p}': {len(txs)} rows, {info['period_from']} to {info['period_to']}.")
    return info


def ca_coverage(data_dir: Path, actions: list[dict]) -> dict:
    """symbol -> list of (from, to) date ranges for which NSE corporate actions are on file.
    Range downloads (CF-CA-equities-SYM-01-04-2010-to-01-01-2018.csv) cover exactly their range; a
    single-date download (CF-CA-equities-SYM-10-Oct-2026.csv) covers its earliest action to its date.
    Cached or fetched actions without a file cover only the days they fall on."""
    cov = defaultdict(list)
    for f in ca_files(data_dir):
        rows = src.read_ca_csv(f)
        m = re.match(r"CF-CA-equities-(.+?)-(\d{2}-\d{2}-\d{4})-to-(\d{2}-\d{2}-\d{4})", f.name)
        if m:
            a, b = (dt.datetime.strptime(x, "%d-%m-%Y").date() for x in m.group(2, 3))
            cov[m.group(1)].append((a, b))
            continue
        m = re.match(r"CF-CA-equities-(.+)-(\d{2}-[A-Za-z]{3}-\d{4})", f.name)
        if m:
            b = dt.datetime.strptime(m.group(2), "%d-%b-%Y").date()
            first = min((dt.date.fromisoformat(r["ex_date"]) for r in rows), default=b)
            cov[m.group(1)].append((first, b))
            continue
        for r in rows:
            d = dt.date.fromisoformat(r["ex_date"])
            cov[r["symbol"]].append((d, d))
    for old, new in load_symbol_changes(data_dir).items():
        if old in cov:
            cov[new] += cov[old]
    return cov


def uncovered(ranges: list, start: dt.date, end: dt.date, slack_days: int = 45) -> list:
    """Parts of [start, end] not covered by any range, ignoring gaps shorter than slack_days."""
    gaps, cur = [], start
    for a, b in sorted(ranges):
        if a > cur + dt.timedelta(days=1):
            gaps.append((cur, min(a, end)))
        cur = max(cur, b)
        if cur >= end:
            break
    if cur < end:
        gaps.append((cur, end))
    return [(a, b) for a, b in gaps if (b - a).days > slack_days and a < end]


def add_dividends(args, data_dir: Path, loaded: dict, broker: list[str]):
    """Fetch NSE corporate actions for the stocks held and append dividend rows to each broker
    portfolio (in place).  Offline or on failure: the cached actions are used."""
    fmap = load_fund_map(data_dir)
    eq_map = extend_eq_map(data_dir, {t["isin"] for p in broker for t in loaded[p][0]})
    eligible = {k for k, m in fmap.items() if k.startswith("IBKR:") and m["asset_class"] in ("Equity", "Intl Equity")}
    fetched = []
    if not args.offline:
        syms = sorted({eq_map[k]["nse_symbol"] for k in eligible if k in eq_map})
        start = min(dt.date.fromisoformat(t["date"]) for p in broker for t in loaded[p][0])
        fetched, errs = src.fetch_nse_corporate_actions(syms, start, dt.date.today())
        if errs:
            print(f"!! NSE corporate actions: {len(errs)} problem(s), e.g. {errs[0]}\n"
                  "!! Using cached / downloaded corporate actions for those.")
        else:
            print(f"   NSE corporate actions fetched for {len(syms)} symbol(s).")
    now = load_symbol_changes(data_dir)
    actions = [{**a, "symbol": now.get(a["symbol"], a["symbol"])} for a in load_corporate_actions(data_dir, fetched)]
    any_gap, gap_syms = False, []
    for p in broker:
        txs, schemes, info = loaded[p]
        manual = {(t["isin"], t["date"]) for t in txs if t["type"] == "EQ_DIVIDEND"}
        rows, log = auto_dividends(p, txs, actions, eq_map, eligible, manual, info.get("account") or "IBKR")
        rows = [{**r, "amc": broker_name(info)} for r in rows]
        txs += rows
        write_csv(data_dir / f"{p}_dividends_auto.csv",
                  [{"date": r["date"], "symbol": r["scheme"], "amount": -r["amount"], "note": r["description"]}
                   for r in rows], DIV_FIELDS)
        total = sum(-r["amount"] for r in rows)
        print(f"   {p}: {len(rows)} dividend(s) from NSE corporate actions, {fmt_inr(total)} "
              f"(gross of TDS; listed in {p}_dividends_auto.csv)")
        for line in log:
            print("     ", line)
        today = dt.date.today()
        cover = ca_coverage(data_dir, actions)
        for k in sorted(eligible):
            rows_k = [t for t in txs if t["isin"] == k]
            if not rows_k or k not in eq_map:
                continue
            sym = eq_map[k]["nse_symbol"]
            # the period over which shares were held: first acquisition to today (or last sale)
            start = dt.date.fromisoformat(min(t["date"] for t in rows_k if (t["units"] or 0) > 0) if
                                          any((t["units"] or 0) > 0 for t in rows_k) else today.isoformat())
            held_now = sum(t["units"] or 0 for t in rows_k) > 1e-9
            end = today if held_now else dt.date.fromisoformat(max(t["date"] for t in rows_k))
            gaps = uncovered(cover.get(sym, []), start, end)
            if gaps:
                spans = ", ".join(f"{a:%d-%b-%Y} to {b:%d-%b-%Y}" for a, b in gaps)
                print(f"!! {sym}: no NSE corporate actions for {spans} - dividends in that period are missing.")
                any_gap = True
                gap_syms.append(sym)
    if any_gap:
        print("   To fill a gap: nseindia.com > Corporate Filings > Corporate Actions, pick the stock and the "
              "dates, Download (.csv), save it as NSE names it in the data folder or its corporate_actions "
              "sub-folder. Older files can stay.")
    return gap_syms


def cmd_update(args, data_dir: Path):
    ports = portfolios_in(data_dir)
    if not ports:
        raise SystemExit(f"No portfolios in {data_dir}. Run `import` first.")
    loaded = {p: load_portfolio(data_dir, p) for p in ports}
    broker = [p for p in ports if loaded[p][2].get("source") == "IBKR"]
    for p in broker:  # new symbols (e.g. a demerged company added in adjustments.csv) get map rows
        txs, schemes, info = loaded[p]
        now, fmap = load_symbol_changes(data_dir), load_fund_map(data_dir)
        groups = {}
        for r in read_csv(data_dir / f"{p}_adjustments.csv"):
            if r.get("group_with"):
                child, parent = (f"IBKR:{now.get(r[k].strip(), r[k].strip())}" for k in ("symbol", "group_with"))
                parent = groups.get(parent) or fmap.get(parent, {}).get("xirr_group") or parent
                if parent != child:
                    groups[child] = parent
        rows_by = defaultdict(list)
        for t in txs:
            rows_by[t["isin"]].append(t)
        defaults = []
        for s in schemes:
            ac, b = ibkr_default_class(s["isin"], rows_by[s["isin"]])
            defaults.append({**s, "default_basket": b, "default_class": ac,
                             "default_group": groups.get(s["isin"], "")})
        extend_fund_map(data_dir, defaults)
    status = {"ca_gaps": [], "notes": [], "bench_end": None, "history": [], "workbook": None}
    if broker:
        status["ca_gaps"] = add_dividends(args, data_dir, loaded, broker)
    all_funds = [f for p, (t, s, _) in loaded.items() for f in build_funds(t, s, load_fund_map(data_dir))]

    cache = load_nav_cache(data_dir)
    amfi, nse, notes = {}, {}, []
    if args.offline:
        notes.append("Prices: offline run - last cached AMFI/NSE prices, else CAS / last-trade prices.")
    else:
        try:
            amfi, url = src.fetch_amfi_nav()
            notes.append(f"NAVs: AMFI ({url}) fetched {dt.datetime.now():%d-%b-%Y %H:%M}.")
        except ConnectionError as e:
            print(f"!! {e}\n!! Falling back to cached / CAS NAVs.")
            notes.append("NAVs: AMFI fetch FAILED - cached AMFI NAVs, else CAS valuation NAVs.")
        if broker:
            try:
                nse, nse_day, url = src.fetch_nse_bhavcopy()
                notes.append(f"Stock prices: NSE bhavcopy for {nse_day:%d-%b-%Y}.")
                write_csv(data_dir / "nse_symbols.csv", [{"symbol": k, "name": v["name"], "isin": v["isin"]}
                                                         for k, v in sorted(nse.items())], ["symbol", "name", "isin"])
            except ConnectionError as e:
                print(f"!! {e}\n!! Falling back to prices.csv / cached / last-trade prices.")
                notes.append("Stock prices: NSE fetch FAILED - prices.csv, cached, else last-trade prices.")
    note = "  ".join(notes)
    extra = defaultdict(list)
    if broker:
        em = extend_eq_map(data_dir, {f["isin"] for f in all_funds}, nse)
        manual = load_manual_prices(data_dir)
        for f in all_funds:
            key = f["isin"]
            if not key.startswith("IBKR:"):
                continue
            if is_cash(key):
                extra[key].append({"nav": 1.0, "date": dt.date.fromisoformat(f["cas_nav_date"] or
                                                                              dt.date.today().isoformat()),
                                   "source": "cash", "amfi": "", "name": f["scheme"], "category": ""})
                continue
            m = em.get(key, {})
            rec = nse.get(m.get("nse_symbol", ""))
            if rec:
                extra[key].append({"nav": rec["close"], "date": nse_day, "source": "NSE", "amfi": "",
                                   "name": rec["name"] or m.get("name", ""), "category": ""})
            for sym in (key.split(":", 1)[1], m.get("nse_symbol", "")):
                if sym in manual:
                    extra[key].append(manual[sym])
                    break
    navs = pick_navs(all_funds, amfi, cache, extra)
    write_csv(data_dir / "nav_latest.csv",
              [{"isin": k, **{**v, "date": v["date"].isoformat(),
                              "source": v["source"].replace(" (cached)", "")}} for k, v in navs.items()],
              ["isin", "amfi", "name", "nav", "date", "source", "category"])
    for line in classify_fund_map(data_dir, navs):
        print("   fund_map.csv default:", line)
    fund_map = load_fund_map(data_dir)
    others = load_other_assets(data_dir)

    results, infos, txs_by_p = [], {}, {}
    for p in ports:
        txs, schemes, info = loaded[p]
        res = compute(p, txs, build_funds(txs, schemes, fund_map), navs)
        results.append(res)
        infos[p], txs_by_p[p] = info, txs
        write_csv(data_dir / f"holdings_{p}.csv",
                  [{**r, "folios": " ".join(r["folios"]), "nav_date": r["nav_date"] or ""} for r in res["rows"]],
                  ["isin", "scheme", "short_name", "basket", "asset_class", "category", "group", "folios", "open",
                   "units", "nav", "nav_date", "nav_source", "value", "invested", "withdrawn", "gain",
                   "xirr", "cas_cost", "first", "last"])
        print(f"\n== {p}  ({info['investor']}, CAS to {info['period_to']}, valued {res['end']:%d-%b-%Y})")
        print(f"   {'Bkt':<4}{'Fund':<52} {'Value':>14} {'Invested':>14} {'Gain':>14}  {'XIRR':>7}  NAV source")
        for r in sorted(res["rows"], key=lambda r: -r["value"]):
            if not r["open"]:
                continue
            nm = (r["short_name"] or r["scheme"])[:52]
            print(f"   {r['basket'] or '?':<4}{nm:<52} {fmt_inr(r['value']):>14} {fmt_inr(r['invested']):>14} "
                  f"{fmt_inr(r['gain']):>14}  {fmt_pct(r['xirr'])}  "
                  + (f"{r['nav_source']} {r['nav_date']:%d-%b}" if r["nav_date"] else "no price"))
        closed = [r for r in res["rows"] if not r["open"]]
        print(f"   HELD TODAY  value {fmt_inr(res['value'])}  XIRR {fmt_pct(res['xirr_current'])}"
              f"   ({len(res['flows_current'])} cash flows)")
        print(f"   SINCE START incl. {len(closed)} closed funds: invested {fmt_inr(res['invested'])}  "
              f"withdrawn {fmt_inr(res['withdrawn'])}  gain {fmt_inr(res['gain'])}  XIRR {fmt_pct(res['xirr'])}  "
              f"({len(res['flows'])} cash flows, {min(d for d, _ in res['flows']):%d-%b-%Y} to {res['end']:%d-%b-%Y})")
        for r in res["rows"]:
            if r["open"] and r["nav_source"] not in ("AMFI", "NSE", "cash"):
                print(f"!! {r['scheme'][:60]}: NAV from {r['nav_source']} ({r['nav_date']})")
            if r["open"] and not r["basket"]:
                print(f"!! {r['scheme'][:60]}: no basket - set it in fund_map.csv")
    if len(results) > 1:
        end = max(r["end"] for r in results)
        v = sum(r["value"] for r in results)
        print(f"\n== ALL  value {fmt_inr(v)}  XIRR held today "
              f"{fmt_pct(xirr([fl for r in results for fl in r['flows_current']] + [(end, v)]))}  since start "
              f"{fmt_pct(xirr([fl for r in results for fl in r['flows']] + [(end, v)]))}")

    sleeves = compute_sleeves(load_sleeves(data_dir), txs_by_p, navs, max(r["end"] for r in results))
    for slv in sleeves:
        print(f"\n== PAIR {slv['name']}  (units bought since {slv['start']})")
        for sd in slv["sides"]:
            share = sd["value"] / slv["value"] if slv["value"] else 0
            print(f"   {sd['side']:<14} value {fmt_inr(sd['value']):>12}  invested {fmt_inr(sd['invested']):>12}  "
                  f"XIRR {fmt_pct(sd['xirr'])}  share {share:6.1%}")
        if len(slv["sides"]) == 2:
            lo = min(slv["sides"], key=lambda sd: sd["value"])
            gap = abs(slv["sides"][0]["value"] - slv["sides"][1]["value"])
            print(f"   Next money -> {lo['side']} (gap {fmt_inr(gap)})")
    bname, series = load_benchmark(data_dir)
    brows = benchmark_rows(results, sleeves, series) if series else []
    if series:
        print(f"\n== BENCHMARK {bname} (index data {series[0][0]:%d-%b-%Y} to {series[-1][0]:%d-%b-%Y})")
        for b in brows:
            if b["b_value"] is None:
                print(f"   {b['portfolio'][:20]:<21}{b['what'][:44]:<46} {b['note']}")
                continue
            ks = f"{b['ks']:.2f}x" if b["ks"] is not None else "n/a"
            print(f"   {b['portfolio'][:20]:<21}{b['what'][:44]:<46} actual {fmt_inr(b['value']):>13} {fmt_pct(b['xirr'])}"
                  f"   index {fmt_inr(b['b_value']):>13} {fmt_pct(b['b_xirr'])}   multiple {ks}")
        stale = (max(r["end"] for r in results) - series[-1][0]).days
        if stale > 7:
            print(f"!! benchmark data ends {series[-1][0]:%d-%b-%Y}, {stale} days before your prices - download the "
                  "latest TRI into the benchmark folder.")
    else:
        print("\n   (No benchmark yet: save Nifty 500 Total Returns Index CSVs from niftyindices.com > Reports > "
              "Historical Data into a 'benchmark' sub-folder of the data folder.)")
    history = record_history(data_dir, results, dt.date.today())
    out = build_workbook(data_dir / f"MF_Portfolio_{dt.date.today():%Y-%m-%d}.xlsx",
                         results, infos, txs_by_p, navs, note, others, sleeves, (bname, series, brows), history)
    print(f"\nWorkbook: {out}\n{note}")
    status.update(notes=notes, bench_end=series[-1][0] if series else None, history=history, workbook=out,
                  infos=infos, ends={r["portfolio"]: r["end"] for r in results})
    return status


# ------------------------------------------------------------------------- run ----
def classify_inbox_file(f: Path) -> str:
    """'cas' | 'ibkr' | 'ca' | 'tri' | 'price_index' | '' (not recognised), from name and first line."""
    name = f.name
    if f.suffix.lower() == ".pdf":
        return "cas"
    if f.suffix.lower() != ".csv":
        return ""
    if name.startswith("CF-CA-"):
        return "ca"
    try:
        with open(f, encoding="utf-8-sig", errors="replace") as fh:
            head = fh.readline().lower()
    except OSError:
        return ""
    if re.search(r"U\d+_\d{8}_\d{8}", name) or head.startswith("statement,"):
        return "ibkr"
    flat = head.replace(" ", "").replace('"', "")
    if "totalreturn" in flat or ",tri" in flat:
        return "tri"
    if "_pr_" in name.lower() or ("open" in flat and "close" in flat and "indexname" in flat):
        return "price_index"
    return ""


def _move(f: Path, folder: Path, new_name: str | None = None) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    dest = folder / (new_name or f.name)
    if dest.exists():
        dest.unlink()  # a newer download of the same file replaces the old one
    f.replace(dest)
    return dest


def pick_portfolio(question: str, default: str) -> str:
    while True:
        a = input(f"{question} [{default}]: ").strip() or default
        if len(a) <= 18 and a.replace("_", "").replace("-", "").isalnum():
            return a
        print("   letters/digits/-/_ only, max 18 characters (it becomes a sheet name)")


def statement_date(text: str):
    """A statement's end date as stored: ISO for IBKR, '03-Dec-2026' for a CAS. None if unreadable."""
    for fmt in ("%Y-%m-%d", "%d-%b-%Y", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(str(text).strip(), fmt).date()
        except ValueError:
            pass
    return None


def cmd_run(args, data_dir: Path):
    """Everything in one go: sort what was dropped in the inbox, import it, update, checklist."""
    inbox = data_dir / "inbox"
    inbox.mkdir(parents=True, exist_ok=True)
    not_used = inbox / "not used"
    files = sorted(f for f in inbox.iterdir() if f.is_file())
    print(f"Inbox: {inbox}  ({len(files)} file(s))")
    kinds = defaultdict(list)
    for f in files:
        kinds[classify_inbox_file(f)].append(f)
    problems = []

    for f in kinds["ca"]:
        _move(f, data_dir / "corporate_actions")
        print(f"   corporate actions  <- {f.name}")
    for f in kinds["tri"]:
        _move(f, data_dir / "benchmark")
        print(f"   benchmark index    <- {f.name}")
    for f in kinds["price_index"]:
        _move(f, not_used)
        problems.append(f"{f.name}: the PRICE index (no dividends) - download the Total Returns Index instead. "
                        "Moved to inbox\\not used.")
    for f in kinds[""]:
        problems.append(f"{f.name}: not recognised - left in the inbox.")

    # CAS PDFs: the portfolio is found from the investor name of an earlier import
    known = {}
    for p in portfolios_in(data_dir):
        i = json.loads((data_dir / f"{p}_info.json").read_text(encoding="utf-8"))
        if i.get("source") != "IBKR" and i.get("investor"):
            known[i["investor"].strip().lower()] = p
    last_pw = None
    for f in kinds["cas"]:
        print(f"\n-- {f.name}")
        try:
            pw = ""
            if src.is_pdf_encrypted(f):
                pw = getpass.getpass("   PDF password" + (" (Enter = same as the previous one)" if last_pw else "")
                                     + ": ") or (last_pw or "")
            txs, schemes, info = src.read_cas(f, "?", pw)
            last_pw = pw
        except SystemExit as e:
            if str(e).startswith("Wrong password"):
                problems.append(f"{f.name}: wrong password - left in the inbox; run again.")
            else:
                _move(f, not_used)
                problems.append(f"{f.name}: {e} Moved to inbox\\not used.")
            continue
        except Exception as e:  # not a CAMS/KFintech CAS (e.g. an NSDL statement or a contract note)
            _move(f, not_used)
            problems.append(f"{f.name}: could not be read as a CAMS/KFintech CAS ({type(e).__name__}). "
                            "Moved to inbox\\not used.")
            continue
        who = info["investor"].strip()
        p = known.get(who.lower()) or pick_portfolio(f"   New investor '{who}'. Portfolio name for them", "ME")
        for r in txs + schemes:
            r["portfolio"] = p
        info["portfolio"] = p
        try:
            info = import_cas(f, p, data_dir, parsed=(txs, schemes, info))
        except SystemExit as e:
            problems.append(f"{f.name}: not imported - {e} Left in the inbox.")
            continue
        known[who.lower()] = p
        _move(f, data_dir / "cas", f"{p}_CAS_to_{info['period_to']}.pdf")

    # IBKR CSVs: filed per account; the whole folder (every year) is imported together
    accounts = {}
    for f in kinds["ibkr"]:
        m = re.search(r"(U\d+)_\d{8}_\d{8}", f.name)
        acct = m.group(1) if m else "unknown"
        accounts[acct] = data_dir / "ibkr" / acct
        _move(f, accounts[acct])
        print(f"   IBKR statement     <- {f.name}")
    for acct, folder in accounts.items():
        p = next((q for q in portfolios_in(data_dir)
                  if json.loads((data_dir / f"{q}_info.json").read_text(encoding="utf-8")).get("account") == acct), None)
        p = p or pick_portfolio(f"   IBKR account {acct}: portfolio name", "IBKR")
        print(f"\n-- IBKR {acct} -> {p}  (all {len(list(folder.glob('*.csv')))} statement(s) in {folder})")
        try:
            import_ibkr(sorted(folder.glob("*.csv")), p, data_dir)
        except SystemExit as e:
            problems.append(f"IBKR {acct}: not imported - {e}")

    print("\n-- update")
    st = cmd_update(args, data_dir)

    # ---- checklist
    today = dt.date.today()
    print("\n" + "=" * 30 + " CHECKLIST " + "=" * 30)
    for p, i in st["infos"].items():
        to = statement_date(i.get("period_to", ""))
        age = (today - to).days if to else None
        what = "IBKR statements" if i.get("source") == "IBKR" else "CAS"
        flag = "ok" if age is not None and age <= 45 else "!!"
        print(f" [{flag}] {p:<10} {what} up to {to:%d-%b-%Y} ({age} days old)" if to else
              f" [!!] {p:<10} {what}: end date unknown ({i.get('period_to')!r})"
              + ("" if flag == "ok" else " - transactions after that date are missing; download a new one"))
    if st["ca_gaps"]:
        print(f" [!!] Corporate actions missing for {', '.join(sorted(set(st['ca_gaps'])))} - see the !! lines above")
    elif any(i.get("source") == "IBKR" for i in st["infos"].values()):
        print(" [ok] Corporate actions cover every stock held")
    if st["bench_end"] is None:
        print(" [!!] Benchmark: no index data - put Nifty 500 Total Returns Index CSVs in the inbox")
    else:
        lag = (max(st["ends"].values()) - st["bench_end"]).days
        print(f" [{'ok' if lag <= 7 else '!!'}] Benchmark index up to {st['bench_end']:%d-%b-%Y}"
              + ("" if lag <= 7 else f" ({lag} days behind your prices - download the latest piece)"))
    failed = [n for n in st["notes"] if "FAILED" in n or "offline" in n]
    print(f" [{'!!' if failed else 'ok'}] " + ("  ".join(failed) if failed else "Prices: fetched today"))
    pts = sorted({h["date"] for h in st["history"]})
    print(f" [ok] History: {len(pts)} build day(s), first {pts[0]}")
    for pr in problems:
        print(f" [!!] {pr}")
    print(f"\nWorkbook: {st['workbook']}")
    if not args.no_open and hasattr(os, "startfile"):
        try:
            os.startfile(st["workbook"])  # Windows: open it in Excel
        except OSError:
            pass


def self_test():
    ok = True

    def check(name, cond):
        nonlocal ok
        print(("PASS " if cond else "FAIL ") + name)
        ok &= bool(cond)

    d0 = dt.date(2020, 1, 1)
    check("xirr 10% over 365 days", abs(xirr([(d0, -100), (d0 + dt.timedelta(365), 110)]) - 0.10) < 1e-9)
    check("xirr undefined with one sign", xirr([(d0, -100), (d0 + dt.timedelta(10), -5)]) is None)
    r = xirr([(d0, -1000), (dt.date(2020, 7, 1), -1000), (dt.date(2021, 6, 30), 2300)])
    npv = -1000 - 1000 / (1 + r) ** (182 / 365) + 2300 / (1 + r) ** (546 / 365)
    check("xirr root has NPV ~ 0", abs(npv) < 1e-6)
    check("xirr negative return", xirr([(d0, -100), (d0 + dt.timedelta(365), 80)]) < -0.19)

    tx = lambda t, a=None, u=None, desc="": {"type": t, "amount": a, "units": u, "description": desc}
    check("purchase is outflow", cash_flow(tx("PURCHASE", 99995.0, 10.0))[0] == -99995.0)
    check("stamp duty is outflow", cash_flow(tx("STAMP_DUTY_TAX", 5.0))[0] == -5.0)
    check("STT ignored (netted)", cash_flow(tx("STT_TAX", 1.0))[0] == 0.0)
    check("redemption is inflow", cash_flow(tx("REDEMPTION", -50000.0, -100.0))[0] == 50000.0)
    check("switch is internal", cash_flow(tx("SWITCH_IN", 100.0, 1.0))[1] is False)
    check("dividend reinvest no cash", cash_flow(tx("DIVIDEND_REINVEST", 65.38, 6.4))[0] == 0.0)
    check("segregation no cash", cash_flow(tx("SEGREGATION", None, 979.1))[0] == 0.0)
    check("transaction charge outflow", cash_flow(tx("MISC", 100.0, None, "*** Transaction charges ***"))[0] == -100.0)
    check("nominee row ignored", cash_flow(tx("MISC", None, None, "***Registration of Nominee***"))[0] == 0.0)

    eight = ("Scheme Code;ISIN Div Payout/ ISIN Growth;ISIN Div Reinvestment;Scheme Name;Plan;Option;"
             "Net Asset Value;Date\n\nOpen Ended Schemes(Equity Scheme - Flexi Cap Fund)\n\nExample Mutual Fund\n\n"
             "100001;INF000A01011;-;Example Flexi Cap Fund;Direct Plan;Growth;25.1234;09-Oct-2026\n"
             "999999;INF000000001;INF000000002;Dead Fund;Direct Plan;IDCW;N.A.;01-Jan-2020\n"
             "\nOpen Ended Schemes(Hybrid Scheme - Arbitrage Fund)\n\n"
             "100002;INF000A01029;-;Example Arbitrage Fund;Direct Plan;Growth;11.5;09-Oct-2026\n")
    six = ("Scheme Code;ISIN Div Payout/ ISIN Growth;ISIN Div Reinvestment;Scheme Name;Net Asset Value;Date\n"
           "100003;INF000B01010;-;Example Focused Fund - Direct - Growth;14.2;09-Oct-2026\n")
    n8, n6 = src.parse_amfi_nav(eight), src.parse_amfi_nav(six)
    check("AMFI 8-col parse", n8.get("INF000A01011", {}).get("nav") == 25.1234)
    check("AMFI N.A. skipped", "INF000000001" not in n8)
    check("AMFI 6-col parse", n6.get("INF000B01010", {}).get("date") == dt.date(2026, 10, 9))
    check("AMFI category carried", n8["INF000A01029"]["category"] == "Hybrid Scheme - Arbitrage Fund")
    check("indian grouping", fmt_inr(7452023.28) == "₹74,52,023" and fmt_inr(-123456) == "-₹1,23,456")

    check("basket: arbitrage -> 1", default_class("Hybrid Scheme - Arbitrage Fund", "") == ("Arbitrage", "1"))
    check("basket: liquid -> 1", default_class("Debt Scheme - Liquid Fund", "") == ("Debt", "1"))
    check("basket: short duration -> 2", default_class("Debt Scheme - Short Duration Fund", "") == ("Debt", "2"))
    check("basket: gilt -> 3", default_class("Debt Scheme - Gilt Fund", "") == ("Debt", "3"))
    check("basket: ELSS -> 3", default_class("Equity Scheme - ELSS", "") == ("Equity", "3"))
    check("basket: FoF overseas", default_class("Other Scheme - FoF Overseas", "") == ("Intl Equity", "3"))
    check("basket: unknown stays blank", default_class("", "x") == ("", ""))

    # IBKR: one buy with stamp duty + STT on top, a deposit, a whole-share transfer, an IDCW unit credit
    secs = {"Trades": [{"DataDiscriminator": "Order", "Asset Category": "Stocks", "Symbol": "ABC",
                        "Date/Time": "2024-11-14, 14:38:49", "Quantity": "40", "T. Price": "1250",
                        "Proceeds": "-50000", "Comm/Fee": "-8.9413", "Code": "O"}],
            "Transaction Fees": [{"Symbol": "ABC", "Date/Time": "2024-11-14, 14:38:49", "Description": "ABC LTD", "Amount": "-1.8613"},
                                 {"Symbol": "ABC", "Date/Time": "2024-11-15, 06:50:00", "Description": "IN Stamp Duty Delivery", "Amount": "-7.5"},
                                 {"Symbol": "ABC", "Date/Time": "2024-11-15, 06:50:00", "Description": "IN Securities Transaction Tax Delivery", "Amount": "-50"}],
            "Deposits & Withdrawals": [{"Settle Date": "2024-10-25", "Description": "EFT", "Amount": "50066.4413"}],
            "Transfers": [{"Symbol": "XYZ", "Date": "2024-01-09", "Direction": "In", "Qty": "100", "Market Value": "804,580.00"},
                          {"Symbol": "ETF", "Date": "2024-02-01", "Direction": "In", "Qty": "0.266", "Market Value": "266.00"}]}
    rows, _ = ibkr_transactions(secs, "T", "U1")
    cash_bal = sum(r["units"] for r in rows if r["isin"] == "IBKR:CASH")
    check("IBKR: fee on trade line not double-counted, cash ~0", abs(cash_bal) < 1e-6)
    check("IBKR: buy+fees are internal (portfolio flow = deposit only)",
          abs(sum(cash_flow(r)[0] for r in rows if r["isin"] in ("IBKR:CASH", "IBKR:ABC")) + 50066.4413) < 1e-6)
    check("IBKR: transfer-in is an external outflow at market value",
          [cash_flow(r) for r in rows if r["isin"] == "IBKR:XYZ"][0][:2] == (-804580.0, True))
    check("IBKR: fractional transfer = units only",
          [(r["type"], cash_flow(r)[0]) for r in rows if r["isin"] == "IBKR:ETF"] == [("EQ_UNITS", 0.0)])
    check("dividend: 'Interim Dividend - Rs 5.25 Per Share'", dividend_per_share("Interim Dividend - Rs 5.25 Per Share") == 5.25)
    check("dividend: two in one purpose", dividend_per_share("Final Dividend - Rs 2 Per Share / Special Dividend - Rs 3 Per Share") == 5.0)
    check("dividend: 'Rs - 1.50' and 'Rs.4'", dividend_per_share("Dividend - Rs - 1.50 Per Share") == 1.5
          and dividend_per_share("Dividend Rs.4 Per Share") == 4.0)
    check("dividend: percent of face value", dividend_per_share("Dividend - 50%", 10) == 5.0)
    check("dividend: 'Final Rs 16 + Special Rs 5' = 21", dividend_per_share(
        "Annual General Meeting/Dividend Final Rs 16 + Special Rs 5 Per Share") == 21.0)
    check("dividend: 'Rs.16/- Per Share' and 'And Dividend'", dividend_per_share(
        "Annual General Meeting And Dividend Rs.16/- Per Share") == 16.0)
    check("dividend: face value mention ignored", dividend_per_share(
        "Dividend - Rs 5 Per Share Of Face Value Rs 2") == 5.0)
    check("dividend: with bonus in same purpose", dividend_per_share(
        "Annual General Meeting/Dividend - Rs 2.50 Per Share/Bonus 1:10 (Revised)") == 2.5)
    D = dt.date
    check("coverage: gap found between downloads", uncovered([(D(2010, 4, 1), D(2018, 1, 1)), (D(2022, 1, 1), D(2026, 10, 10))],
                                                         D(2010, 10, 18), D(2026, 10, 10)) == [(D(2018, 1, 1), D(2022, 1, 1))])
    check("dividend: split is not a dividend", dividend_per_share(
        "Face Value Split (Sub-Division) - From Rs 10/- Per Share To Re 1/- Per Share") == 0)
    ca = [src.normalise_ca({"SYMBOL": "ABC", "PURPOSE": "Dividend - Rs 2 Per Share", "FACE VALUE": "10", "EX-DATE": "15-Nov-2024"}),
          src.normalise_ca({"symbol": "ABC", "subject": "Dividend - Rs 3 Per Share", "faceVal": "10", "exDate": "14-Nov-2024"})]
    divs, _ = auto_dividends("T", rows, ca, {"IBKR:ABC": {"nse_symbol": "ABC"}}, {"IBKR:ABC"}, set(), "U1")
    check("dividend: shares held before the ex-date only", [(-r["amount"], r["date"]) for r in divs] == [(80.0, "2024-11-15")])
    H = lambda d, typ, amt, u, desc="": {"isin": "IBKR:XYZ", "date": d, "type": typ, "amount": amt, "units": u,
                                         "description": desc, "nav": None}
    rows_h = [H("2010-01-01", "EQ_HIST_BUY", 1000.0, 50.0), H("2015-01-01", "EQ_UNITS", None, 50.0, "Adjustment: 1:1 bonus"),
              H("2024-01-09", "EQ_XFER_IN", 804580.0, 100.0)]
    apply_history(rows_h)
    check("history: transfer swapped for original cost when quantities match",
          [(r["type"], cash_flow(r)[0]) for r in rows_h] == [("EQ_HIST_BUY", -1000.0), ("EQ_UNITS", 0.0), ("EQ_UNITS", 0.0)]
          and sum(r["units"] for r in rows_h) == 100.0)
    rows_h = [H("2010-01-01", "EQ_HIST_BUY", 1000.0, 40.0), H("2024-01-09", "EQ_XFER_IN", 804580.0, 100.0)]
    apply_history(rows_h)
    check("history: ignored when quantities don't match (no double count)",
          [r["type"] for r in rows_h] == ["EQ_XFER_IN"])
    ser = [(dt.date(2020, 1, 1), 100.0), (dt.date(2021, 1, 1), 150.0), (dt.date(2022, 1, 3), 200.0)]
    bv = pme([(dt.date(2020, 1, 1), -1000.0), (dt.date(2021, 1, 1), -1500.0)], dt.date(2022, 1, 5), ser)
    check("benchmark: same flows into index (1000 at 100 + 1500 at 150 -> 20 units x 200)", abs(bv[0] - 4000.0) < 1e-9)
    check("benchmark: holiday uses previous close", level_on(ser, dt.date(2021, 6, 30))[1] == 150.0)
    check("benchmark: KS-PME is 1.00 when you hold exactly the index",
          abs(ks_pme([(dt.date(2020, 1, 1), -1000.0), (dt.date(2021, 1, 1), -1500.0)], dt.date(2022, 1, 5), 4000.0, ser) - 1) < 1e-9)
    check("benchmark: KS-PME stays positive after a big withdrawal", ks_pme(
        [(dt.date(2020, 1, 1), -1000.0), (dt.date(2021, 1, 1), 3000.0)], dt.date(2022, 1, 5), 100.0, ser) > 0)
    import tempfile as _tf
    with _tf.TemporaryDirectory() as _d:
        _pr = Path(_d) / "NIFTY_500_Historical_PR_01012010to31122010.csv"
        _pr.write_text('"Index Name","Date","Open","High","Low","Close"\n"NIFTY 500","31 Dec 2010","1","2","1","2"\n')
        try:
            src.read_index_csv(_pr); _ok = False
        except ValueError:
            _ok = True
        check("benchmark: a price-return (PR) file is refused", _ok)
        _tr = Path(_d) / "NIFTY_500_TRI.csv"
        _tr.write_text('"Index Name","Date","TotalReturnsIndex"\n"NIFTY 500","31 Dec 2010","6,543.21"\n')
        check("benchmark: TRI header without spaces is read", src.read_index_csv(_tr) == ("NIFTY 500", [(dt.date(2010, 12, 31), 6543.21)]))
    with _tf.TemporaryDirectory() as _d:
        _d = Path(_d)
        for _n, _t in (("U1234567_20250101_20251231.csv", "Statement,Header,Field Name\n"),
                       ("CF-CA-equities-ITC-01-Dec-2026.csv", "x\n"),
                       ("NIFTY 500_TRI.csv", '"Index Name","Date","Total Returns Index"\n'),
                       ("NIFTY_500_Historical_PR_01012010to31122010.csv", '"Index Name","Date","Open","High","Low","Close"\n'),
                       ("CAS.pdf", "%PDF"), ("notes.txt", "x")):
            (_d / _n).write_text(_t)
        check("inbox: files recognised by kind", [classify_inbox_file(_d / n) for n in (
            "U1234567_20250101_20251231.csv", "CF-CA-equities-ITC-01-Dec-2026.csv", "NIFTY 500_TRI.csv",
            "NIFTY_500_Historical_PR_01012010to31122010.csv", "CAS.pdf", "notes.txt")]
            == ["ibkr", "ca", "tri", "price_index", "cas", ""])
    _h_old = [{"date": "2026-06-01", "portfolio": "A", "value": "1"}, {"date": "2026-12-03", "portfolio": "A", "value": "2"}]
    _h_new = [{"date": "2026-12-03", "portfolio": "A", "value": "3"}]
    check("history: a rebuild the same day replaces that day only",
          [h["value"] for h in merge_history(_h_old, _h_new)] == ["1", "3"])
    check("checklist: CAS and IBKR end dates both read",
          (statement_date("03-Dec-2026"), statement_date("2026-10-09"), statement_date("")) ==
          (dt.date(2026, 12, 3), dt.date(2026, 10, 9), None))
    check("benchmark: none when index starts too late", pme([(dt.date(2019, 1, 1), -1.0)], dt.date(2022, 1, 5), ser) is None)
    T = lambda d, typ, amt, u: {"date": d, "type": typ, "amount": amt, "units": u, "description": ""}
    su, sf = sleeve_fund([T("2024-01-01", "PURCHASE", 1000.0, 10.0), T("2025-12-10", "PURCHASE", 600.0, 5.0),
                          T("2026-03-01", "REDEMPTION", -1440.0, -12.0)], "2025-12-01")
    check("sleeve: redemption uses legacy units first (FIFO)", su == 3.0)
    check("sleeve: only the post-start share of a redemption counts",
          [round(c, 2) for _, c in sf] == [-600.0, 240.0])
    bc = src.parse_nse_bhavcopy("TradDt,BizDt,Sgmt,Src,FinInstrmTp,FinInstrmId,ISIN,TckrSymb,SctySrs,FinInstrmNm,ClsPric\n"
                                "2026-10-09,2026-10-09,CM,NSE,STK,1,INE090A01021,ICICIBANK,EQ,ICICI BANK LTD,1401.5\n"
                                "2026-10-09,2026-10-09,CM,NSE,STK,2,INE090A01021,ICICIBANK,BL,ICICI BANK LTD,1399\n")
    check("NSE bhavcopy parse (EQ series preferred)", bc["ICICIBANK"]["close"] == 1401.5 and bc["ICICIBANK"]["isin"] == "INE090A01021")

    sch = [{"folio": "1", "scheme": "Example Ultra Short Bond Fund Super Institutional Plan - Direct", "isin": "A"},
           {"folio": "1", "scheme": "Example Corporate Bond Fund", "isin": "B"},
           {"folio": "1", "scheme": "Example Ultra Short Bond Fund-Direct Super InstPlan-Segregated", "isin": "C"}]
    check("segregated -> parent", segregation_parent(sch[2], sch) == "A")
    print("ALL PASS" if ok else "SOME CHECKS FAILED")
    return ok


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--data-dir", default=DEFAULT_DATA_DIR,
                    help=f"data folder (default: MF_DATA_DIR or ~/samemoney-data; now {DEFAULT_DATA_DIR})")
    ap.add_argument("--self-test", action="store_true")
    sub = ap.add_subparsers(dest="cmd")
    pi = sub.add_parser("import", help="import a detailed CAS PDF (replaces that portfolio's data)")
    pi.add_argument("pdf")
    pi.add_argument("--portfolio", required=True, help="short name, e.g. ME - used in sheet names")
    pi.add_argument("--password", default=None, help="PDF password (omit to be prompted)")
    pi.add_argument("--force", action="store_true", help="import even if units do not reconcile")
    pi.add_argument("--offline", action="store_true", help="do not fetch AMFI NAVs")
    pb = sub.add_parser("import-ibkr", help="import IBKR Activity Statement CSVs - all years together "
                                            "(replaces that portfolio's data)")
    pb.add_argument("files", nargs="+", help="CSV files, a folder of them, or a wildcard like ibkr\\*.csv")
    pb.add_argument("--portfolio", required=True, help="short name, e.g. IBKR - used in sheet names")
    pb.add_argument("--offline", action="store_true", help="do not fetch AMFI / NSE prices")
    pb.add_argument("--force", action="store_true", help="import even if the files cover fewer years than before")
    pu = sub.add_parser("update", help="refresh NAVs (AMFI) and stock prices (NSE), rebuild the workbook")
    pu.add_argument("--offline", action="store_true", help="do not fetch AMFI / NSE prices")
    pr = sub.add_parser("run", help="do everything: file what is in the data folder's inbox, import it, update, "
                                    "print a checklist (one-step command)")
    pr.add_argument("--offline", action="store_true", help="do not fetch AMFI / NSE prices")
    pr.add_argument("--no-open", action="store_true", help="do not open the workbook afterwards")
    args = ap.parse_args(argv)
    if args.self_test:
        sys.exit(0 if self_test() else 1)
    data_dir = Path(args.data_dir)
    if args.cmd in ("import", "import-ibkr"):
        if len(args.portfolio) > 18 or not args.portfolio.replace("_", "").replace("-", "").isalnum():
            raise SystemExit("--portfolio: letters/digits/-/_ only, max 18 chars (it becomes a sheet name).")
        (cmd_import if args.cmd == "import" else cmd_import_ibkr)(args, data_dir)
    elif args.cmd == "update":
        cmd_update(args, data_dir)
    elif args.cmd == "run":
        cmd_run(args, data_dir)
    else:
        ap.print_help()


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")  # ₹ on Windows consoles
    main()
