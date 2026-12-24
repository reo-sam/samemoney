# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 reo-sam
"""Invented people, funds, prices and index levels for `samemoney --demo`. Nothing here is real."""
import csv
import datetime as dt
import random

from . import engine as mp

FUNDS = [("900001", "INF000X00011", "Sample Flexi Cap Fund - Direct Growth", "Equity Scheme - Flexi Cap Fund", 0.145, 0.0095),
         ("900002", "INF000X00029", "Sample Nifty 50 Index Fund - Direct Growth", "Other Scheme - Index Funds", 0.125, 0.0100),
         ("900003", "INF000X00037", "Sample Mid Cap Fund - Direct Growth", "Equity Scheme - Mid Cap Fund", 0.170, 0.0115),
         ("900004", "INF000X00045", "Sample Corporate Bond Fund - Direct Growth", "Debt Scheme - Corporate Bond Fund", 0.072, 0.0010),
         ("900005", "INF000X00052", "Sample Arbitrage Fund - Direct Growth", "Hybrid Scheme - Arbitrage Fund", 0.066, 0.0008)]


def days(a, b):
    while a <= b:
        if a.weekday() < 5:
            yield a
        a += dt.timedelta(days=1)


def build(D, app):
    rnd, end = random.Random(7), dt.date.today() - dt.timedelta(days=1)
    while end.weekday() > 4:
        end -= dt.timedelta(days=1)
    start = dt.date(end.year - 7, 1, 1)
    cal = list(days(start, end))
    market = [rnd.gauss(0, 1) for _ in cal]

    def walk(level, drift, vol, beta):
        out = []
        for m in market:
            level *= 1 + drift / 260 + vol * (beta * m + (1 - beta * beta) ** 0.5 * rnd.gauss(0, 1))
            out.append(level)
        return out

    navs, hist = {}, D / "nav_history"
    hist.mkdir(parents=True)
    for code, isin, name, cat, drift, vol in FUNDS:
        navs[isin] = dict(zip(cal, (round(x, 4) for x in walk(rnd.uniform(20, 90), drift, vol, 0.9 if vol > 0.005 else 0.0))))
        with open(hist / f"{code}.csv", "w", newline="") as fh:
            csv.writer(fh).writerows((d.isoformat(), n) for d, n in navs[isin].items())
    for slug, lvl, drift, folder in (("NIFTY 500", 14000, 0.128, D / "benchmark"), ("NIFTY 50", 15000, 0.118, D / "benchmark" / "NIFTY 50")):
        folder.mkdir(parents=True, exist_ok=True)
        with open(folder / f"{slug}_TRI_demo.csv", "w", newline="") as fh:
            w = csv.writer(fh)
            w.writerow(["Index Name", "Date", "Total Returns Index"])
            w.writerows([slug, f"{d:%d %b %Y}", round(x, 2)] for d, x in zip(cal, walk(lvl, drift, 0.0098, 0.97)))

    def cas(p, investor, plan, extra):
        txs, schemes = [], []
        for n, (i, amount, first) in enumerate(plan):
            code, isin, name, *_ = FUNDS[i]
            folio, bal = f"{p}{n}77/0", 0.0
            ev = [(d, amount) for d in cal if d >= first and (d.day == 10 or (d.day in (11, 12) and d.weekday() == 0))]
            ev += [(next(c for c in cal if c >= d), a) for k, d, a in extra if k == i]
            for d, a in sorted(ev):
                u = round(a / navs[isin][d], 3)
                bal = round(bal + u, 3)
                txs.append({"portfolio": p, "folio": folio, "amc": "Sample Mutual Fund", "scheme": name, "isin": isin, "amfi": code,
                            "date": d.isoformat(), "type": "PURCHASE_SIP" if a == amount else "PURCHASE" if a > 0 else "REDEMPTION",
                            "description": "Invented", "amount": float(a), "units": u, "nav": navs[isin][d], "balance": bal})
            schemes.append({"portfolio": p, "folio": folio, "amc": "Sample Mutual Fund", "scheme": name, "isin": isin, "amfi": code,
                            "close_units": bal, "cas_nav": navs[isin][end], "cas_nav_date": end.isoformat(),
                            "cas_value": None, "cas_cost": None})
        info = {"portfolio": p, "investor": investor, "period_from": f"{start:%d-%b-%Y}", "period_to": f"{end:%d-%b-%Y}",
                "cas_type": "DETAILED", "source_file": "invented", "imported_at": ""}
        with app.quiet():
            mp.import_cas(D / "invented.pdf", p, D, parsed=(txs, schemes, info))

    y = start.year
    cas("ASHA", "Asha Example", [(0, 15000, start), (1, 10000, dt.date(y + 1, 6, 1)), (3, 8000, dt.date(y + 2, 1, 1))],
        [(0, dt.date(y + 1, 3, 25), 200000), (3, dt.date(y + 5, 8, 12), -150000)])
    cas("RAVI", "Ravi Example", [(2, 12000, dt.date(y, 6, 1)), (4, 5000, dt.date(y + 3, 4, 1))], [(2, dt.date(y + 6, 2, 10), -250000)])
    app.set_person(D, "ASHA", "Asha Example", "AAAAA0001A")
    app.set_person(D, "RAVI", "Ravi Example", "AAAAA0002B")

    split_day = next(d for d in cal if d >= dt.date(y + 5, 9, 16))
    trades = [("SAMPLEBANK", dt.date(y + 2, 2, 3), "buy", 120, 640), ("SAMPLEBANK", dt.date(y + 4, 7, 14), "buy", 80, 910),
              ("SAMPLETECH", dt.date(y + 3, 5, 9), "buy", 60, 2150), ("SAMPLETECH", dt.date(y + 6, 1, 20), "sell", 20, 3400),
              ("SAMPLEFOODS", dt.date(y + 3, 11, 2), "buy", 300, 410)]
    app.add_trades(D, "RAVI-SHARES", "Zerodha", "shares",
                   [{"date": next(c for c in cal if c >= d).isoformat(), "symbol": s, "name": s.replace("SAMPLE", "Sample ").title(),
                     "isin": "", "side": side, "qty": q, "price": pr, "amount": float(q * pr), "fees": round(q * pr * 0.0012, 2),
                     "trade_id": "", "note": ""} for s, d, side, q, pr in trades], "invented_tradebook.csv")
    app.set_person(D, "RAVI-SHARES", "Ravi Example", "AAAAA0002B")
    app.rebuild_book(D, "RAVI-SHARES")
    (D / "corporate_actions").mkdir()
    with open(D / "corporate_actions" / f"CF-CA-equities-SAMPLEBANK-01-01-{y}-to-{dt.date.today():%d-%m-%Y}.csv", "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["SYMBOL", "COMPANY NAME", "SERIES", "PURPOSE", "FACE VALUE", "EX-DATE"])
        w.writerow(["SAMPLEBANK", "Sample Bank", "EQ", "Face Value Split (Sub-Division) - From Rs 10/- Per Share To Rs 5/- Per Share", "10", f"{split_day:%d-%b-%Y}"])
        w.writerow(["SAMPLEBANK", "Sample Bank", "EQ", "Dividend - Rs 9 Per Share", "10", f"{dt.date(y + 4, 8, 5):%d-%b-%Y}"])
    rows = [{"isin": i, "amfi": c, "name": n, "nav": navs[i][end], "date": end.isoformat(), "source": "AMFI", "category": cat}
            for c, i, n, cat, *_ in FUNDS]
    rows += [{"isin": f"IBKR:{s}", "amfi": "", "name": n, "nav": pr, "date": end.isoformat(), "source": "NSE", "category": ""}
             for s, n, pr in (("SAMPLEBANK", "Sample Bank", 760.0), ("SAMPLETECH", "Sample Tech", 3650.0), ("SAMPLEFOODS", "Sample Foods", 385.0))]
    mp.write_csv(D / "nav_latest.csv", rows, ["isin", "amfi", "name", "nav", "date", "source", "category"])
    # shares are classed as equity the same way the scripts do it on import
    with app.quiet():
        mp.cmd_update(app.argparse.Namespace(offline=True, no_open=True), D)
    (D / "history.csv").unlink(missing_ok=True)
    mp.write_csv(D / "other_assets.csv", [{"name": "Fixed deposit (sample)", "portfolio": "Asha Example", "basket": "1", "asset_class": "FD",
                                           "value": 300000, "as_of": end.isoformat(), "note": "invented"}], mp.OTHER_FIELDS)
    app.save_goals(D, {"goals": [{"id": "g1", "name": "Retirement", "target": 30000000.0, "year": end.year + 18},
                                 {"id": "g2", "name": "House", "target": 4000000.0, "year": end.year + 4}],
                       "of": {f"ASHA|{FUNDS[0][1]}": "g1", f"ASHA|{FUNDS[1][1]}": "g1", f"RAVI|{FUNDS[2][1]}": "g2",
                              "other|Asha Example|Fixed deposit (sample)": "g2"}})
