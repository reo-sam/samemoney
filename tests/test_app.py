# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 reo-sam
"""Starts the real program on an empty folder and uses it over HTTP, as the page does. Invented data only, no network."""
import csv
import datetime as dt
import http.server
import io
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from pathlib import Path
from unittest import mock

import openpyxl

sys.path.insert(0, str(Path(__file__).parent))
import invented  # noqa: E402

ROOT = Path(__file__).parent.parent
PYTHON = os.environ.get("SAMEMONEY_PYTHON", sys.executable)  # the installed copy's python.exe, to test the Windows installer
ZERODHA = """symbol,isin,trade_date,exchange,segment,series,trade_type,auction,quantity,price,trade_id,order_id,order_execution_time
RELIANCE,INE002A01018,2021-03-01,NSE,EQ,EQ,buy,false,10,2100,1,a,2021-03-01T10:00:00
RELIANCE,INE002A01018,2021-03-01,NSE,EQ,EQ,buy,false,10,2100,2,a,2021-03-01T10:00:00
HDFCBANK,INE040A01034,2021-04-05,NSE,EQ,EQ,buy,false,20,1450.5,3,b,x
HDFCBANK,INE040A01034,2024-04-05,NSE,EQ,EQ,sell,false,5,1500,4,b,x
NIFTY24JANFUT,,2024-01-05,NSE,FO,,buy,false,50,21000,5,b,x
"""


def xirr(flows):
    lo, hi, t0 = -0.99, 10.0, min(d for d, _ in flows)
    for _ in range(200):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if sum(a / (1 + mid) ** ((d - t0).days / 365) for d, a in flows) > 0 else (lo, mid)
    return lo


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def http_error_302(self, req, fp, code, msg, headers):
        return fp


class App(unittest.TestCase):
    mfapi = "http://127.0.0.1:9"  # nothing answers there: no test may go online

    def setUp(self):
        tmp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name) / "data folder"
        with socket.socket() as s:
            s.bind(("127.0.0.1", 0))
            self.port = s.getsockname()[1]
        self.proc = None
        self.addCleanup(self.stop)
        self.start()

    def start(self):
        self.proc = subprocess.Popen(
            [PYTHON, "-u", "-m", "samemoney", "--data-dir", str(self.dir), "--no-open", "--port", str(self.port),
             "--allow-host", "laptop.example.ts.net"], cwd=ROOT, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True,
            encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8", "SAMEMONEY_MFAPI": self.mfapi})
        for line in self.proc.stdout:
            m = re.search(r"(http://127\S+)/\?key=(\S+)", line)
            if m:
                self.url, self.key = m[1], m[2]
                return
        self.fail("the program did not start")

    def stop(self):
        if self.proc:
            self.proc.terminate()
            self.proc.wait(20)
            self.proc.stdout.close()
            self.proc = None

    def call(self, path, data=None, name=None, headers=(), cookie=True, raw=False):
        h = {"Cookie": f"samemoney_{self.port}={self.key}"} if cookie else {}
        if data is not None:
            h["X-MF"] = "1"
        if name:
            h["X-Name"] = urllib.parse.quote(name)
        h.update(headers)
        body = data if isinstance(data, (bytes, type(None))) else json.dumps(data).encode()
        try:
            with urllib.request.urlopen(urllib.request.Request(f"{self.url}/api/{path}", data=body, headers=h), timeout=60) as r:
                code, out = r.status, r.read()
        except urllib.error.HTTPError as e:
            with e:
                code, out = e.code, e.read()
        try:
            return code, out if raw else json.loads(out)
        except ValueError:
            return code, out

    def good(self, *a, **k):
        code, out = self.call(*a, **k)
        self.assertEqual(code, 200, out)
        return out

    def view(self, scope="all"):
        return self.good("view?scope=" + urllib.parse.quote(scope))

    def add_cas(self):
        pdf, *truth = invented.cas()
        r = self.good("upload", pdf, "statement.pdf")
        self.assertTrue(r["locked"])
        o = self.good("open_cas", {"token": r["token"], "password": invented.PASSWORD})
        i = self.good("import_cas", {"token": r["token"], "groups": [{"person": "Asha Example", "portfolio": "ASHA"},
                                                                  {"person": "Ravi Example", "portfolio": "RAVI"}]})
        return o, i, truth

    def add_trades(self, text, portfolio="SHARES", person="Ravi Example", name="tradebook-AB1234-EQ.csv"):
        r = self.good("upload", text if isinstance(text, bytes) else text.encode(), name)
        return r, self.good("import_trades", {k: r[k] for k in ("token", "header", "cols", "order", "holds", "broker")}
                            | {"portfolio": portfolio, "person": person})

    # ---- the statement ----
    def test_cas_of_two_people(self):
        """The invented funds have no ISIN that casparser knows, so this also checks that such funds are kept apart."""
        opened, done, (flows, value, count) = self.add_cas()
        self.assertEqual([(g["pan"], g["holder"], g["funds"]) for g in opened["groups"]],
                         [("••••••111A", "Asha Example", 2), ("••••••222B", "Ravi Example", 2)])
        self.assertEqual(done["added"], count)
        for person, pan in (("Asha", "AAAPA1111A"), ("Ravi", "BBBPB2222B")):
            v = self.view(f"person:{person} Example")
            self.assertAlmostEqual(v["value"], value[pan], delta=1)
            self.assertAlmostEqual(v["xirr"], xirr(flows[pan] + [(invented.END, value[pan])]), places=5)
        v = self.view()
        self.assertAlmostEqual(v["value"], sum(value.values()), delta=1)
        self.assertAlmostEqual(sum(v["classes"].values()), v["value"], delta=1)
        self.assertAlmostEqual(v["persons"]["Asha Example"], value["AAAPA1111A"], delta=1)
        self.assertAlmostEqual(sum(v["persons"].values()), v["value"], delta=1)
        stored = [f.read_bytes() for f in self.dir.rglob("*") if f.is_file()]
        for secret in (b"AAAPA1111A", b"BBBPB2222B", invented.PASSWORD.encode()):
            self.assertFalse(any(secret in b for b in stored), "a PAN or the password was stored")
        self.assertFalse(list(self.dir.glob("tmp*")))

    def test_wrong_password(self):
        r = self.good("upload", invented.cas()[0], "statement.pdf")
        code, e = self.call("open_cas", {"token": r["token"], "password": "no"})
        self.assertEqual(code, 400)
        self.assertIn("Wrong password", e["error"])

    # ---- index ----
    def test_two_indices(self):
        self.add_cas()
        d = dt.date
        self.good("upload", invented.tri_csv("NIFTY 50", 1, end=d(2022, 12, 31)), "a.csv")
        self.assertEqual(self.good("upload", invented.tri_csv("Nifty 50", 1, start=d(2022, 12, 20)), "b (2).csv")["index"], "NIFTY 50")
        r = self.good("upload", invented.tri_csv("", 2, named=False), "Historical.csv")
        self.assertEqual(r["kind"], "index")
        self.assertEqual(self.good("name_index", {"token": r["token"], "index": "nifty500"})["index"], "NIFTY 500")
        bench = {b["name"]: b["all"]["value"] for b in self.view()["bench"]}
        self.assertEqual(set(bench), {"NIFTY 50", "NIFTY 500"})
        self.assertNotAlmostEqual(*bench.values(), delta=1)
        code, e = self.call("upload", b'"Index Name","Date","Open","Close"\n"NIFTY 50","01 Jan 2020","1","2"\n', "p.csv")
        self.assertEqual(code, 400)
        self.assertIn("Total Returns Index", e["error"])

    def fund_site(self, answer):
        """A stand-in for mfapi.in; `answer` is a dict that the test can change."""
        class Site(http.server.BaseHTTPRequestHandler):
            def do_GET(self):
                answer["asked"] = self.path
                body = json.dumps(answer["json"]).encode()
                self.send_response(200)
                self.end_headers()
                self.wfile.write(body)

            def log_message(self, *a):
                pass
        site = http.server.HTTPServer(("127.0.0.1", 0), Site)
        threading.Thread(target=site.serve_forever, daemon=True).start()
        self.addCleanup(site.server_close)
        self.addCleanup(site.shutdown)
        self.stop()
        self.mfapi = f"http://127.0.0.1:{site.server_port}/mf"
        self.start()

    def test_index_fund(self):
        self.add_cas()
        code, e = self.call("index_fund", {"use": True})  # nothing answers
        self.assertEqual(code, 400)
        self.assertIn("did not answer", e["error"])
        levels = invented.walk(7, 50, 0.12, 0.01)
        rows = [{"date": f"{d:%d-%m-%Y}", "nav": f"{x:.4f}"} for d, x in sorted(levels.items(), reverse=True)]
        typo = [dict(r) for r in rows]
        typo[500]["nav"] = str(float(typo[500]["nav"]) * 10)
        typo.append({"date": "31-12-2018", "nav": "0.0000"})
        answer = {"json": {"meta": {"scheme_name": "UTI Nifty 50 Index Fund - Direct Plan - Growth"}, "data": typo}}
        self.fund_site(answer)
        self.good("index_fund", {"use": True})
        self.assertEqual(answer["asked"], "/mf/120716")
        b = self.view()["bench"]
        self.assertEqual([(x["name"], x["fund"]) for x in b], [("UTI Nifty 50 Index Fund", True)])
        # the same money at the same prices, worked out here from scratch; the wrong NAV must not matter
        flows, value, days = invented.cas()[1:3] + (sorted(levels),)
        units = sum(-a / float(f"{levels[max(x for x in days if x <= d)]:.4f}") for f in flows.values() for d, a in f)
        self.assertAlmostEqual(b[0]["all"]["value"], units * levels[invented.END], delta=5)
        text = "\n".join(str(c) for ws in openpyxl.load_workbook(io.BytesIO(self.good("workbook", raw=True))) for row in ws.iter_rows(values_only=True)
                         for c in row if c is not None)
        self.assertIn("stands in for the Nifty 50", text)
        # a broken answer keeps what was there; the index itself comes first and is never mixed with the fund
        for bad in ({"meta": {"scheme_name": "Some Other Fund"}, "data": rows}, {"meta": answer["json"]["meta"], "data": rows[:50]},
                    {"meta": answer["json"]["meta"], "data": []}, []):
            answer["json"] = bad
            self.assertEqual(self.call("index_fund", {"use": True})[0], 400)
        self.assertEqual(self.view()["bench"], b)
        self.good("upload", invented.tri_csv("NIFTY 50", 1), "a.csv")
        both = self.view()["bench"]
        self.assertEqual([x["name"] for x in both], ["NIFTY 50", "UTI Nifty 50 Index Fund"])
        self.assertEqual(both[1], b[0])
        self.good("index_fund", {"use": False})
        self.assertEqual([x["name"] for x in self.view()["bench"]], ["NIFTY 50"])

    def test_index_fund_comes_with_refresh(self):
        """Refresh fetches it unasked only for those without an index, and never again after "Stop using this fund"."""
        from samemoney import app
        with tempfile.TemporaryDirectory() as t:
            book = app.Book(Path(t))
            api, asked = app.Api(book), []
            with mock.patch.object(app, "fetch_index_fund", asked.append), mock.patch.object(book, "run"):
                api.refresh({})
                self.assertEqual(len(asked), 0)  # nothing imported yet
                with mock.patch.object(app.mp, "portfolios_in", return_value=["ME"]), mock.patch.object(book, "state", return_value={}):
                    api.refresh({})
                    self.assertEqual(len(asked), 1)
                    with mock.patch.object(app, "bench_folders", return_value={"NIFTY 50": Path(t)}):
                        api.refresh({})
                        self.assertEqual(len(asked), 1)
                        app.save_settings(Path(t), index_fund=True)
                        api.refresh({})
                        self.assertEqual(len(asked), 2)
                    app.save_settings(Path(t), index_fund=False)
                    api.refresh({})
                    self.assertEqual(len(asked), 2)

    # ---- brokers ----
    def test_zerodha_and_overlap(self):
        r, i = self.add_trades(ZERODHA)
        self.assertEqual((r["broker"], r["count"], r["skipped_count"], i["added"]), ("Zerodha", 4, 1, 4))
        _, i = self.add_trades(ZERODHA + "RELIANCE,INE002A01018,2023-05-02,NSE,EQ,EQ,buy,false,1,2400,6,b,x\n")
        self.assertEqual((i["added"], i["already_there"]), (1, 4))
        book = openpyxl.load_workbook(io.BytesIO(self.good("workbook", raw=True)))
        text = "\n".join(str(c) for ws in book for row in ws.iter_rows(values_only=True) for c in row if c is not None)
        self.assertIn("Zerodha", text)
        self.assertNotIn("Interactive Brokers", text)

    def test_groww_and_upstox(self):
        r = self.good("upload", b"Order history\nName,Ravi\n\nStock name,Symbol,ISIN,Type,Quantity,Value,Exchange,Exchange Order Id,"
                      b"Execution date and time,Order status\n"
                      b'Infosys Ltd,INFY,INE009A01021,BUY,7,"10,500.00",NSE,99,13-02-2023 10:01 AM,Executed\n'
                      b"Infosys Ltd,INFY,INE009A01021,SELL,7,1,NSE,98,14-02-2023 10:01 AM,Cancelled\n", "groww.csv")
        self.assertEqual((r["count"], r["first"][0]["price"], r["first"][0]["date"]), (1, 1500, "2023-02-13"))
        r = self.good("upload", b"Trade Date,Trade Time,Scrip Name,ISIN,Exchange,Segment,Side,Quantity,Price,Trade Value,Trade Num\n"
                      b"05-06-2023,10:00,RELIANCE INDUSTRIES,INE002A01018,NSE,EQ,BUY,2,2500,5000,1\n", "x.csv")
        self.assertEqual((r["broker"], r["first"][0]["symbol"], r["order"]), ("Upstox", "RELIANCE", "dmy?"))

    def test_unknown_broker(self):
        r = self.good("upload", b"When;What;B/S type;Nos;Cost each;Brok\n03/25/2024;TCS;B;3;4000;12\n04/02/2024;TCS;Gift;3;4000;0\n", "odd.csv")
        self.assertFalse(r["ready"])
        r = self.good("remap", {"token": r["token"], "header": r["header"],
                                "cols": {"date": 0, "symbol": 1, "side": 2, "qty": 3, "price": 4, "fees": 5}})
        self.assertEqual((r["count"], r["first"][0]["date"]), (1, "2024-03-25"))
        self.assertIn("Gift", r["skipped"][0]["why"])

    def test_own_format(self):
        """The example in the manual page is the one on the screen, and it is read without a question."""
        example = re.search(r"```csv\n(.*?)```", (ROOT / "docs" / "CSV_FORMAT.md").read_text(encoding="utf-8"), re.S)[1]
        self.assertIn("OWN_CSV=`" + example + "`", (ROOT / "samemoney" / "index.html").read_text(encoding="utf-8"))
        r = self.good("upload", example.encode(), "samemoney-trades.csv")
        self.assertEqual((r["ready"], r["order"], r["count"], r["sells"], r["bought"], r["sold"], r["has_fees"], r["skipped_count"]),
                         (True, "ymd", 2, 1, 11701.5, 4200, True, 0))
        self.assertEqual(set(r["cols"]), {"date", "symbol", "isin", "name", "side", "qty", "price", "fees", "trade_id"})
        # a row may have only the ISIN, once the symbol is known; the empty file holds no trades
        self.add_trades(example)
        r = self.good("upload", (example.splitlines()[0] + "\n2025-01-10,,INE467B01029,,buy,2,4000,,\n").encode(), "more.csv")
        self.assertEqual((r["count"], r["skipped"]), (1, []))
        r = self.good("upload", (example.splitlines()[0] + "\n").encode(), "samemoney-trades.csv")
        self.assertEqual((r["ready"], r["count"]), (True, 0))

    # ---- rupees only ----
    IBKR = """Statement,Header,Field Name,Field Value
Statement,Data,Title,Activity Statement
Trades,Header,DataDiscriminator,Asset Category,Currency,Symbol,Date/Time,Quantity,T. Price,C. Price,Proceeds,Comm/Fee,Basis,Realized P/L,MTM P/L,Code
{trades}Trades,SubTotal,,Stocks,GBP,VUSA,,10,,,-800,-3,,,,
Deposits & Withdrawals,Header,Currency,Settle Date,Description,Amount
{cash}Deposits & Withdrawals,Data,Total in INR,,,99999
"""
    POUNDS = """Trades,Data,Order,Stocks,GBP,VUSA,"2024-03-01, 10:00:00",10,80,81,-800,-3,803,0,10,O
Trades,Data,Order,Stocks,USD,AAPL,"2024-04-01, 10:00:00",5,170,171,-850,-1,851,0,5,O
"""
    INR = """Trades,Data,Order,Stocks,INR,RELIANCE,"2024-03-01, 10:00:00",10,2900,2900,-29000,-20,29020,0,0,O
Trades,Data,Order,Forex,INR,USD.INR,"2024-03-05, 10:00:00",100,83,83,-8300,0,,,0,
"""

    def statement(self, trades, cash, account="U7654321"):
        r = self.good("upload", self.IBKR.format(trades=trades, cash=cash).encode(), f"{account}_20240101_20241231.csv")
        return self.call("import_ibkr", {"tokens": [r["token"]], "portfolio": "IBKR", "person": "Asha Example"})

    def test_ibkr_abroad(self):
        code, out = self.statement(self.POUNDS, "Deposits & Withdrawals,Data,GBP,2024-02-01,Transfer,2000\n")
        self.assertEqual(code, 400)
        self.assertIn("GBP and USD", out["error"])
        self.assertEqual(self.call("state")[1]["portfolios"], [])

    def test_ibkr_mixed(self):
        code, out = self.statement(self.INR + self.POUNDS, "Deposits & Withdrawals,Data,INR,2024-02-01,Transfer,40000\n"
                                                           "Deposits & Withdrawals,Data,GBP,2024-02-01,Transfer,2000\n")
        self.assertEqual(code, 200, out)
        self.assertTrue(any("2 trades or transfers in GBP and USD are not counted" in x["text"] for x in out["state"]["checks"]))
        got = {h["name"]: h["value"] for h in self.view()["holdings"]}
        self.assertEqual(got, {"RELIANCE": 29000, "Cash at Interactive Brokers": 2680})  # 40,000 less 29,020 and the 8,300 changed into dollars
        # as an import from before 0.7.2 looks
        f = self.dir / "IBKR_info.json"
        info = json.loads(f.read_text(encoding="utf-8"))
        info.pop("foreign")
        f.write_text(json.dumps(info), encoding="utf-8")
        self.good("add_other", {"name": "PPF", "value": "1", "basket": "3", "cls": "Debt", "as_of": "2025-12-01", "person": ""})
        self.assertTrue(any(x["level"] == "bad" and "read them as rupees" in x["text"] for x in self.call("state")[1]["checks"]))

    def test_other_currencies_in_a_tradebook(self):
        r = self.good("upload", ("Date,Symbol,ISIN,Side,Quantity,Price,Currency\n2024-03-01,AAPL,,buy,5,170,USD\n2024-03-01,VOD,GB00BH4HKS39,buy,5,70,\n"
                                 "2024-03-01,MSFT,,buy,5,$400,\n2024-03-01,TCS,INE467B01029,buy,5,3900,INR\n2024-03-04,INFY,,buy,5,₹1600,\n").encode(), "mixed.csv")
        self.assertEqual((r["count"], r["foreign"], [x["row"] for x in r["skipped"]]), (2, 3, [2, 3, 4]))
        cols = r["cols"]
        r = self.good("remap", {"token": r["token"], "header": r["header"], "cols": cols})
        self.assertEqual(r["foreign"], 3)

    def test_excel_tradebook(self):
        wb, f = openpyxl.Workbook(), io.BytesIO()
        wb.active.append(["Trade Date", "Symbol", "Buy/Sell", "Qty", "Rate", "Brokerage"])
        wb.active.append([dt.datetime(2022, 1, 10), "ITC", "Buy", 100, 220, 25])
        wb.save(f)
        r = self.good("upload", f.getvalue(), "trades.xlsx")
        self.assertEqual((r["count"], r["first"][0]["fees"]), (1, 25))

    # ---- NSE corporate actions ----
    def test_split_bonus_dividend(self):
        self.add_trades(ZERODHA)
        head = '"SYMBOL","COMPANY NAME","SERIES","PURPOSE","FACE VALUE","EX-DATE"\n'
        self.good("upload", (head + '"RELIANCE","R","EQ","Bonus 1:1","10","28-Oct-2024"\n'
                             '"RELIANCE","R","EQ","Dividend - Rs 10 Per Share","10","19-Aug-2024"\n').encode(), "renamed.csv")
        r = self.good("upload", (head + '"HDFCBANK","H","EQ","Face Value Split (Sub-Division) - From Rs 2/- Per Share To Re 1/- Per Share",'
                                 '"2","19-Sep-2023"\n"HDFCBANK","H","EQ","Bonus 1:1 And Special Dividend - Rs 5 Per Share","1","26-Aug-2025"\n'
                                 ).encode(), "CF-CA-equities-HDFCBANK-01-03-2021-to-31-12-2025.csv")
        self.assertEqual([(p["symbol"], p["kind"], p["units"]) for p in r["state"]["actions"]["proposals"]],
                         [("RELIANCE", "demerger", None), ("HDFCBANK", "split", 20), ("RELIANCE", "bonus", 20), ("HDFCBANK", "bonus", 15)])
        r = self.good("ignore_action", r["state"]["actions"]["proposals"][0])
        while todo := r["state"]["actions"]["proposals"]:
            r = self.good("accept_action", todo[0])
        units = {h["id"]: h["units"] for h in self.view()["holdings"]}
        self.assertEqual((units["IBKR:RELIANCE"], units["IBKR:HDFCBANK"]), (40, 70))
        with open(self.dir / "SHARES_dividends_auto.csv", encoding="utf-8-sig", newline="") as f:
            self.assertEqual(sorted(float(x["amount"]) for x in csv.DictReader(f)), [175, 200])

    # ---- demergers, mergers, new symbols ----
    def shares(self, *rows):
        """(symbol, date, quantity, price), a sale as a minus quantity"""
        self.add_trades("symbol,trade_date,trade_type,quantity,price,trade_id\n" + "".join(
            f"{s},{d},{'buy' if q > 0 else 'sell'},{abs(q)},{p},{n}\n" for n, (s, d, q, p) in enumerate(rows)))

    def nse(self, *symbols):
        """what the engine keeps of NSE's price file after a refresh"""
        (self.dir / "nse_symbols.csv").write_text("symbol,name,isin\n" + "".join(f"{s},{s} LIMITED,\n" for s in symbols), encoding="utf-8")

    def todo(self):
        return self.call("state")[1]["actions"]

    def ca(self, symbol, purpose, day):
        head = '"SYMBOL","COMPANY NAME","SERIES","PURPOSE","FACE VALUE","EX-DATE"\n'
        return self.good("upload", (head + f'"{symbol}","X","EQ","{purpose}","10","{day}"\n').encode(),
                         f"CF-CA-equities-{symbol}-01-01-2015-to-01-12-2026.csv")

    def test_known_demerger(self):
        self.shares(("HINDUNILVR", "2020-01-10", 100, 2000), ("HINDUNILVR", "2025-12-05", 7, 2300), ("ITC", "2021-01-11", 25, 200))
        self.ca("HINDUNILVR", "Demerger", "05-Dec-2025")
        got = [(x["symbol"], x["date"], [(a["symbol"], a["units"], a["cash"]) for a in x["adds"]]) for x in self.todo()["proposals"]]
        self.assertEqual(got, [("ITC", "2025-01-06", [("ITCHOTELS", 2, True)]), ("HINDUNILVR", "2025-12-05", [("KWIL", 100, False)])])
        r = self.good("accept_action", self.todo()["proposals"][1])
        self.assertEqual([x["symbol"] for x in r["state"]["actions"]["proposals"]], ["ITC"])  # and NSE's own line is gone too
        self.assertTrue(any("KWIL: no price" in x["text"] and "demerger" in x["text"] for x in r["state"]["checks"]))
        self.good("set_price", {"symbol": "KWIL", "price": "30", "date": "2026-12-01"})
        self.good("set_price", {"symbol": "HINDUNILVR", "price": "2400", "date": "2026-12-01"})
        h = next(x for x in self.view()["holdings"] if x["id"] == "IBKR:HINDUNILVR")
        self.assertEqual([(x["symbol"], x["units"]) for x in h["parts"]], [("HINDUNILVR", 107), ("KWIL", 100)])
        self.assertEqual((h["value"], h["invested"]), (107 * 2400 + 100 * 30, 216100))
        # undo brings the offer back
        row = r["state"]["actions"]["recorded"][0]
        self.assertEqual(self.call("drop_adjustment", {**row, "date": "2001-01-01"})[0], 400)
        r = self.good("drop_adjustment", row)
        self.assertEqual((len(r["state"]["actions"]["proposals"]), r["state"]["actions"]["recorded"]), (2, []))

    def test_demerger_by_hand(self):
        self.shares(("HINDUNILVR", "2020-01-10", 100, 2000), ("OLDCO", "2020-01-10", 30, 100))
        self.ca("OLDCO", "Scheme Of Arrangement", "10-Jun-2022")
        self.nse("HINDUNILVR", "KWIL", "OLDCO")
        self.assertEqual({x["symbol"] for x in self.todo()["ask"] if x["why"]}, {"OLDCO"})
        q = {"portfolio": "SHARES", "symbol": "KWLI", "date": "2025-12-29", "units": "100", "group_with": "HINDUNILVR", "note": ""}
        r = self.good("add_adjustment", q)  # misspelt: asks first
        self.assertIn("KWLI", r["ask"])
        self.assertEqual(self.todo()["recorded"], [])
        self.assertEqual(self.call("add_adjustment", {**q, "symbol": "KWIL", "group_with": "HUL"})[0], 400)
        r = self.good("add_adjustment", {**q, "symbol": "KWIL"})
        self.assertEqual([x["symbol"] for x in r["state"]["actions"]["proposals"]], ["OLDCO"])
        self.good("add_adjustment", {**q, "symbol": "NEWCO", "group_with": "OLDCO", "date": "2022-06-10", "units": "15", "sure": True})
        self.assertEqual(self.todo()["proposals"], [])

    def test_new_symbol(self):
        self.shares(("TATAMOTORS", "2021-01-11", 50, 200), ("TMPV", "2025-11-03", -10, 400))
        self.good("set_price", {"symbol": "TMPV", "price": "350", "date": "2026-12-01"})
        self.good("set_goal", {"name": "Car", "target": "1000000", "year": "2035", "items": ["SHARES|IBKR:TATAMOTORS"]})
        self.assertTrue(any("More was sold" in x["text"] for x in self.call("state")[1]["checks"]))
        a, b = self.todo()["proposals"]
        self.assertEqual((a["kind"], a["adds"][0]["symbol"], a["adds"][0]["units"], b["kind"]), ("demerger", "TMCV", 50, "renamed"))
        r = self.good("accept_action", b)
        self.assertFalse(any("More was sold" in x["text"] for x in r["state"]["checks"]))
        self.assertEqual([(x["symbol"], x["adds"][0]["symbol"]) for x in r["state"]["actions"]["proposals"]], [("TMPV", "TMCV")])
        r = self.good("accept_action", r["state"]["actions"]["proposals"][0])
        v = self.view()
        self.assertEqual([(h["id"], h["value"], h["invested"], h["withdrawn"]) for h in v["holdings"]], [("IBKR:TMPV", 14000, 10000, 4000)])
        self.assertEqual(v["goals"]["list"][0]["value"], 14000)
        name = next(x for x in r["state"]["actions"]["recorded"] if not x["portfolio"])
        r = self.good("drop_adjustment", name)
        self.assertTrue(any("More was sold" in x["text"] for x in r["state"]["checks"]))
        # and the other way round: the demerger is recorded already, the new symbol comes after it
        self.good("set_price", {"symbol": "TMCV", "price": "400", "date": "2026-12-01"})
        self.good("accept_action", r["state"]["actions"]["proposals"][0])
        h, = self.view()["holdings"]
        self.assertEqual((h["id"], h["value"], [(x["symbol"], x["units"]) for x in h["parts"]]), ("IBKR:TMPV", 34000, [("TMPV", 40), ("TMCV", 50)]))

    def answer(self, *changes, **more):
        return "Here is what I found.\n```json\n" + json.dumps({"samemoney": 1, "changes": list(changes), **more}, indent=1) + "\n```\nShall I look up more?"

    def test_ask_an_ai(self):
        self.shares(("OLDCO", "2020-01-10", 25, 1000), ("BIGCO", "2020-01-10", 10, 500), ("BIGCO", "2024-01-10", 5, 700), ("GONECO", "2019-01-10", 40, 50))
        self.ca("OLDCO", "Demerger", "10-Jun-2022")
        self.nse("BIGCO", "OLDCO", "NEWCO")
        ask = {x["symbol"]: x["why"] for x in self.todo()["ask"]}
        self.assertTrue(ask["OLDCO"] and ask["GONECO"] and not ask["BIGCO"])
        text = self.good("ai_question", {"symbols": ["OLDCO", "GONECO"]})["text"]
        self.assertIn('NSE lists "Demerger" with ex-date 10 Jun 2022', text)
        for private in ("SHARES", "Ravi", "25,", "1000", "2020", "BIGCO"):
            self.assertNotIn(private, text.split("Answer with one JSON")[0])
        self.assertIn("That is the question", self.call("ai_check", {"text": text})[1]["error"])
        self.assertEqual(self.call("ai_check", {"text": "I could not find anything."})[0], 400)
        dem = {"symbol": "OLDCO", "kind": "demerger", "date": "2022-06-14", "new": 1, "old": 10, "new_symbol": "newco", "source": "https://example.com/a"}
        mer = {"symbol": "GONECO", "kind": "merger", "date": "2023-07-13", "new": "42", "old": 25, "new_symbol": "BIGCO", "source": "javascript:alert(1)"}
        a = self.good("ai_check", {"text": self.answer(
            dem, mer, {**dem, "new_symbol": "NEWCP"}, {"symbol": "BIGCO", "kind": "bonus", "date": "2018-05-05", "new": 1, "old": 1},
            {"symbol": "NEVERHAD", "kind": "split", "date": "2021-05-05", "new": 5, "old": 1}, {"symbol": "OLDCO", "kind": "demerger", "date": "soon"},
            unsure=[{"symbol": "BIGCO", "why": "two dates"}]).replace('"samemoney"', "\u201csamemoney\u201d")})
        self.assertEqual([x["state"] for x in a["results"]], ["ready", "warn", "warn", "none", "none"])
        self.assertEqual((a["results"][0]["date"], a["results"][1]["change"]["source"], len(a["wrong"]), len(a["unsure"])), ("2022-06-10", "", 1, 1))
        self.assertIn("25 OLDCO stay, and 2 NEWCO are added", a["results"][0]["text"])
        self.assertEqual(self.todo()["recorded"], [])  # checking stores nothing
        self.good("ai_accept", {"change": a["results"][0]["change"], "portfolio": "SHARES"})
        self.assertEqual(self.call("ai_accept", {"change": a["results"][0]["change"], "portfolio": "SHARES"})[0], 400)  # not twice
        r = self.good("ai_accept", {"change": a["results"][1]["change"], "portfolio": "SHARES"})
        self.assertEqual(r["state"]["actions"]["proposals"], [])
        self.good("set_price", {"symbol": "BIGCO", "price": "100", "date": "2026-12-01"})
        h = next(x for x in self.view()["holdings"] if "BIGCO" in x["id"])
        self.assertEqual((h["units"], h["value"], h["invested"]), (82, 8200, 10500))  # 15 + 40 x 42/25 = 82 whole shares; both costs together
        r = self.good("drop_adjustment", next(x for x in r["state"]["actions"]["recorded"] if x["symbol"] == "GONECO"))
        self.assertEqual([x["symbol"] for x in r["state"]["actions"]["recorded"]], ["NEWCO"])  # both halves of the merger went

    def test_ai_against_what_is_known(self):
        self.shares(("HINDUNILVR", "2020-01-10", 100, 2000), ("BONUSCO", "2020-01-10", 10, 100), ("ZEDCO", "2020-01-10", 10, 100))
        self.ca("BONUSCO", "Bonus 1:1", "10-Jun-2022")
        self.nse("HINDUNILVR", "KWIL", "BONUSCO", "ETERNALCO")
        hul = {"symbol": "HINDUNILVR", "kind": "demerger", "date": "2025-12-29", "new": 1, "old": 1, "new_symbol": "KWIL", "source": "https://example.com/a"}
        bon = {"symbol": "BONUSCO", "kind": "bonus", "date": "2022-06-10", "new": 1, "old": 1, "source": "https://example.com/b"}
        a = self.good("ai_check", {"text": self.answer(
            hul, {**hul, "new": 2}, bon, {**bon, "new": 2}, {**bon, "date": "2023-06-10"}, {**bon, "date": "2099-01-01"},
            {"symbol": "ZEDCO", "kind": "renamed", "date": "2025-04-09", "new_symbol": "ETERNALCO", "source": "https://example.com/c"})})["results"]
        self.assertEqual([x["state"] for x in a], ["ready", "bad", "ready", "bad", "warn", "ready"])
        self.assertEqual(a[0]["date"], "2025-12-05")
        for x in (a[0], a[2], a[5]):
            r = self.good("ai_accept", {"change": x["change"], "portfolio": "SHARES"})
        self.assertEqual(r["state"]["actions"]["proposals"], [])
        self.assertEqual({h["id"]: h["units"] for h in self.view()["holdings"]}, {"IBKR:HINDUNILVR": 200, "IBKR:BONUSCO": 20, "IBKR:ETERNALCO": 10})
        self.assertEqual(self.call("ai_accept", {"change": {**hul, "new": 2}, "portfolio": "SHARES"})[0], 400)

    # ---- by hand ----
    def test_typed_in(self):
        t = {"holds": "shares", "side": "buy", "code": "itc", "date": "2022-01-10", "qty": "100", "price": "220", "fees": "25",
             "portfolio": "SHARES", "person": "Ravi Example"}
        self.good("add_manual", t)
        self.good("set_price", {"symbol": "ITC", "price": "400", "date": "2025-12-23"})
        h = self.view()["holdings"][0]
        self.assertEqual((h["value"], h["invested"]), (40000, 22025))
        self.good("add_other", {"name": "PPF", "value": "5,00,000", "basket": "3", "cls": "Debt", "as_of": "2025-12-01", "person": "Asha Example"})
        self.assertEqual(self.view("person:Asha Example")["other_value"], 500000)
        self.assertEqual(self.view()["persons"], {"Asha Example": 500000, "Ravi Example": 40000})
        v = self.view()
        self.assertEqual((v["value"], v["other_value"]), (40000, 500000))
        r = self.good("add_manual", {**t, "side": "sell", "qty": "150", "date": "2023-01-10"})
        self.assertTrue(any("More was sold" in x["text"] for x in r["state"]["checks"]))
        sell = next(x for x in r["state"]["manual"] if x["side"] == "sell")
        r = self.good("drop_manual", {"portfolio": "SHARES", "i": sell["i"], "date": sell["date"]})
        self.assertFalse(any("More was sold" in x["text"] for x in r["state"]["checks"]))
        self.assertEqual(self.call("add_manual", {**t, "holds": "funds", "code": "ABC"})[0], 400)

    def test_name_class_and_basket(self):
        self.add_cas()
        h = next(x for x in self.view()["holdings"] if "Corporate Bond" in x["name"])
        self.good("set_fund", {"id": h["key"], "name": "My bonds", "cls": "Debt", "basket": "2"})
        h = next(x for x in self.view()["holdings"] if x["id"] == h["id"])
        self.assertEqual((h["name"], h["cls"], h["basket"]), ("My bonds", "Debt", "2"))
        self.assertAlmostEqual(self.view()["baskets"]["2"], h["value"], delta=1)
        self.assertEqual(self.call("set_fund", {"id": h["key"], "name": "", "cls": "Lottery", "basket": ""})[0], 400)

    def test_remove_portfolio(self):
        self.add_cas()
        self.add_trades(ZERODHA)
        before = self.view("person:Asha Example")["value"]
        r = self.good("remove_portfolio", {"portfolio": "RAVI"})
        self.good("remove_portfolio", {"portfolio": "SHARES"})
        self.assertAlmostEqual(self.view()["value"], before, delta=0.01)
        self.assertFalse([f for f in self.dir.iterdir() if f.name.startswith(("RAVI", "SHARES"))])
        with zipfile.ZipFile(r["saved"]) as z:
            self.assertIn("RAVI_transactions.csv", z.namelist())
        self.assertEqual(self.call("remove_portfolio", {"portfolio": "../ASHA"})[0], 400)
        self.good("remove_portfolio", {"portfolio": "ASHA"})
        self.assertEqual(self.good("state")["portfolios"], [])

    def test_everything_sold(self):
        self.add_trades("symbol,isin,trade_date,segment,trade_type,quantity,price,trade_id\n"
                        "ITC,INE154A01025,2021-03-01,EQ,buy,10,200,1\nITC,INE154A01025,2023-03-01,EQ,sell,10,300,2\n")
        v = self.view()
        self.assertEqual((v["value"], v["gain"], self.good("state")["checks"]), (0, 1000, []))
        self.good("workbook", raw=True)

    def test_goals(self):
        self.add_cas()
        self.good("add_other", {"name": "PPF", "value": "500000", "basket": "3", "cls": "Debt", "as_of": "2025-12-01", "person": "Asha Example"})
        items = {x["name"]: x for x in self.view()["goals"]["items"]}
        flexi, ppf = next(x for n, x in items.items() if "Flexi" in n), items["PPF"]
        year = dt.date.today().year + 10
        self.good("set_goal", {"name": " Retire ment ", "target": "₹3,00,00,000", "year": str(year), "items": [flexi["id"], ppf["id"]]})
        g = self.view()["goals"]["list"][0]
        self.assertEqual((g["name"], g["target"], g["year"], g["count"]), ("Retire ment", 30000000, year, 2))
        self.assertAlmostEqual(g["value"], flexi["value"] + 500000, delta=0.1)
        self.assertAlmostEqual(g["worth"], flexi["value"], delta=0.1)  # a typed-in value has no cash flows, so it is not in the XIRR
        years = (dt.date(year, 12, 31) - dt.date.today()).days / 365.25
        self.assertAlmostEqual(g["value"] * (1 + g["need"]) ** years, 30000000, delta=1)
        fund = next(h for h in self.view()["holdings"] if "Flexi" in h["name"])
        self.assertAlmostEqual(g["xirr"], fund["xirr"], places=6)
        # one goal per holding: ticking it elsewhere moves it
        self.good("set_goal", {"name": "House", "items": [flexi["id"]]})
        self.assertEqual([(x["name"], x["count"], x["need"]) for x in self.view()["goals"]["list"]][1], ("House", 1, None))
        self.assertEqual(self.view()["goals"]["list"][0]["count"], 1)
        ravi = self.view("person:Ravi Example")["goals"]
        self.assertEqual([g["mine"] for g in ravi["list"]], [False, False])
        self.assertAlmostEqual(ravi["list"][1]["value"], flexi["value"], delta=0.1)
        for bad in ({"name": ""}, {"name": "house"}, {"name": "X", "target": "lots"}, {"name": "X", "target": "-5"}, {"name": "X", "year": "1999"},
                    {"name": "X", "year": "soon"}, {"name": "X", "items": ["ASHA|nothing"]}, {"name": "X", "id": "gone"}):
            with self.subTest(bad=bad):
                self.assertEqual(self.call("set_goal", bad)[0], 400)
        self.assertEqual(len(self.view()["goals"]["list"]), 2)
        self.good("remove_portfolio", {"portfolio": "ASHA"})
        self.assertEqual([x["count"] for x in self.view()["goals"]["list"]], [1, 0])
        self.good("drop_goal", {"id": g["id"]})
        self.assertEqual([x["name"] for x in self.view()["goals"]["list"]], ["House"])
        self.assertFalse(any(x["goal"] for x in self.view()["goals"]["items"]))

    # ---- pictures ----
    def test_pictures(self):
        self.add_trades(ZERODHA)
        png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
        self.assertEqual(self.good("state")["art"], {})
        self.good("set_art", {"id": "all", "kind": "art", "n": 3})
        r = self.good("set_art", {"id": "person:Ravi Example", "kind": "own", "data": png})
        self.assertEqual(r["state"]["art"], {"all": {"kind": "art", "n": 3}, "person:Ravi Example": {"kind": "own", "data": png}})
        svg = "data:image/svg+xml;base64,PHN2ZyBvbmxvYWQ9ImFsZXJ0KDEpIi8+"
        for bad in (svg, png.replace("image/png", "image/jpeg"), "https://example.com/x.png", png + '" onerror="x', "", None,
                    "data:image/png;base64," + "iVBORw0KGgoA" + "A" * 600000):
            with self.subTest(bad=str(bad)[:40]):
                self.assertEqual(self.call("set_art", {"id": "all", "kind": "own", "data": bad})[0], 400)
        self.assertEqual(self.call("set_art", {"id": "person:Nobody", "kind": "none"})[0], 400)
        self.assertEqual(self.call("set_art", {"id": "all", "kind": "gif"})[0], 400)
        r = self.good("move_person", {"portfolio": "SHARES", "person": "Ravi E."})  # renamed: the picture goes along
        self.assertEqual(r["state"]["art"]["person:Ravi E."]["data"], png)
        self.assertNotIn("person:Ravi Example", r["state"]["art"])
        self.good("set_art", {"id": "all", "kind": "none"})
        self.assertEqual(self.good("state")["art"]["all"], {"kind": "none"})

    # ---- separate sets ----
    def test_separate_set(self):
        self.add_cas()
        self.good("upload", invented.tri_csv("NIFTY 50", 1), "a.csv")
        usual, files = self.view(), {f: f.read_bytes() for f in self.dir.glob("*.csv")}
        i = self.good("new_set", {"name": " My  Check ", "copy": True})["set"]
        own = {"X-Set": i}
        s = self.good("state", headers=own)
        folder = Path(s["data_dir"])
        self.assertEqual((s["set_name"], s["portfolios"], folder.parent, folder.name),
                         ("My Check", [], self.dir.resolve().parent if s["data_dir"].startswith(str(self.dir.resolve())) else self.dir.parent,
                          self.dir.name + "-my-check"))
        self.assertTrue(list((folder / "benchmark").rglob("*.csv")))
        # what is imported in one never reaches the other, also when both are used in turn
        r = self.good("upload", ZERODHA.encode(), "t.csv", headers=own)
        self.assertEqual(self.call("import_trades", {"token": r["token"]})[0], 400)
        self.good("import_trades", {k: r[k] for k in ("token", "header", "cols", "order", "holds", "broker")} | {"portfolio": "SHARES", "person": "X"},
                  headers=own)
        self.assertEqual([p["name"] for p in self.good("state")["portfolios"]], ["ASHA", "RAVI"])
        self.assertEqual([p["name"] for p in self.good("state", headers=own)["portfolios"]], ["SHARES"])
        self.assertEqual(self.view(), usual)
        self.assertEqual({f: f.read_bytes() for f in self.dir.glob("*.csv")}, files)
        self.assertNotEqual(self.good("workbook", raw=True), self.good("workbook?set=" + i, raw=True))
        # names, unknown sets, and a second one with the same name later
        self.assertEqual(self.call("new_set", {"name": "my check"})[0], 400)
        self.assertEqual(self.call("new_set", {"name": " "})[0], 400)
        self.assertEqual(self.call("state", headers={"X-Set": "../x"})[0], 404)
        self.good("forget_set", {"id": i})
        self.assertTrue((folder / "SHARES_transactions.csv").exists())
        self.assertEqual(self.call("state", headers=own)[0], 404)
        self.assertEqual(self.call("add_other", {"name": "X", "value": "1", "basket": "1", "as_of": "2025-01-01"}, headers=own)[0], 400)
        j = self.good("new_set", {"name": "My Check", "copy": False})["set"]
        s = self.good("state", headers={"X-Set": j})
        self.assertEqual((Path(s["data_dir"]).name, s["portfolios"]), (self.dir.name + "-my-check-2", []))
        self.assertFalse((Path(s["data_dir"]) / "benchmark").exists())
        # the list survives a restart, and a deleted folder is explained
        self.stop()
        self.start()
        self.assertEqual([x["name"] for x in self.good("state")["sets"]], ["My Check"])
        shutil.rmtree(s["data_dir"])
        code, e = self.call("state", headers={"X-Set": j})
        self.assertEqual(code, 404)
        self.assertIn("no longer there", e["error"])

    # ---- without a window, as from the Windows Start menu ----
    def start_hidden(self, idle):
        self.stop()
        self.proc = subprocess.Popen([PYTHON, "-m", "samemoney", "--data-dir", str(self.dir), "--no-open", "--port", str(self.port),
                                      "--hidden", str(idle)], cwd=ROOT, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)
        for _ in range(100):
            try:
                return self.good("state")
            except OSError:
                time.sleep(0.2)
        self.fail("the program did not start")

    def test_hidden_quit(self):
        self.assertFalse(self.good("state")["hidden"])
        self.assertEqual(self.call("quit", {})[0], 404)
        self.assertTrue(self.start_hidden(300)["hidden"])
        second = subprocess.run([PYTHON, "-m", "samemoney", "--data-dir", str(self.dir), "--no-open", "--port", str(self.port), "--hidden"],
                                cwd=ROOT, timeout=60)
        self.assertEqual(second.returncode, 0)  # found the first one, and did not start a second on the same data
        self.assertEqual(self.call("quit", {}, headers={"X-MF": "0"})[0], 403)
        self.good("quit", {})
        self.assertEqual(self.proc.wait(20), 0)
        self.assertEqual(self.proc.stdout.read(), b"")
        self.assertNotIn(self.key, (self.dir / "app_errors.log").read_text(encoding="utf-8"))

    def test_takes_over_from_an_older_version(self):
        """After an update the old one may still run without a window: the new one must not just open its page."""
        self.stop()
        asked = []

        class Old(http.server.BaseHTTPRequestHandler):
            hidden = True

            def reply(self, out):
                body = json.dumps(out).encode()
                self.send_response(200)
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def do_GET(h):
                h.reply({"version": "0.0.1", "data_dir": str(self.dir), "hidden": h.hidden})

            def do_POST(h):
                asked.append((h.path, h.headers["X-MF"], self.key in h.headers["Cookie"]))
                h.reply({"closed": True})
                threading.Thread(target=lambda: (h.server.shutdown(), h.server.server_close())).start()

            def log_message(self, *a):
                pass

        class Exclusive(http.server.HTTPServer):
            allow_reuse_address = os.name != "nt"

        for _ in range(120):  # Windows may take a while to give the port back
            try:
                old = Exclusive(("127.0.0.1", self.port), Old)
                break
            except OSError:
                time.sleep(0.5)
        threading.Thread(target=old.serve_forever, daemon=True).start()
        Old.hidden = False  # one in a window is not closed behind its owner's back
        r = subprocess.run([PYTHON, "-m", "samemoney", "--data-dir", str(self.dir), "--no-open", "--port", str(self.port)], cwd=ROOT, timeout=60,
                           capture_output=True, text=True)
        self.assertIn("0.0.1 is still running in a window", r.stderr)
        self.assertEqual(asked, [])
        Old.hidden = True
        self.start()
        self.assertEqual(asked, [("/api/quit", "1", True)])
        self.assertNotEqual(self.good("state")["version"], "0.0.1")

    def test_hidden_stops_after_its_tab_is_closed(self):
        self.start_hidden(3)
        tab = urllib.request.urlopen(urllib.request.Request(self.url + "/api/open", headers={"Cookie": f"samemoney_{self.port}={self.key}"}), timeout=30)
        time.sleep(7)
        self.assertIsNone(self.proc.poll(), "it stopped although its tab was open")
        tab.close()
        self.assertEqual(self.proc.wait(40), 0)

    # ---- the rest ----
    def test_only_you_can_open_it(self):
        self.assertEqual(self.call("state", cookie=False)[0], 401)
        self.assertEqual(self.call("state", headers={"Host": "evil.example"})[0], 403)
        self.assertEqual(self.call("state", headers={"Host": "laptop.example.ts.net"})[0], 200)
        self.assertEqual(self.call("refresh", {}, headers={"Origin": "https://evil.example"})[0], 403)
        self.assertEqual(self.call("refresh", {}, headers={"X-MF": "0"})[0], 403)
        self.assertEqual(self.call("__init__", {})[0], 404)

    def test_two_copies_in_one_browser(self):
        """Browsers send the cookies of every port on this computer to each of them."""
        with urllib.request.build_opener(NoRedirect).open(f"{self.url}/?key={self.key}") as r:
            self.assertTrue(r.headers["Set-Cookie"].startswith(f"samemoney_{self.port}={self.key};"))
        mine, other = f"samemoney_{self.port}={self.key}", "samemoney_1=another-copy; mfkey=an-older-one"
        self.assertEqual(self.call("state", headers={"Cookie": f"{other}; {mine}"})[0], 200)
        self.assertEqual(self.call("state", headers={"Cookie": other})[0], 401)
        self.assertEqual(self.call("state", headers={"Cookie": f"samemoney_1={self.key}"})[0], 401)
        self.assertEqual(self.call("state", headers={"Cookie": f"mfkey={self.key}"})[0], 200)  # a page opened with 0.4.0 or older

    def test_about(self):
        """Help names the version in use and links to the releases; nothing looks for updates."""
        version = self.call("state")[1]["version"]
        self.assertIn(f"## {version}\n", (ROOT / "CHANGELOG.md").read_text(encoding="utf-8"))
        self.assertTrue((ROOT / "docs" / "releases" / f"{version}.md").exists())
        page = (ROOT / "samemoney" / "index.html").read_text(encoding="utf-8")
        self.assertIn("REPO+'/releases'", page)
        self.assertNotIn("api.github.com", page + (ROOT / "samemoney" / "app.py").read_text(encoding="utf-8"))

    def test_manual(self):
        page = self.good("manual")["html"]
        self.assertIn("No tax work", page)
        self.assertIn("<table", page)
        self.assertNotRegex(re.sub(r"<(pre|code)>.*?</\1>", "", page, flags=re.S), r"\*\*|`|\]\(|<script")

    def test_junk(self):
        for name, data in (("x.csv", b""), ("x.csv", b"hello"), ("x.pdf", b"%PDF-1.4 junk"), ("x.xlsx", b"PK junk"), ("a.png", bytes(range(256)))):
            with self.subTest(name=name, data=data[:9]):
                code, r = self.call("upload", data, name)
                if code == 200 and r["kind"] == "cas":
                    code, r = self.call("open_cas", {"token": r["token"], "password": ""})
                self.assertIn(code, (200, 400))
                self.assertNotIn("Traceback", str(r))

    def test_restart_and_command_line(self):
        self.add_cas()
        self.add_trades(ZERODHA)
        before, key = self.view(), self.key
        self.stop()
        out = subprocess.run([PYTHON, "-m", "samemoney.engine", "--data-dir", str(self.dir), "update", "--offline"],
                             cwd=ROOT, capture_output=True, text=True, encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
        self.assertEqual(out.returncode, 0, out.stderr)
        self.start()
        after = self.view()
        for v in (before, after):
            v.pop("history")  # the command line adds today's point; an offline rebuild on the page does not
        self.assertEqual((self.key, after), (key, before))


if __name__ == "__main__":
    unittest.main()
