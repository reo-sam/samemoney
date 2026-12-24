# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 reo-sam
"""Invented prices, index levels and a password-protected PDF laid out like a detailed CAS. Nothing here is real."""
import csv
import datetime as dt
import io
import random
from decimal import ROUND_HALF_UP
from decimal import Decimal as D

from reportlab.lib import pdfencrypt
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

PASSWORD = "Invented-1"
START, END = dt.date(2019, 1, 1), dt.date(2025, 12, 31)
CAL = [START + dt.timedelta(days=i) for i in range((END - START).days + 1) if (START + dt.timedelta(days=i)).weekday() < 5]
# code, name, ISIN, fund house, registrar, holder, PAN, first instalment, monthly amount, extras
FUNDS = [
    ("PPINV", "Invented Flexi Cap Fund - Direct Plan Growth", "INF000X01019", "PPFAS Mutual Fund", "CAMS", "Asha Example",
     "AAAPA1111A", (2019, 1), 10000, [(dt.date(2020, 3, 25), 200000)]),
    ("108INV", "Invented Nifty Index Fund - Direct Growth Plan", "INF000X01027", "UTI Mutual Fund", "KFINTECH", "Asha Example",
     "AAAPA1111A", (2020, 6), 10000, []),
    ("HINV", "Invented Mid Cap Fund - Direct Plan - Growth Option", "INF000X01035", "HDFC Mutual Fund", "CAMS", "Ravi Example",
     "BBBPB2222B", (2019, 1), 5000, [(dt.date(2025, 9, 15), -200000)]),
    ("PINV", "Invented Corporate Bond Fund - Direct Plan - Growth", "INF000X01043", "ICICI Prudential Mutual Fund", "CAMS",
     "Ravi Example", "BBBPB2222B", (2021, 1), 8000, [(dt.date(2024, 8, 12), -150000)]),
]


def walk(seed, level, drift, vol):
    rnd, out = random.Random(seed), {}
    for d in CAL:
        level *= 1 + drift / 260 + rnd.gauss(0, vol)
        out[d] = level
    return out


def tri_csv(name, seed, start=START, end=END, column="Total Returns Index", named=True):
    f = io.StringIO()
    w = csv.writer(f, quoting=csv.QUOTE_ALL)
    w.writerow((["Index Name"] if named else []) + ["Date", column])
    for d, x in sorted(walk(seed, 15000, 0.12, 0.01).items(), reverse=True):
        if start <= d <= end:
            w.writerow(([name] if named else []) + [f"{d:%d %b %Y}", f"{x:,.2f}"])
    return f.getvalue().encode()


def cas():
    """(pdf bytes, cash flows [(date, rupees)] per PAN from the investor's side, closing value per PAN, transaction rows)"""
    flows, value, count, book = {}, {}, 0, []
    q3 = D("0.001")
    for n, (*head, pan, first, monthly, extra) in enumerate(FUNDS):
        navs = {d: D(str(x)).quantize(D("0.0001")) for d, x in walk(100 + n, 40 + 10 * n, 0.12 if n < 3 else 0.07, 0.009 if n < 3 else 0.001).items()}
        ev, (y, m) = list(extra), first
        while dt.date(y, m, 10) <= END:
            ev.append((next(d for d in CAL if d >= dt.date(y, m, 10)), monthly))
            y, m = (y, m + 1) if m < 12 else (y + 1, 1)
        rows, bal = [], D(0)
        for d, a in sorted(ev):
            nav, a = navs[d], D(a)
            flows.setdefault(pan, []).append((d, float(-a)))
            if a > 0:
                duty = (a * D("0.00005")).quantize(D("0.01")) if d >= dt.date(2020, 7, 1) else D(0)
                u = ((a - duty) / nav).quantize(q3, ROUND_HALF_UP)
                bal += u
                rows.append((d, "Purchase - Systematic - BSE" if a == monthly else "Purchase - Lumpsum", a - duty, u, nav, bal))
                if duty:
                    rows.append((d, "*** Stamp Duty ***", duty, None, None, None))
            else:
                u = (-a / nav).quantize(q3, ROUND_HALF_UP)
                bal -= u
                rows.append((d, "Redemption - ELECTRONIC PAYMENT", a, -u, nav, bal))
        value[pan] = value.get(pan, 0) + float((bal * navs[END]).quantize(D("0.01")))
        count += len(rows)
        book.append((*head, pan, rows, bal, navs[END]))
    return draw(book), flows, value, count


def draw(book):
    out, y, height = io.BytesIO(), 0, A4[1]
    cv = canvas.Canvas(out, pagesize=A4, encrypt=pdfencrypt.StandardEncryption(PASSWORD, strength=128))

    def num(x, p):
        s = f"{abs(x):,.{p}f}"
        return f"({s})" if x < 0 else s

    def page(first=False):
        nonlocal y
        if not first:
            cv.showPage()
        cv.setFont("Helvetica", 6)
        cv.drawString(30, 20, "CAMSCASWS-00000000 Version:V3.4 Live-0")
        cv.setFont("Helvetica", 8)
        y = height - 50

    def columns():
        nonlocal y
        cv.setFont("Helvetica-Bold", 8)
        cv.drawString(30, y, "Date")
        cv.drawString(95, y, "Transaction")
        for x, t in ((360, "Amount"), (425, "Units"), (485, "Price"), (550, "Unit")):
            cv.drawRightString(x, y, t)
        y -= 8
        for x, t in ((360, "(INR)"), (485, "(INR)"), (550, "Balance")):
            cv.drawRightString(x, y, t)
        y -= 14
        cv.setFont("Helvetica", 8)

    def line(x, text, gap=12):
        nonlocal y
        cv.drawString(x, y, text)
        y -= gap

    page(True)
    line(200, "Consolidated Account Statement", 14)
    line(230, f"{START:%d-%b-%Y} To {END:%d-%b-%Y}", 24)
    for t in ("Email Id: asha@example.com", "Asha Example", "1 Sample Street", "Mumbai - 400001", "Mobile: +910000000000"):
        line(30, t, 11)
    y -= 16
    for k, (code, name, isin, amc, rta, holder, pan, rows, bal, nav) in enumerate(book):
        if k:
            page()
        line(30, amc, 14)
        cv.drawString(300, y, f"PAN: {pan} KYC: OK PAN: OK")
        line(30, f"Folio No: 1000{k}77 / 0")
        line(30, holder)
        line(30, f"{code}-{name} - ISIN: {isin} Registrar : {rta}")
        line(400, "Opening Unit Balance: 0.000", 26)
        columns()
        for d, what, amount, units, price, balance in rows:
            if y < 60:
                page()
                columns()
            cv.drawString(30, y, f"{d:%d-%b-%Y}")
            cv.drawString(95, y, what)
            cv.drawRightString(360, y, num(amount, 2))
            if units is not None:
                cv.drawRightString(425, y, num(units, 3))
                cv.drawRightString(485, y, num(price, 4))
                cv.drawRightString(550, y, num(balance, 3))
            y -= 11.5
        y -= 6
        if y < 60:
            page()
        cv.drawString(30, y, f"Closing Unit Balance: {num(bal, 3)} NAV on {END:%d-%b-%Y}: INR {num(nav, 4)}")
        cv.drawString(340, y, f"Valuation on {END:%d-%b-%Y}: INR {num(bal * nav, 2)}")
    cv.save()
    return out.getvalue()
