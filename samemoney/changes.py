# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 reo-sam
"""Changes to shares that no broker file contains: demergers, mergers, new symbols, splits, bonuses.

A change is a dict, the same whether it comes from the list below or from somebody's AI:
    symbol, kind, date (NSE's ex-date), new, old, new_symbol, new_name, source
What "new" and "old" mean for each kind is said in WORDS_FOR_AI. docs/AI_FORMAT.md describes the format."""
from __future__ import annotations

import datetime as dt
import json
import math
import re

KINDS = ("demerger", "merger", "renamed", "bonus", "split")


def _d(symbol, new_symbol, new_name, new, old, date, listed, source, also=()):
    return {"symbol": symbol, "kind": "demerger", "date": date, "new": new, "old": old, "new_symbol": new_symbol,
            "new_name": new_name, "listed": listed, "source": source, "also": tuple(also)}


# Demergers checked against a filing, an exchange circular or the business press. To add one: the date is the EX-DATE,
# `listed` the first day of trading ("" if not known), and the source a page that states ratio and date.
VEDL = "https://www.businesstoday.in/amp/markets/story/live-vedanta-demerger-listing-date-time-share-price-latest-new-demerged-companies-names-aluminium-metal-power-iron-and-steel-oil-gas-entities-536800-2026-06-15"
QUESS = "https://share.market/buzz/news/quess-corp-demerger"
KNOWN = [
    _d("HEG", "HEGRAPHITE", "HEG Ltd (formerly HEG Graphite)", 1, 1, "2026-09-07", "",
       "https://www.equitybulls.com/news/379734/heg-ltd-lists-bse-nse-leading-global-graphite"),
    _d("TRIVENI", "TRIVENIPT", "Triveni Power Transmission", 1, 3, "2026-07-22", "2026-10-12",
       "https://www.sahi.com/news/triveni-engineering-sets-july-22-record-date-for-1-3-power-transmission-demerger-3194-PE1_COR"),
    _d("GUJGASLTD", "GSPLTRANS", "GSPL Transmission", 1, 3, "2026-07-02", "2026-09-30",
       "https://www.bseindia.com/xml-data/corpfiling/AttachHis/dd66ccc9-32aa-4657-85b9-bd7c96c5aa7c.pdf"),
    _d("VEDL", "VAML", "Vedanta Aluminium Metal", 1, 1, "2026-04-30", "2026-06-15", VEDL),
    _d("VEDL", "VOGL", "Vedanta Oil and Gas", 1, 1, "2026-04-30", "2026-06-15", VEDL),
    _d("VEDL", "VEDPOWER", "Vedanta Power", 1, 1, "2026-04-30", "2026-06-15", VEDL),
    _d("VEDL", "VISL", "Vedanta Iron and Steel", 1, 1, "2026-04-30", "2026-06-15", VEDL),
    _d("HINDUNILVR", "KWIL", "Kwality Wall's (India)", 1, 1, "2025-12-05", "2026-02-16",
       "https://www.hul.co.in/files/faqs-for-the-scheme-of-arrangement-amongst-hul-kwil-and-their-respective-shareholders.pdf"),
    _d("SKFINDIA", "SKFINDUS", "SKF India (Industrial)", 1, 1, "2025-10-15", "2025-12-05",
       "https://nsearchives.nseindia.com/corporate/SKFINDIA25_02102025134944_NSE.pdf"),
    _d("TATAMOTORS", "TMCV", "Tata Motors (commercial vehicles)", 1, 1, "2025-10-14", "2025-11-12",
       "https://hdfcsky.com/news/tata-motors-demerger-finalised", also=("TMPV",)),
    _d("ABFRL", "ABLBL", "Aditya Birla Lifestyle Brands", 1, 1, "2025-05-22", "2025-06-23",
       "https://hdfcsky.com/news/aditya-birla-lifestyle-brands-slumps-7-20-percent-on-market-debut"),
    _d("RAYMOND", "RAYMONDREL", "Raymond Realty", 1, 1, "2025-05-14", "2025-07-01",
       "https://www.business-standard.com/markets/capital-market-news/raymond-just-got-lighter-share-price-adjusts-for-realty-demerger-125051400520_1.html"),
    _d("QUESS", "DIGITIDE", "Digitide Solutions", 1, 1, "2025-04-15", "2025-06-11", QUESS),
    _d("QUESS", "BLUSPRING", "Bluspring Enterprises", 1, 1, "2025-04-15", "2025-06-11", QUESS),
    _d("SIEMENS", "ENRIN", "Siemens Energy India", 1, 1, "2025-04-07", "2025-06-19",
       "https://www.business-standard.com/markets/capital-market-news/siemens-soars-on-ex-date-for-demerger-125040700442_1.html"),
    _d("ITC", "ITCHOTELS", "ITC Hotels", 1, 10, "2025-01-06", "2025-01-29",
       "https://www.business-standard.com/amp/markets/news/itc-down-1-ahead-of-ex-date-for-hotel-business-on-monday-january-6-125010300337_1.html"),
    _d("RAYMOND", "RAYMONDLSL", "Raymond Lifestyle", 4, 5, "2024-07-11", "2024-09-05",
       "https://www.business-standard.com/markets/news/raymond-stock-trades-ex-lifestyle-biz-gains-4-from-discovered-price-124071100328_1.html"),
    _d("SANOFI", "SANOFICONR", "Sanofi Consumer Healthcare India", 1, 1, "2024-06-13", "2024-09-13",
       "https://bseindia.com/xml-data/corpfiling/AttachHis/b651ca8a-7c44-4a7d-94c9-f489eff6ab7a.pdf"),
    _d("RELIANCE", "JIOFIN", "Jio Financial Services", 1, 1, "2023-07-20", "2023-08-21",
       "https://upstox.com/announcements/holdings/listing-details-for-jio-financial-services"),
    _d("NMDC", "NSLNISP", "NMDC Steel", 1, 1, "2022-10-27", "2023-02-20",
       "https://www.business-standard.com/amp/article/markets/nmdc-trades-ex-date-for-demerger-stock-surges-14-amid-heavy-volumes-122102700302_1.html"),
    _d("PEL", "PPLPHARMA", "Piramal Pharma", 4, 1, "2022-08-30", "2022-10-19",
       "https://archives.nseindia.com/content/circulars/FAOP53436.pdf"),
]
RENAMED = [{"symbol": "TATAMOTORS", "kind": "renamed", "date": "2025-10-24", "new": 1, "old": 1, "new_symbol": "TMPV",
            "new_name": "Tata Motors Passenger Vehicles", "source": "https://hdfcsky.com/news/tata-motors-demerger-finalised"}]

SYMBOL = re.compile(r"[A-Z0-9&\-]{1,20}")


def whole(x: float) -> float:
    """Fractions of a share are paid out in cash, so only whole shares count."""
    return float(math.floor(x + 1e-9))


def effect(c: dict, held: float) -> list[tuple[str, float, str]]:
    """[(symbol, shares added or taken away, grouped with)] for someone who held `held` before the ex-date."""
    r, s, n = c["new"] / c["old"], c["symbol"], c.get("new_symbol", "")
    if c["kind"] == "demerger":
        return [(n, whole(held * r), s)]
    if c["kind"] == "merger":
        return [(s, -held, ""), (n, whole(held * r), s)]
    if c["kind"] == "bonus":
        return [(s, whole(held * r), "")]
    if c["kind"] == "split":
        return [(s, round(held * r - held, 6), "")]
    return []


def words(c: dict) -> str:
    n, o, s, t = f"{c['new']:g}", f"{c['old']:g}", c["symbol"], c.get("new_symbol", "")
    every = "every share" if c["old"] == 1 else f"every {o} shares"
    return {"demerger": f"{n} {t} for {every} of {s}", "merger": f"{every} of {s} became {n} {t}",
            "renamed": f"{s} is now {t}", "bonus": f"bonus {n}:{o}", "split": f"{every} became {n}"}[c["kind"]]


# ---------------------------------------------------------------------------- the question ----
WORDS_FOR_AI = """Answer with one JSON block in exactly this form, and nothing after it:

```json
{"samemoney": 1,
 "changes": [
  {"symbol": "EXAMPLE", "kind": "demerger", "date": "2025-01-31", "new": 1, "old": 10,
   "new_symbol": "EXAMPLENEW", "new_name": "Example New Ltd", "source": "https://..."}
 ],
 "unsure": [{"symbol": "EXAMPLE", "why": "what you could not settle"}]}
```

"kind" is one of these five. "new" and "old" are numbers of shares:
- "demerger": for every "old" shares of "symbol" the holder also received "new" shares of "new_symbol", and kept the old ones. One entry for each new company.
- "merger": every "old" shares of "symbol" were exchanged for "new" shares of "new_symbol".
- "renamed": the same share under a new NSE symbol, "new" 1 and "old" 1.
- "bonus": for every "old" shares the holder received "new" extra shares of the same company. A 1:2 bonus is "new" 1, "old" 2.
- "split": every "old" shares became "new" shares. Face value Rs 10 to Rs 2 is "new" 5, "old" 1.

Rules:
- "date" is the ex-date at NSE as YYYY-MM-DD: the first day on which a buyer no longer got the benefit. For "renamed" it is the first day of the new symbol.
- Symbols are NSE trading symbols, exactly as NSE writes them. Leave out "new_symbol" and "new_name" for a bonus or a split.
- "source" is the web page where you found the ratio and the date.
- Leave out dividends, rights issues and buybacks.
- If you are not certain of the ratio, the date or the symbol, put the share under "unsure" and say why. Do not guess."""


def question(items: list[dict]) -> str:
    """The text to paste into any AI. items: symbol, name, seen [(date, NSE's words)]. Never quantities, amounts or names."""
    lines = []
    for x in items:
        who = x["symbol"] + (f" ({x['name']})" if x.get("name") and x["name"] != x["symbol"] else "")
        if x.get("seen"):
            lines += [f"- {who}: NSE lists \"{w}\" with ex-date {d}. What did a shareholder get for it?" for d, w in x["seen"]]
        else:
            lines.append(f"- {who}: every split, bonus, demerger, merger and change of NSE symbol since 1 January 2015.")
    return ("I keep records of shares listed at NSE in India, and I need the facts of some corporate actions. Look each one up "
            "on the web, and do not answer from memory alone. Prefer the company's own filing or an NSE or BSE circular.\n\n"
            "Shares, by NSE symbol:\n" + "\n".join(lines) + "\n\n" + WORDS_FOR_AI + "\n")


# ------------------------------------------------------------------------------ the answer ----
def clean(c: dict) -> dict:
    """One change with every field checked, or ValueError saying what is wrong with it."""
    if not isinstance(c, dict):
        raise ValueError("an entry is not in the agreed form")
    sym = lambda v: re.sub(r"^(NSE|BSE):|\.NS$", "", str(v or "").strip().upper())  # noqa: E731
    s, t, kind = sym(c.get("symbol")), sym(c.get("new_symbol")), str(c.get("kind") or "").strip().lower()
    kind = {"rename": "renamed", "symbol change": "renamed", "amalgamation": "merger"}.get(kind, kind)
    if not SYMBOL.fullmatch(s):
        raise ValueError(f"'{s[:30]}' is not an NSE symbol")
    if kind not in KINDS:
        raise ValueError(f"{s}: '{kind[:30]}' is not a kind this app knows")
    try:
        date = dt.date.fromisoformat(str(c.get("date") or "").strip()[:10])
    except ValueError:
        raise ValueError(f"{s}: the date '{str(c.get('date'))[:20]}' is not in the form 2025-01-31") from None
    if not dt.date(1994, 11, 3) <= date <= dt.date.today():
        raise ValueError(f"{s}: {date:%d %b %Y} is " + ("in the future" if date > dt.date.today() else "before NSE existed"))
    try:
        new, old = (float(str(c.get(k, 1 if kind == "renamed" else "")).replace(",", "")) for k in ("new", "old"))
    except ValueError:
        raise ValueError(f"{s}: the ratio is missing") from None
    if not (0 < new <= 10000 and 0 < old <= 10000):  # also refuses nan
        raise ValueError(f"{s}: the ratio {new:g} for {old:g} can't be right")
    if kind in ("demerger", "merger", "renamed"):
        if not SYMBOL.fullmatch(t) or t == s:
            raise ValueError(f"{s}: the new company's NSE symbol is missing")
    else:
        t = ""
    if kind == "renamed":
        new = old = 1.0
    if kind == "split" and new == old:
        raise ValueError(f"{s}: a split of 1 into 1 changes nothing")
    src = str(c.get("source") or "").strip()
    return {"symbol": s, "kind": kind, "date": date.isoformat(), "new": new, "old": old, "new_symbol": t,
            "new_name": re.sub(r"\s+", " ", str(c.get("new_name") or "")).strip()[:80] if t else "",
            "source": src[:300] if re.fullmatch(r"https?://[^\s\"'<>\\]+", src[:300]) else ""}


def read_answer(text: str) -> dict:
    """{changes, unsure, wrong} from whatever was pasted: the JSON may sit in the middle of a chat reply."""
    text = str(text or "")[:200_000].translate({0x201c: '"', 0x201d: '"', 0x201e: '"', 0xa0: " ", 0x200b: None, 0xfeff: None})
    if "Do not guess." in text and "I keep records of shares" in text and text.count('"samemoney"') < 2:
        raise ValueError("That is the question. Paste it into your AI, then paste the AI's answer here.")
    found, i, dec = None, 0, json.JSONDecoder()
    while (i := text.find("{", i)) >= 0:
        try:
            o, i = dec.raw_decode(text, i)
        except (ValueError, RecursionError):
            i += 1
            continue
        if isinstance(o, dict) and isinstance(o.get("changes"), list):
            found = o  # the last one counts: an AI may first repeat the form
    if found is None:
        raise ValueError("No answer in the agreed form was found. Copy the AI's whole reply, or ask it to "
                         "answer again with the JSON block only.")
    out = {"changes": [], "unsure": [], "wrong": []}
    for c in found["changes"][:200]:
        if isinstance(c, dict) and str(c.get("symbol")).upper() == "EXAMPLE":
            continue
        try:
            c = clean(c)
            if c not in out["changes"]:
                out["changes"].append(c)
        except ValueError as e:
            out["wrong"].append(str(e))
    for u in (found.get("unsure") if isinstance(found.get("unsure"), list) else [])[:50]:
        if isinstance(u, dict) and str(u.get("symbol")).upper() != "EXAMPLE":
            out["unsure"].append({"symbol": str(u.get("symbol") or "")[:20], "why": str(u.get("why") or "")[:300]})
    return out
