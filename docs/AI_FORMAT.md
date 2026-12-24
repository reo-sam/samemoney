# Changes to shares, as an AI can answer them

SameMoney asks for the facts of a demerger, merger, new symbol, bonus or split in a fixed form, so that any AI can answer and any program can read it. The app's **Copy the question** button writes the whole question. This page describes the answer, version 1.

```json
{"samemoney": 1,
 "changes": [
  {"symbol": "HINDUNILVR", "kind": "demerger", "date": "2025-12-05", "new": 1, "old": 1,
   "new_symbol": "KWIL", "new_name": "Kwality Wall's (India) Ltd", "source": "https://www.hul.co.in/files/faqs-for-the-scheme-of-arrangement-amongst-hul-kwil-and-their-respective-shareholders.pdf"}
 ],
 "unsure": [{"symbol": "ABC", "why": "two sources give different ratios"}]}
```

| Field | Meaning |
|---|---|
| `symbol` | NSE symbol of the share that was held |
| `kind` | `demerger`, `merger`, `renamed`, `bonus` or `split` |
| `date` | ex-date at NSE, `YYYY-MM-DD`: the first day on which a buyer no longer got the benefit. For `renamed`, the first day of the new symbol |
| `new`, `old` | the ratio, see below |
| `new_symbol`, `new_name` | the other company; not for `bonus` and `split` |
| `source` | web page that states ratio and date |

| Kind | For every `old` shares held | Example |
|---|---|---|
| `demerger` | `new` shares of `new_symbol` are added, the old ones stay | ITC: 1 ITCHOTELS for 10, `new` 1, `old` 10 |
| `merger` | they are exchanged for `new` shares of `new_symbol` | 42 for 25: `new` 42, `old` 25 |
| `renamed` | nothing changes but the symbol | `new` 1, `old` 1 |
| `bonus` | `new` extra shares of the same company | bonus 1:2: `new` 1, `old` 2 |
| `split` | they become `new` shares | face value ₹10 to ₹2: `new` 5, `old` 1 |

A demerger into several companies has one entry for each. Dividends, rights issues and buybacks are left out. What the AI could not settle goes under `unsure`.

The answer never holds a number of shares owned. The reader works that out from its own books.

## What SameMoney checks before it records anything

- every field, and that the date is not in the future;
- that the share was held before the date, and that the change is not recorded yet;
- NSE's corporate-action files, if they are there: a bonus or split with another ratio is refused, and NSE's date replaces a date up to ten days off;
- its own list of demergers in [`changes.py`](../samemoney/changes.py): an answer that differs is refused;
- that the new symbol is in NSE's latest price file.

Text around the JSON is ignored, so a whole chat reply can be pasted.
