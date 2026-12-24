# The trade file SameMoney uses

For a broker whose file SameMoney can't read as it is. Try the original first: Zerodha, Groww and Upstox files are recognised, and for most others you only say once which column is which.

```csv
date,symbol,isin,name,side,quantity,price,charges,trade_id
2024-03-25,TCS,INE467B01029,Tata Consultancy Services,buy,3,3900.50,12.40,T1001
2024-08-14,TCS,INE467B01029,Tata Consultancy Services,sell,1,4200,9.15,T1002
```

| Column | Needed | What goes in |
|---|---|---|
| `date` | yes | trade date as `YYYY-MM-DD` |
| `symbol` | this or `isin` | NSE symbol, without endings such as -EQ |
| `isin` | this or `symbol` | the ISIN; for a mutual fund always the ISIN |
| `name` | no | name of the company or fund |
| `side` | yes | `buy` or `sell` |
| `quantity` | yes | a plain number, no commas |
| `price` | yes | in rupees, for one share, before charges |
| `charges` | no | brokerage and all taxes on this trade, added up |
| `trade_id` | no | the broker's trade number; it keeps two equal trades on one day apart |

- One row for each executed trade. No totals, cancelled orders, futures or options, and no trades in other currencies.
- Shares from an IPO, a gift or a transfer from another broker are in no tradebook. Add a buy for each, at the price you paid.
- Shares and mutual funds go into separate files.
- A broker's file that has a `currency` column may keep it: rows that aren't in INR are left out.

## With an LLM

On **Add data**, open "Shares: a new broker, or a file that isn't read right" and press **Copy the instructions**. Paste them into your LLM and attach a copy of the broker's file from which you deleted your name, PAN, client ID and address. The trades themselves do go to that company; convert by hand if you don't want that.

LLMs do lose or change rows in long files. SameMoney shows the number of trades and the totals before anything is imported: compare them with the **broker's own report**, not with what the LLM says.

## By hand

1. On the same screen, press **Download an empty file**, and open it beside the broker's file in Excel, LibreOffice or Google Sheets.
2. Copy the broker's columns under the matching headings, one at a time.
3. If charges come in several columns, add them up into one.
4. Save as CSV and drop it on Add data.
