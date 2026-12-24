# Command line

Everything the page shows can also be done without it. These commands use the same data folder as the page.

```
uv run python -m samemoney.engine import "CAS.pdf" --portfolio ME
uv run python -m samemoney.engine import-ibkr "path/to/ibkr_csvs" --portfolio IBKR
uv run python -m samemoney.engine update
uv run python -m samemoney.engine update --offline
uv run python -m samemoney.engine run
```

- `import` asks for the PDF password. It refuses a CAS whose transactions don't add up to its closing units.
- `update` fetches AMFI and NSE prices and writes `MF_Portfolio_YYYY-MM-DD.xlsx`.
- `run` files whatever is in the data folder's `inbox`, imports it, updates, and prints a checklist.
- Put `--data-dir FOLDER` before the command to use another data folder.

Tradebooks of other brokers are imported on the page only.

## Interactive Brokers (India) stocks

Export **Activity Statement** CSVs from IBKR for every year since the account opened (any number
of files; overlapping periods are fine), put them in one folder, and import them all together:

```
uv run python -m samemoney.engine import-ibkr "C:\path\to\ibkr_csvs" --portfolio IBKR
```

What happens:

- Holdings are rebuilt from trades and transfers, and cash from trades, fees, deposits and
  withdrawals. The import prints both, so you can check them against your broker or NSDL statement.
- Shares transferred in from another broker count as money invested at their market value on the
  transfer date. Returns before the transfer aren't measured.
- Cash at the broker is tracked as its own position. The portfolio XIRR therefore uses only money
  in and out of the account; per-stock XIRR uses each stock's own buys, sells and fees.
- Stock prices come from NSE's daily bhavcopy (closing prices). If a stock gets no price, fix its
  NSE symbol in `equity_map.csv`, or put a price in `prices.csv`.

Two things the export doesn't contain, which you add by hand in the data folder:

- `<P>_history.csv` (optional): if you have the contract notes for shares you later transferred in,
  list the original purchases as `date,symbol,units,amount,note` (amount = net paid, including
  charges). They replace the transfer's market value, so XIRR runs from when you actually
  bought. This only happens if they, plus any split or bonus adjustments dated before the
  transfer, add up exactly to the shares transferred; otherwise the market value is kept.
- `<P>_adjustments.csv`: splits, bonuses and demergers, as `date,symbol,units,group_with,note`.
  Example: `2025-10-14,EXAMPLE,900,,1:10 split (100 -> 1,000)`. For a demerged company, set `group_with` to the
  parent's symbol so the two share one XIRR.
- `symbol_changes.csv`: shares that got a new NSE symbol, as `old,new,date,note`. Everything under the old symbol is read as the new one.

Dividends are added automatically. Indian companies pay them straight to your bank, so the
broker never sees them. Each `update` fetches NSE's corporate actions for your stocks and works out
rupees per share × shares held before each ex-date. The result is listed in `<P>_dividends_auto.csv`,
gross of TDS. NSE usually refuses scripted requests, so in practice: on nseindia.com go to
Corporate Filings → Corporate Actions, search each stock, Download (.csv), and save the file as NSE
names it (`CF-CA-equities-<SYMBOL>-<date>.csv`, or `...-<from>-to-<to>.csv` for a date range) in
the data folder or a `corporate_actions` sub-folder. Older downloads can stay; duplicates are
ignored. Each run names every stock and period you held that no file covers yet. A row in `<P>_dividends.csv` (`date,symbol,amount,note`) replaces
the automatic one for the same symbol and ex-date.

Options and futures trades are left out: the cash they used is treated as money moved out of the
account.

## Paired funds (rebalancing with new money)

If you hold two strategies you want to keep equal, and rebalance only by directing new money,
describe them in `sleeves.csv` in the data folder:

```
sleeve,side,portfolio,isin,start_date,note
CORE,Fund A,ME,INF000000001,2025-12-01,
CORE,Fund B,ME,INF000000002,2025-12-01,
```

A side can hold more than one fund. Only units bought on or after `start_date` count. Redemptions
are taken oldest-first, so they use up older units first. The `Pair ...` sheet shows each side's
current value, invested amount and XIRR, which side is lower, and the gap. Type the amount you're
about to invest into it, and it shows how to split it: the lower side first, then anything left
over equally.

## A second index

The workbook compares with the index whose files lie directly in `benchmark`. The page keeps any other index in a folder of its own inside it, so that two are never mixed.

## How XIRR is computed

Cash flows from your point of view: purchases negative, redemptions positive, today's value as the
final inflow. Checked against a real CAMS CAS:

- The CAS purchase amount is net of stamp duty, so stamp duty is counted as an extra outflow.
- The redemption amount is already net of STT, so STT is not counted again.
- Switches between funds count for each fund, but net out at portfolio level.
- A segregated portfolio (side pocket) shares its parent fund's XIRR.

XIRR over less than a year is annualised and swings a lot; don't read much into it.

Not modelled: income tax, exit loads beyond what the CAS amount already shows, NPS, EPF.
