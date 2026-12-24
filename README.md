# SameMoney

**The same money, on the same days, in the Nifty: did you do better?**

SameMoney puts your Indian mutual funds and shares on one page, from the statements you already get. It shows what they are worth, your XIRR, and what the same money would have made in the Nifty 50 or Nifty 500, for one person or a whole family. It runs on your own computer: no account, no login to your broker, no tracking.

This is a pre-release. Compare its figures with your own statements before relying on them.

<p>
  <img src="docs/screenshots/overview.png" width="560" alt="Overview: total, comparison with the index, value over time, what it is made of, and goals">
  <img src="docs/screenshots/phone.png" width="200" alt="On a phone: what the money is in, holding by holding">
</p>

*Every person, fund and figure in the pictures is invented.*

## What it does

- **CAS import:** the password-protected detailed PDF from CAMS/KFintech, checked against the statement's own closing units.
- **Any broker:** tradebooks as CSV or Excel. Zerodha, Groww, Upstox and Interactive Brokers (India) are recognised; for the rest you say once which column is which.
- **Splits, bonuses and dividends:** it lists which NSE files are missing and where to get them, then works out the rest for you to confirm.
- **Against the index:** your real cash flows, put on the same days into a Nifty 50 index fund, with nothing to download. If you add the files, also into the Nifty 50, the Nifty 500 or any other NSE index itself.
- **Several PANs:** a view for each person and a total.
- **Goals:** say what your holdings are for, such as retirement or a house, and see how far along each goal is.
- **By hand:** trades, FDs, PPF, gold, prices.
- **An Excel workbook** with every transaction and the cash flows behind every XIRR.

**It does no tax work**: no capital gains, no tax harvesting, no Schedule 112A, and none is planned. If you need that, look at [Chavanni](https://github.com/shantanugoel/chavanni).

**It works in rupees only**, with Indian mutual funds and shares listed at NSE. Shares abroad, such as an Interactive Brokers account in London, can be added only as a value typed in by hand.

## Start

**Windows:** download the `.msi` from [Releases](https://github.com/reo-sam/samemoney/releases) and double-click it. It needs no administrator and nothing else installed. It is not signed, so Windows may warn about an unknown publisher.

**From the source, on any system:**

1. Install [uv](https://docs.astral.sh/uv/getting-started/installation/). It fetches Python and the libraries.
2. Download this repository (**Code → Download ZIP**) and unzip it.
3. Windows: double-click `start-windows.bat`. Mac: `start-mac.command`. Linux: `./start-linux.sh`.

Add `--demo` to look around with invented data. The [manual](docs/MANUAL.md) explains every screen, and is in the app under **Help**. There is also a [command line](docs/COMMAND_LINE.md).

## Your data

It stays on your computer, in `samemoney-data` in your home folder, as plain CSV and JSON files that are **not encrypted**. Prices come from AMFI and NSE, and the index fund's NAVs, and past NAVs of your own funds if you ask for them, from mfapi.in. The manual lists what each site learns.

## For developers

| File | What it is |
| --- | --- |
| `samemoney/sources.py` | Reads the CAS, AMFI, NSE, IBKR and index files |
| `samemoney/engine.py` | Holdings, cash flows, XIRR, benchmark, Excel workbook, command line |
| `samemoney/app.py`, `index.html` | The local web server and its one page |
| `samemoney/demo.py` | The invented portfolio |

```sh
uv run python -m unittest discover -s tests -v   # builds its own invented CAS; needs no network
uv run python -m samemoney.engine --self-test
```

To support another broker's layout, add its column headings to `SYN` in `app.py`, with a test. Please never post a real statement in an issue.

Thanks to [casparser](https://github.com/codereverser/casparser), which reads the CAS, and to [Chavanni](https://github.com/shantanugoel/chavanni), whose MIT-licensed broker recipes gave the Groww and Upstox column headings.

Licence: [GPL-3.0-or-later](LICENSE). No warranty, and not investment or tax advice. Not connected with CAMS, KFintech, AMFI, NSE or any broker.
