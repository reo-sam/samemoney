# SameMoney manual

SameMoney puts your Indian mutual funds and shares on one page: what they are worth, what you put in, your return, and what the same money would have made in the Nifty 50 or Nifty 500. It reads the statements you already get, and runs only on your own computer.

## What it does not do

- **No tax work.** It does not work out capital gains, tax harvesting, set-off, indexation, grandfathering or Schedule 112A, and it does not prepare anything for a tax return. This is deliberate and not on the way. The gains shown here are returns, not taxable gains, so don't use them in a return. For tax, use the capital gains statement from CAMS, KFintech or your broker, or a tool made for it such as [Chavanni](https://github.com/shantanugoel/chavanni).
- **No advice.** It never tells you what to buy or sell.
- **Rupees only.** It knows Indian mutual funds and shares listed at NSE. It has no prices from other exchanges and converts no currency.
- **No NPS, EPF or foreign shares.** You can add their value by hand, under "FD, PPF, gold or anything else".
- **No futures and options.** They are left out of broker files.
- **No connection to your accounts.** It never asks for a broker, bank or email login.

## Start

**Windows, the easy way:** download the `.msi` file from the project's [Releases page](https://github.com/reo-sam/samemoney/releases) and double-click it. It needs nothing else and no administrator, and installs for you alone. Windows may warn that the publisher is unknown, because the file is not signed: choose More info, then Run anyway. Then open SameMoney from the Start menu: only your browser opens. To stop it, press **Quit** on the page, or close the tab and it stops by itself after five minutes. A work computer may still forbid installers.

**Any system, from the source:** you need [uv](https://docs.astral.sh/uv/getting-started/installation/), a free tool that fetches Python and the two libraries used here.

- **Windows:** double-click `start-windows.bat`.
- **Mac:** double-click `start-mac.command`. If macOS refuses, open System Settings, Privacy & Security, scroll down and choose Open Anyway.
- **Linux:** run `./start-linux.sh`.

Your browser opens. Started this way there is also a small window: keep it open while you use the page; closing it stops the app. To look around with invented data first, add `--demo`, for example `start-windows.bat --demo`.

## Add your data

Everything goes in under **Add data**. Drop files there, several at once; the app works out what each one is.

### Mutual funds: the CAS

A CAS (Consolidated Account Statement) lists every mutual fund transaction under one email address.

1. On [CAMS Online](https://www.camsonline.com/Investors/Statements/Consolidated-Account-Statement), ask for the **Detailed** statement. A summary has no transactions and can't be used.
2. Choose a start date before your first investment, and include folios with a zero balance.
3. Choose a password. The statement arrives by email as a PDF.
4. Drop the PDF in and type the password. It is used once and not saved.

The import stops if the transactions don't add up to the units printed on the statement. If one statement holds folios of several PANs, each PAN becomes its own portfolio. A newer CAS replaces the older one, so always ask for the full period.

NSDL and CDSL statements can't be used: they list holdings without their purchase history.

### Shares: any broker

Download the tradebook, order history or trade report from your broker, as CSV or Excel, for every year since you opened the account.

- **Zerodha, Groww and Upstox** layouts are recognised.
- **Any other broker:** choose once which column is the date, the quantity and so on, then press "Read again with these".
- **A file that still isn't read right:** convert it to the format SameMoney uses. "Shares: a new broker" on Add data shows that format, gives you an empty file to fill in, and has instructions you can copy into an LLM that converts the file for you. See also [CSV_FORMAT.md](https://github.com/reo-sam/samemoney/blob/main/docs/CSV_FORMAT.md).
- **Interactive Brokers (India):** drop in Activity Statement CSVs for all years together. Trades in other currencies are left out, and Checks says so.

Before anything is stored you see the number of trades, the totals, and every row left out with the reason. Compare the totals with your broker's own report. Overlapping files are fine: trades already there are skipped.

If an LLM converted the file, that comparison matters most: LLMs lose rows in long files. Delete your name, PAN and client ID before you give a file to one.

Shares from an IPO, a gift or a transfer from another broker are in no tradebook. Type in a buy for each, at the price you paid.

If the file has no charges column, brokerage and taxes on trades are not counted and your return reads slightly high.

### Splits, bonuses and dividends

Broker files don't contain these. Open **Actions**: it lists each share and the dates you still need from NSE, with a link. On NSE's page choose the symbol and dates, press Download (.csv), and drop the files into Add data.

- **Dividends** are worked out by themselves: rupees per share times the shares you held before the ex-date, before TDS.
- **Splits and bonuses** are shown for you to confirm. Check the number against your demat statement, then press "Record it".
- **Demergers of the best-known companies** are offered in the same way, such as KWIL for HINDUNILVR, JIOFIN for RELIANCE or ITCHOTELS for ITC. The app has a checked list of them with a source for each, and needs no NSE file for it. Fractions of a share are left out, because they are paid in cash.
- **Anything else**, such as a merger, a smaller demerger or a new symbol: ask your AI, as described below, or enter it by hand.

The new shares are shown together with the ones they came from, so what you paid and what you gained stay in one place. Shares from a demerger have no price until they are listed, usually one to three months later. Until then they count as zero, and Checks says so.

**Recorded changes** at the bottom of Actions lists everything recorded, with an Undo button.

### Ask your AI about a demerger, a merger or a new symbol

Any AI that can search the web will do. SameMoney does not connect to one; you copy and paste.

1. On **Actions**, tick the shares. Those the app can't settle by itself are ticked already.
2. Press **Copy the question** and paste it into your AI. It holds the company names and NSE's own dates, but no quantities, amounts, portfolios or people.
3. Copy the AI's whole reply into the box and press **Check the answer**. Nothing is stored yet.
4. Read each result, open its source, and press **Record it** if it is right.

An AI can be wrong and sound certain. So the app works out the number of shares itself, and compares the answer with your books, NSE's files, NSE's latest price list and its own list. It refuses what contradicts NSE's file or its own list, and warns about what it could not confirm. A ratio that nothing contradicts can still be wrong: your demat statement has the last word.

The form of question and answer is described in [AI_FORMAT.md](https://github.com/reo-sam/samemoney/blob/main/docs/AI_FORMAT.md), for anyone who wants to use it elsewhere.

### The comparison: an index fund, or the Nifty itself

SameMoney compares you with a real index fund first, because that takes no work: UTI Nifty 50 Index Fund, direct plan. Its past prices come along the first time you press **Refresh prices**, or when you press the button on the Overview.

**Why a fund, and why this one?**

- You could really have bought it. The Nifty 50 is only a number; the fund holds its 50 shares, and what it earned is after its costs.
- Its direct plan started on 1 January 2013, which covers most people's investments.
- NSE does not let others pass on its index data, so the app can't come with the Nifty itself. The daily price of a fund is public.

Its costs, roughly a quarter of a percent a year, leave it slightly behind the Nifty 50, so beating the fund is a little easier than beating the Nifty 50. It is a yardstick, not advice to buy it, and SameMoney has nothing to do with UTI. To do without it, open "Why this fund?" on the Overview and press **Stop using this fund**.

**To compare with the Nifty 50 or 500 itself** you need NSE's own files, for instance because you invested before 2013, or hold mid and small companies, for which the Nifty 500 is the fairer yardstick.

1. Open [niftyindices.com, Historical Data](https://niftyindices.com/reports/historical-data).
2. Choose the **Total Returns Index** report. The plain index leaves out dividends, which would flatter you, so it is refused.
3. Pick the index and download one CSV for each year since your first investment. The site gives about a year at a time.
4. Drop all the files in together, in any order. Any index on that site works, and each is kept apart.

On the Overview, "Compare with the Nifty 50 or 500 itself" lists the years you need and ticks the ones already in. Once an index is complete, the page opens with it. After that, add the latest piece now and then.

### By hand

- **A trade:** share or fund, with date, quantity, price and charges.
- **FD, PPF, gold or anything else:** its value today. Save it again under the same name to update it.
- **A price,** under Actions, for a share that has no NSE closing price, such as one listed only on BSE.

## Starting from scratch, separately

To check an import against what you already have, you don't need to delete anything. At the bottom of **Add data**, under "Start from scratch, separately", give a name such as Check and press **Start an empty set**.

- A separate set has a folder of its own, beside your usual one. Nothing you do in it changes your usual data.
- A blue frame at the top of every screen says which separate set you are in, with a link back.
- To compare, open the other one **in a new tab** and put the two side by side. Each tab stays with its own set.
- SameMoney always starts with your usual data. The separate sets are on the list under Add data.
- "Take off the list" deletes nothing. The folder stays where it was, and you can delete it yourself. To start again, just make another empty set.

Refresh prices in both on the same day before you compare values. Agreement shows that the import went well, not that the figures are right: check the units against your CAS and your demat statement as well.

## More than one person

Every portfolio belongs to a person. Give the same person name to a CAS and a broker file and they are added together. With two or more people, buttons at the top switch between each person and everyone. Change the name under Add data, "What is in".

## The screens

- **Overview:** the total, the comparison with the index, and the charts:
  value over time (point at it, or tap, to see how far ahead or behind you were that month);
  what it is made of, as a ring by asset class, holding, person, goal or basket (tap a slice for its share);
  your goals; each holding against the index; where the gain came from; and money in and out by financial year.
- **Holdings:** units, price, gain and XIRR for each. You can set a short name, asset class and basket, and download everything as an Excel workbook.
- **Add data:** files, typed-in entries, and what is already in. Any broker file can be removed again.
- **Actions:** what to download from NSE, what to confirm, and what to ask your AI.
- **Checks:** old statements, missing prices, and shares where more was sold than bought.

**Theme**, at the top, changes the colours: Light, Paper, Dark, Midnight, Lotus, or Automatic, which follows your computer. Each browser remembers its own choice.

"Hide amounts" blanks every rupee figure, for when someone is looking over your shoulder.

### Pictures

Each person, and everyone together, has a picture beside the total. The app draws it from the name, so it is always the same for the same name. Press the picture to change it:

- **Another design** draws a new one.
- **Use my own picture** takes a file from your computer, such as PNG or JPEG. It is shown whole, not cropped. The app keeps only a small copy, without the hidden details a photo can carry, such as where it was taken.
- **Remove** leaves only the figures. "Add a picture" brings it back.

Nothing is fetched from the internet for this. The drawn designs are free for you to use and share. If you publish a screenshot with a picture of your own in it, make sure you may share that picture.

### Goals

A goal is what some of your money is for, such as retirement or a house. On the Overview, press **Add a goal**, give it a name, and tick the holdings that belong to it.

- A goal can have many holdings, but each holding belongs to one goal. Ticking a holding that is in another goal moves it.
- The same fund held by two people counts as two holdings, so each can serve a different goal.
- The target and the year are optional. Think of the target in the money of that year: prices will be higher by then.
- With a target and a year, you see how fast the goal must grow to get there **if you add nothing more**. This is arithmetic from today's value to the end of that year, not a forecast, and not advice.
- The XIRR of a goal, and the index beside it, cover the funds and shares in it. FDs and other things typed in by hand count in its value only.

Goals always count everyone's holdings, also while you look at one person. They are not in the Excel workbook. The ring on the Overview can also be split by goal.

### Baskets

A basket is a simple way to sort money by when you need it: 1 for cash-like, 2 for short-term debt, 3 for long-term. Funds are placed by their AMFI category the first time you refresh prices. Ignore baskets if you don't think that way; the asset class view is always there.

### Value over time

Without past NAVs, this has one point for each day you refreshed prices. "Fetch past NAVs" fills in the earlier years for mutual funds. Shares are left out of that chart, and the page says so, because there is no past price to use.

## How the figures are worked out

- **XIRR** is your yearly return, allowing for when each rupee went in and came out. It is shown only after a year; over shorter periods it swings wildly.
- **Gain** is today's value, plus what you took out and dividends, minus what you put in.
- **Costs:** stamp duty and broker charges count as money you paid. STT on fund redemptions is already taken out of the amount on the CAS.
- **Against the index:** every rupee you put in or took out goes in or out of the index on the same day. The index has no costs, so matching it exactly means beating an index fund by that fund's fee.
- **Index-adjusted multiple:** above 1.00 you beat the index, below it you trailed. It still works when large withdrawals make the other figures hard to read.
- **Equity only:** the comparison starts with the equity you hold today, because debt and cash trail an equity index in a rising market by design.

## Your data

Everything is stored on your computer as plain CSV and JSON files, in `samemoney-data` in your home folder. On Windows that is `C:\Users\<you>\samemoney-data`. The exact folder is shown at the bottom of Add data. Set the environment variable `MF_DATA_DIR` or use `--data-dir` to put it elsewhere. Updating or uninstalling the app never touches it, so to erase everything, delete that folder yourself. **These files are not encrypted.** They hold your transactions and folio numbers, so keep them out of shared folders and git, and use your computer's own disk encryption. Only the last four characters of a PAN are kept.

What goes online, and when:

| When | Where | What that site learns |
|---|---|---|
| Refresh prices | AMFI and NSE | Nothing about your funds, whose prices come as one file. NSE is also asked about corporate actions for each share you hold, by symbol |
| Refresh prices, while you compare with the index fund | mfapi.in | Nothing about your money: everyone asks for the same fund |
| Fetch past NAVs | mfapi.in | The codes of your funds, never amounts |

Nothing else goes online, and there is no tracking.

Your CSV and JSON files are copied to `app_backups` before the first change each day, for the last 30 days of changes. A portfolio you remove is zipped there first. To move to another computer, copy the whole data folder.

## On your phone

The page fits a phone, but it runs on a computer. If both are on your own [Tailscale](https://tailscale.com) network:

1. On the computer, start the app with its Tailscale name: `./start-linux.sh --no-open --allow-host mylaptop.tailnet-name.ts.net`
2. Run `tailscale serve --bg 8770`
3. Open the "Other device" link from the app's window once on the phone.

Use `tailscale serve`, never `tailscale funnel`, which would put the page on the public internet. The link carries the key to the page: treat it like a password.

## Questions people ask

**Can it fetch my Interactive Brokers holdings from London, New York or anywhere abroad?**
No. SameMoney never connects to a broker, has prices only from AMFI and NSE, and works in rupees only. From an IBKR statement it reads the trades in rupees and leaves the others out. A statement without any rupee trades is refused.

**How do I count shares abroad in my total?**
Work out what they are worth today in rupees, and add that under "FD, PPF, gold or anything else" on Add data. Save it again under the same name to update it. It counts in the total, the pictures and your goals, but has no return of its own, because the app doesn't know when you bought.

**Is everything in ₹?**
Yes: what you put in, what it is worth, and every return. Indian mutual funds that invest abroad are bought in rupees, so they work like any other fund.

**Does it update my holdings by itself?**
No. **Refresh prices** brings new prices, not new trades. For those, import a newer CAS or tradebook; what is there already is skipped.

**What about shares listed only on BSE?**
They can be imported, but have no NSE price. Set one by hand under Actions.

**How do I know whether there is a newer version?**
The app doesn't look by itself, because it goes online only when you ask it to. **Help** shows the version you have, with a link to the [Releases page](https://github.com/reo-sam/samemoney/releases). The highest number there is the newest. On Windows, install the new `.msi` over the old one. A SameMoney that is still running is closed for you. If you started from the source, download it again into a new folder. Your data is kept apart from the program and stays as it is.

## When something looks wrong

- **After an update Help still shows the old version,** or the installer asks Abort, Retry, Ignore: the old one was still running, which happens with 0.7.3 and older. Close its page in the browser, wait five minutes or press **Quit** first, and install again.
- **A share's value halved or doubled:** a split, bonus or demerger isn't recorded. Look under Actions.
- **"Priced from the last trade":** NSE has no closing price under that symbol. The company may have a new symbol: ask your AI under Actions. Or set a price there by hand.
- **"More was sold than bought":** an earlier tradebook, a split or a bonus is missing, or the shares came from another broker.
- **The same fund appears twice in the total:** it is both in your CAS and in a broker's mutual fund file. Remove the broker file.
- **On Windows, nothing opens from the Start menu:** open `start with window.cmd` in `%LOCALAPPDATA%\Programs\SameMoney` to see the message. Errors are also written to `app_errors.log` in the data folder.
- **A price refresh fails:** AMFI or NSE didn't answer. The last known prices stay; try again later.

Please report problems on the project's GitHub page. Never attach a real CAS, tradebook or screenshot with your figures: describe the columns, or make up a few rows.

SameMoney is free software under the GNU GPL, version 3 or later, and comes with no warranty. It is not connected with CAMS, KFintech, AMFI, NSE or any broker. Check figures that matter against your own statements.
