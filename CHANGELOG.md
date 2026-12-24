# Changelog

## 0.7.4

- Fixed: installing a new version on Windows while SameMoney was running asked "Abort, Retry, Ignore", or left the old version in place. The installer now closes it first.
- If an older version is still running, a newly started one takes over from it instead of opening its page.

## 0.7.3

- Help shows your version at the top, with links to newer versions, the project page and the place to report problems. The app itself still doesn't look for updates.

## 0.7.2

- Fixed: trades in pounds, dollars or any other currency were taken for rupees, in Interactive Brokers statements and in other brokers' files. They are now left out, and the app says so. If you imported such a statement before, Checks tells you.
- The screens say where rupees (₹) are meant, and the manual has a new part, "Questions people ask".

## 0.7.1

- 17 demergers of well-known companies are offered with one press, such as KWIL for HINDUNILVR. The app knows the ratio, the date and the source.
- Ask your AI: copy a question about a demerger, merger or new symbol into any AI, paste its answer back, and the app checks it before you record it. The form is described in docs/AI_FORMAT.md.
- For a new broker, Add data shows the CSV format SameMoney uses, with an empty file to fill in and instructions for an LLM that converts the broker's file. See docs/CSV_FORMAT.md.
- Fixed: a share without any price, such as one from a demerger that isn't listed yet, stopped the whole page from calculating.
- Fixed: a demerger entered by hand stayed under "To record".
- Fixed: a misspelt NSE symbol was accepted without a word. The app now asks first.
- Recorded changes can be undone on the Actions screen.
- Shares shown together after a demerger are listed one by one, each with its own price. Before, their numbers were added up.
- A fund's NAV is shown with four decimals, as on the statement.

## 0.7.0

- You are compared with a real index fund, UTI Nifty 50 Index Fund, without downloading anything. The page says why, and how to compare with the Nifty 50 or 500 itself, with a list of the yearly files that are still missing.

## 0.6.1

- A sixth theme, Lotus: lavender and lotus red on midnight navy.
- A picture for each person and for everyone together, drawn by the app from the name. Press it for another design, to use a picture of your own, or to remove it.

## 0.5.0

- Start from scratch without losing anything: a separate, empty set of data in its own folder, from the bottom of Add data. It can be open beside your usual data in another tab.

## 0.4.1

- Two copies with different data folders can be open in one browser. Before, opening the second locked the first one out.

## 0.4.0

- Goals: name what your money is for, tick the holdings in it, and see how far along it is and how fast it must grow.

## 0.3.1

- Themes: Light, Paper, Dark, Midnight, or Automatic.
- What it is made of is now a ring, by asset class, holding, person or basket. Point at a slice or tap it for its share.
- New chart: where the gain came from, holding by holding.
- On Windows, opening it from the Start menu shows no black window any more. The page has a Quit button, and the app stops by itself five minutes after its page is closed.
- Value over time shows how far ahead or behind the index you were on any date. The other charts are redrawn too.

## 0.1.0

First release: CAS import, tradebooks from any broker, typed-in entries, NSE corporate actions, comparison with Total Returns Indices, several PANs, charts, and an Excel workbook.
