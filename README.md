# Quote Builder (Lite) for Google Sheets

A free Apps Script menu for Google Sheets. Type who the quote is for and what you are quoting, click **Quote > Build quote**, and get a clean, print-ready quote with line amounts, subtotal, tax and total.

![Quote Builder result: a quote with four lines, subtotal 840.00, tax (8%) 67.20 and total 907.20](quote-builder.png)

- One file of plain Apps Script. Nothing to install from outside your sheet.
- Works only on the spreadsheet you add it to. It makes no web requests and sends your data nowhere.
- MIT licensed. Use it, change it, share it.

## Install (about 2 minutes)

1. Open the Google Sheet you want to use. Click **Extensions > Apps Script**.
2. Delete what is in `Code.gs`, paste in [`Code.gs`](Code.gs) from this repository, and click **Save**.
3. Recommended: limit the script to this one spreadsheet.
   - In Apps Script, open **Project Settings** (the gear icon) and tick **Show "appsscript.json" manifest file in editor**.
   - Go back to the **Editor**, open `appsscript.json`, replace its contents with [`appsscript.json`](appsscript.json), and click **Save**.
4. Reload the spreadsheet. A **Quote** menu appears in the menu bar.
5. Click **Quote > Set up sheets (with sample data)**. The first time, Google asks you to allow the script. With step 3 done, the only permission is to see and edit the spreadsheet the script is in.
6. Click **Quote > Build quote**.

## The Quote Info sheet

Two columns: a label in column A and its value in column B. Rows can be in any order.

| Label | Example | What it is |
|---|---|---|
| From | Bright Studio | your business name |
| To | Sample Bakery | your client |
| Quote no. | Q-001 | any text you like |
| Date | *(blank)* | leave it blank to use today's date |
| Tax rate % | 8 | a number from 0 to 100, for example 8.25. A cell formatted as `8%` also works. Blank means no tax. |
| Notes | Prices are in USD. 50% deposit to start. | optional, printed under the totals |

## The Quote Lines sheet

Row 1 must have these headers, in this order:

| Item | Description | Qty | Unit price |
|---|---|---|---|
| Logo design | 3 concepts, 2 rounds of changes | 1 | 450 |
| Extra changes | Per hour | 1.5 | 60 |

- **Amount** = *Qty* × *Unit price*, rounded to cents.
- **Description** is optional.
- A negative *Unit price* works as a discount line.
- Empty rows are ignored. A row without an Item, Qty or Unit price, or with text where a number should be, is skipped, and the message after each run tells you its row number.

## What you get

The **Quote** sheet is rewritten each time you build the quote:

- the title, From, To, Quote no. and Date
- one line per item: item, description, qty, unit price, amount
- subtotal, tax (with the rate shown, for example `Tax (8%)`) and total
- your notes, if any
- gridlines hidden, so it prints cleanly. To save a PDF, use **File > Download > PDF**.

## Limits

- No price list. You type each line's unit price yourself.
- No automatic quote numbers and no log of past quotes. The Quote sheet is replaced on every run, so save a PDF of each quote you send.
- No PDF button. Use **File > Download > PDF**.
- One tax rate, applied to the whole subtotal.
- No valid-until date.
- Amounts are plain numbers with two decimals and no currency sign. Say the currency in your notes.

## Want those limits gone?

**Quote Generator** is the full template from Repeatless:

- your own price list: pick an item from a dropdown and its description, unit and price fill in
- **Save quote + PDF** gives each quote a number (for example `Q-20261203-001`) and records it in a Quote Log
- saving a number that is already in the log asks whether to replace that quote or use a new number
- a **Download PDF** link for a one-page PDF on Letter or A4 paper
- a valid-until date from the number of days you set
- a money format setting for $, £, € and other currencies with two decimals

It is a paid template ($12, one-time payment): **[Get Quote Generator](https://buy.polar.sh/polar_cl_lTNNUk5LetCv6yr2ThF8NzzhV2spVRd2Kxgge3Y5E12)**. Checkout and tax are handled by Polar.

## Check it yourself

In Apps Script, choose `selfCheck` in the function list and click **Run**. It tests the amount, skipped-row and tax logic on made-up rows without touching your sheets, and logs `selfCheck ok`.

## How this was made

The code and this page were written with AI assistance. Before release, each menu action was run in a real Google Sheet: setting up the sample data, building the quote (result shown in the image above), running setup again on sheets that already have data, text in the Qty column, a wrong header row, text in Tax rate %, a tax rate formatted as `8%`, a typed date and blank notes.

## License

[MIT](LICENSE). Not affiliated with or endorsed by Google. Google Sheets is a trademark of Google LLC.
