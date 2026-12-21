# Supplier Quote Comparison

[![tests](https://github.com/mohamednabel91/supplier-quote-comparison/actions/workflows/tests.yml/badge.svg)](https://github.com/mohamednabel91/supplier-quote-comparison/actions/workflows/tests.yml)

A Python-based procurement tool designed to simplify supplier quotation analysis and support purchasing decisions.

The application calculates total landed cost based on:

- Unit Price
- Required Quantity
- Delivery Cost
- Lead Time

It ranks suppliers by a weighted score that balances price against delivery time, based on how urgent the request is. Quotes can be in different currencies and are compared in KWD. It also identifies the most economical offer, highlights the fastest delivery option, and calculates potential savings.

**Version 1.10.1** improves the desktop sidebar and About window. Step names now wrap without clipping, and About shows the updated developer logo and commercial comparison feature.

---

## Business Problem

Procurement professionals often receive multiple supplier quotations with different prices, delivery costs, and lead times.

Manual comparison can be time-consuming and may lead to calculation errors.

This tool automates the quotation evaluation process and helps buyers identify:

- The lowest-cost supplier
- The fastest supplier
- Potential savings opportunities
- Overall quotation rankings

---

## Features

✅ Desktop App with Light and Dark Themes

✅ Dynamic Supplier Entry

✅ Sample & Custom Quote Modes

✅ Excel Template Import

✅ Quotes in Any Currency, Compared in KWD

✅ Total Landed Cost Calculation

✅ Totals Exact to the Fils

✅ Optional Quote Validity and Lead-Time Checks

✅ Weighted Scoring (Normal / Urgent / Custom)

✅ Supplier Ranking by Score

✅ Fastest Lead Time Identification

✅ Cost Savings Analysis

✅ Input Validation & Error Handling

✅ Excel Report Export

✅ Commercial Comparison Matrix with Excel Export

✅ PDF Report for Approval

✅ Automatic Excel Report Opening

✅ Timestamped Report Generation

---

## Sidebar and About (v1.10.1)

- The sidebar step names adjust their height to fit the available width. Rates and Conditions stays readable when it wraps onto two lines.
- The About window shows the updated square MN logo at 40 x 40 pixels in both Light and Dark themes.
- The About feature list now includes recording commercial terms and exporting the comparison matrix.

---

## Commercial Comparison Matrix (v1.10.0)

When deciding between suppliers, a buyer may also need to consider payment terms, delivery terms (Incoterms), warranty and what is excluded from a quote. The desktop app lets you record these terms and review them together with the cost and ranking.

1. On the **Quotes** step, select an offer and click **Commercial terms…**. Enter the quote reference, payment terms, delivery terms (Incoterms), warranty, and any notes or exclusions. All five fields are optional and each can contain up to 32,767 characters.
2. Click **Save** to keep the terms with that quote. Two offers from the same supplier can have different terms. You can also add terms after importing quotes from the existing Excel template.
3. Set the rates and conditions and compare as usual. On the **Results** step, scroll down to **Commercial comparison**. The table includes all offers, including excluded ones, with their original row, unit price, currency, total cost in KWD, rank, status and commercial terms. Scroll across to see all columns, or hover over a cell to read the full value.
4. Click **Export Matrix** to save the table as a separate, fixed-value Excel workbook. The suggested filename is `commercial-matrix.xlsx`. The app asks for another name if the file already exists.

For example, load the sample quotes and enter `30 days` and `DAP` as the payment and delivery terms for Supplier A, and `60 days` and `EXW` for Supplier D. Both offers keep their own terms in the matrix even when the ranking changes.

Commercial terms are for review and do not affect eligibility, scoring or rankings. Empty fields appear as a dash in the app and as blank cells in the workbook. If you edit any terms after comparing, click **Compare** again before exporting.

![Commercial comparison matrix with payment, delivery and warranty terms](screenshots/commercial-matrix.png)

---

## Exact Totals (v1.9.1)

Totals used to be calculated with floating-point numbers, and close prices were compared with a small tolerance. On large orders that tolerance was wider than one fils, so two offers of 1,000,010.000 and 1,000,010.001 KWD were reported as a tie.

Money is now calculated with exact decimals:

- Every total is rounded once, half up, to three decimal places (the fils). Exchange rates keep their full precision until then.
- The cheapest and most expensive offers are found by comparing those rounded totals exactly, so a one-fils difference is always visible.
- Prices, delivery costs and exchange rates that are not finite, or below zero, are refused with a clear message. An exchange rate must also be above zero.
- The Total Cost formulas in the Excel report use `ROUND(...,3)`, so the workbook still matches the app after you edit it.

Scores are unchanged. In rare cases where two totals used to round to the same value, the ranking or the tie label can now differ, and the new result is the correct one.

---

## PDF Report (v1.9.0)

Managers who approve a purchase usually want one clean, read-only page, not a workbook with formulas. The PDF report shows the current comparison as values only:

- The title, the date and time it was created, and the app version
- The conditions: quantity, priority with its price and lead-time weights, and the decision date and maximum lead time when those checks are on
- The same four results as the desktop app: best overall, cheapest, fastest and maximum savings
- The eligible offers by rank, with the same numbers and rounding as the Excel report. The rank 1 row is highlighted, and the header row repeats when the table runs onto another page
- The excluded offers with their total cost and every reason, when there are any
- The exchange rates used, when any quote is not in KWD
- Page numbers and the app version in the footer of every page

The page is A4 landscape. Supplier names in Arabic are joined and written right to left.

**Desktop app:** on the Results step, click **Export PDF** next to **Export Excel report**. Choose where to save it; the suggested name is `quote-comparison.pdf`. The app never replaces an existing file; it asks for another name instead.

**Terminal:** after the results, press `p`. The report is saved as `quote_comparison_YYYYMMDD_HHMMSS.pdf` in the current folder and opens in your PDF viewer.

![PDF report with conditions, summary, ranked offers and excluded offers](screenshots/pdf_report.png)

---

## Developer Logo in About (v1.8.1)

The About window now shows the author's MN logo next to "Developed by Mohamed Nabel". It uses the light file in the Light theme and the dark file in the Dark theme. The app keeps its own icon, colours and window title.

---

## Desktop App (v1.8.0)

The comparison now has a desktop window. It uses the same engine as the terminal tool, so the scores, eligibility checks and Excel reports are the same.

The window walks through three steps:

1. **Quotes**: load the sample, type quotes into the table, or download the Excel template, fill in one quote per row and import it. Rows with problems are listed by row number, so you can fix the file and import it again. Select a quote to enter its optional commercial terms.
2. **Rates and Conditions**: set the quantity, pick Normal, Urgent or Custom priority, switch the validity and lead-time checks on or off, and enter the KWD rate for each foreign currency. A live count shows how many offers pass the checks before you compare.
3. **Results**: best overall, cheapest, fastest and maximum savings at the top, the ranked eligible offers, and the excluded offers with every reason. Review the commercial comparison and export it to a separate Excel workbook. Export the result to the same Excel reports as the terminal, or to a PDF report.

Switch between Light and Dark from the sidebar; the app remembers your choice. **About** shows the version, what's new, what the app does, and links.

### Start page

![Desktop start page with Excel template download and import](screenshots/desktop_start.png)

### Rates and conditions (Dark)

![Desktop conditions step in Dark appearance](screenshots/desktop_conditions.png)

### Results

![Desktop results with ranked and excluded offers](screenshots/desktop_results.png)

Run it on Windows from the project folder:

```powershell
python -m pip install -r requirements-gui.txt
python run_desktop.py
```

PySide6 is only needed for the desktop app. The terminal tool still runs with `requirements.txt` alone.

---

## Updated Sample and Eligibility View (v1.7.1)

**Sample Quotes** now has six suppliers across KWD, USD, EUR, and SAR. Validity dates are calculated from the day you run the sample, so it always includes a mix of current, unknown, and expired offers.

Press Enter to accept a suggested sample exchange rate for this run. The tool only remembers rates you type yourself for later comparisons in the same session.

When either eligibility check is on, the terminal shows ranked eligible offers in a table and lists excluded offers with a separate line for each reason.

---

## Quote Eligibility (v1.7.0)

Check whether an offer is still valid and can arrive within your lead-time limit before it affects the ranking.

1. Enter **Valid Until** manually or in the last column of the Excel template. Use YYYY-MM-DD or an Excel date without a time. Leave it blank if the date is unknown. Lead time is required.
2. After entering the quantity and priority, choose whether to check validity. Press Enter at the decision date prompt to use today's date, or enter another date. A past decision date requires explicit confirmation.
3. Enter a positive whole number for the maximum lead time, or press Enter to skip it. Use the same basis for days as the quotes. Either check can be used on its own. An offer can expire on the decision date or reach the lead-time limit and still qualify.
4. Review the **Quote Eligibility** section. Each offer keeps its original input row so repeated names are distinguishable. When validity is checked, a missing date is marked **Unconfirmed** and a date before the decision date is marked **Expired**. A row shows every applicable reason.

Only eligible offers affect the score, cheapest and fastest results, and savings. Two or more eligible offers are ranked by score, total cost, lead time, then input order. All top-score ties are listed. A single eligible offer shows its cost, with competitive scoring and savings unavailable. Zero eligible offers produce no recommendation.

Press **x** to save the displayed evaluation as a fixed-value **quote_eligibility_YYYYMMDD_HHMMSS.xlsx** report. It includes the creation time, conditions, quantity, weights, exchange rates, and all offer outcomes. Exports in the same second get a numeric suffix. To change the conditions, run a new evaluation and export again. With both checks off, **x** still exports the interactive comparison workbook.

### Terminal eligibility results

![Terminal table of eligible and excluded offers](screenshots/eligibility_output.png)

### Excel eligibility report

![Excel eligibility report showing each offer's status and reasons](screenshots/eligibility_excel_report.png)

---

## Screenshot

### Sample Comparison Output (Urgent Priority, No Conditions)

![Supplier Quote Comparison](screenshots/comparison_output.png)

---

## Multiple Currencies (v1.6.0)

Local suppliers quote in KWD, but overseas suppliers usually quote in USD, EUR or their own currency. Comparing those by hand means converting every line first, and one wrong rate changes the winner.

Each quote now has a currency. The unit price and delivery cost stay in that currency, and the tool converts the total to KWD before scoring, so every supplier is compared on the same basis.

- **Entering quotes:** after the supplier name you are asked for the currency. Press Enter for KWD, or type a 3-letter code such as `USD`.
- **Excel template:** a new **Currency** column with a list of common codes. Leave it empty for KWD. Any other 3-letter code is accepted too.
- **Exchange rates:** before the quantity, the tool asks once for each foreign currency, for example `1 USD = ? KWD`. Rates are kept for the session, so press Enter to reuse the last one. No internet connection is needed; you use the rate your company works with.

Example with a quantity of 500 and Normal priority:

| Supplier | Currency | Unit Price | Delivery | Lead Time | Rate to KWD | Total Cost (KWD) |
| --- | --- | --- | --- | --- | --- | --- |
| Local Co | KWD | 2.500 | 5.000 | 3 days | 1.0000 | 1255.000 |
| Global Inc | USD | 7.900 | 20.000 | 7 days | 0.3070 | 1218.790 |
| Euro GmbH | EUR | 7.200 | 0.000 | 5 days | 0.3330 | 1198.800 |

```text
   Priority: Normal (Price 70% / Lead Time 30%)
   Rates: 1 EUR = 0.3330 KWD | 1 USD = 0.3070 KWD
Rank  Supplier       Cur  Unit Price  Delivery   Days  Score  Total Cost
#1    Euro GmbH      EUR  7.200       0.000      5     85.0   1198.800 KWD
#2    Global Inc     USD  7.900       20.000     7     45.1   1218.790 KWD
#3    Local Co       KWD  2.500       5.000      3     30.0   1255.000 KWD

🏆 Best Overall : Euro GmbH (score 85.0, Normal 70/30)
📉 Max Savings  : 56.200 KWD (vs. Local Co)
```

![Comparison with quotes in KWD, USD and EUR](screenshots/currency_comparison.png)

**In the Excel report**, each row shows its currency and rate, and the totals are in KWD. The rates sit on a separate **Exchange Rates** sheet: change a rate there and every quote in that currency, the scores, the ranking and Best Overall all recalculate.

![Excel report with currency and rate columns](screenshots/currency_excel_report.png)

Templates made by v1.4 and v1.5 (no Currency column) still import, and their prices are read as KWD. v1.6 templates keep their Currency column. All three supported layouts are checked before quote rows are read.

---

## Weighted Scoring (v1.5.0)

The cheapest quote is not always the right one. When a request is urgent, a supplier who delivers in 2 days can be worth more than one who is slightly cheaper but needs a week.

After entering the quantity, choose the request priority:

```text
Request priority (price/lead time): (1) Normal 70/30  |  (2) Urgent 40/60  |  (3) Custom  [Enter = Normal]
```

| Priority | Price | Lead Time | When to use it |
| --- | --- | --- | --- |
| Normal (default) | 70% | 30% | Regular, planned purchases |
| Urgent | 40% | 60% | A delay would cost more than the price difference |
| Custom | 0-100% | the rest | Any other balance you need |

Each supplier gets two scores from 0 to 100: the lowest total cost gets 100 and the highest gets 0, and the same goes for lead time. The final score combines them using the chosen weights, and the table is ranked by it.

Example with two suppliers and a quantity of 500:

| Supplier | Total Cost | Lead Time | Normal (70/30) | Urgent (40/60) |
| --- | --- | --- | --- | --- |
| X | 1000.000 KWD | 7 days | **70.0** | 40.0 |
| Y | 1100.000 KWD | 2 days | 30.0 | **60.0** |

X wins a normal request, Y wins an urgent one.

When two suppliers share the top spot, the summary marks it as a tie. Equal scores are ranked by lower total cost, then fewer days.

**In the Excel report**, the price weight sits in cell `B4`. Change it and the scores, ranks, priority label, and Best Overall all update on their own. The top-scoring supplier is highlighted in green, and the highlight moves with it:

![Excel report with weighted scores](screenshots/weighted_excel_report.png)

Type a whole number of 1 or more in `B2` to change the quantity. Clearing the cell or pasting into it can bypass Excel's validation. Enter a valid quantity before using the recalculated results.

---

## Excel Import (v1.4.0)

Quotes usually arrive by email or get collected in a spreadsheet, so typing them one by one in the terminal is slow. Mode 3 lets you fill them in Excel instead:

1. Choose `(3) Import from Excel`.
2. The tool creates a blank template (`quote_template_<date>.xlsx`) and opens it.
3. Fill in one supplier per row, save the file, and press Enter.
4. The tool reads the file back and runs the same comparison.

**Filled template:**

![Filled quote template in Excel](screenshots/excel_import_template.png)

**Comparison after import:**

![Comparison result after importing quotes from Excel](screenshots/excel_import_comparison.png)

The template has number checks built in (price above 0, delivery 0 or more, whole days) and an Instructions sheet. When the file is read back, every row is checked again:

- Rows with a missing name or invalid numbers are listed by row number, so you can fix them and press Enter again
- Empty rows are skipped, and an empty delivery cost counts as free delivery
- Repeated supplier names are flagged
- Lead time is required, and at least 2 offer rows are required

```text
❌ Please fix these rows, save, and press Enter again:
   - Row 3: unit price must be a number more than 0
```

Type `b` at the prompt to go back to the main menu.

If a numeric cell contains a formula without a saved result, the tool identifies the row and column and waits on the import screen. Recalculate in Excel, save the same workbook, then press Enter to read it again. Press `b` to return to mode selection.

---

## Excel Export (v1.3.2)

The tool generates interactive Excel reports automatically.

Exported reports include:

- Report title and separate requested quantity cell
- Dynamic Excel formulas (`Total Cost`, `Lowest Total Cost`, and `Max Savings`)
- Ranked suppliers with bold headers and auto-sized columns
- Timestamped filenames and automatic workbook opening
- Persistent action menu after exporting

Example:

```text
quote_comparison_20261128_102455.xlsx
```

---

## How It Works

1. Choose sample data, enter quotations manually, or import them from Excel. In the desktop app, enter any commercial terms for each quote.
2. Enter the exchange rate of any quote that isn't in KWD.
3. Enter required quantity.
4. Choose the request priority (Normal, Urgent, or Custom).
5. Optionally check quote validity or set a maximum lead time.
6. The system calculates total landed cost in KWD and ranks eligible offers when there are at least two.
7. Review the results and any eligibility reasons. The desktop app also shows the commercial comparison.
8. Export the Excel report or PDF if needed. From the desktop app, you can also export the commercial matrix to Excel.

---

## Example

Choose **(1) Sample Quotes**, accept the suggested exchange rates, and enter a quantity of 500. Unit prices and delivery fees are in the listed currencies. The converted totals use USD 0.3070, EUR 0.3330, and SAR 0.0818 KWD per unit.

| Supplier | Currency | Unit Price | Delivery | Lead Time | Valid Until (Days From Today) | Total Cost (KWD) |
| --- | --- | --- | --- | --- | --- | --- |
| Supplier A | KWD | 2.500 | 5.000 | 3 days | +30 | 1255.000 |
| Supplier B | USD | 7.800 | 30.000 | 6 days | +21 | 1206.510 |
| Supplier C | EUR | 7.800 | 0.000 | 2 days | Unknown | 1298.700 |
| Supplier D | SAR | 30.000 | 180.000 | 4 days | +14 | 1241.724 |
| Supplier E | KWD | 2.700 | 0.000 | 1 day | +10 | 1350.000 |
| Supplier F | USD | 7.000 | 0.000 | 5 days | -5 (expired) | 1074.500 |

Use today's date as the decision date when checking validity.

| Priority | Conditions | Best Overall | Score |
| --- | --- | --- | --- |
| Normal | No conditions | Supplier F | 76.0 |
| Normal | Validity check | Supplier B | 70.0 |
| Normal | Validity check and a 5-day lead-time limit | Supplier A | 71.4 |
| Urgent | Validity check and a 5-day lead-time limit | Supplier E | 60.0 |

With no conditions, Supplier F ranks first because nothing checks that its quote has already expired. Turning on the validity check removes it from the ranking.

In the Normal run below, Supplier B exceeds the 5-day limit, Supplier C has no validity date, and Supplier F has expired. The dates are from a run on 2026-12-12.

```text
============================================================================
✅ QUOTE ELIGIBILITY (Requested Qty: 500)
   Priority: Normal (Price 70% / Lead Time 30%)
   Decision Date: 2026-12-12  |  Max Lead Time: 5 day(s)
   Rates: 1 EUR = 0.3330 KWD | 1 SAR = 0.0818 KWD | 1 USD = 0.3070 KWD
============================================================================
Rank Row  Supplier       Cur  Valid Until Days  Score  Total Cost
----------------------------------------------------------------------------
#1   1    Supplier A     KWD  2027-01-11  3     71.4   1255.000 KWD
#2   4    Supplier D     SAR  2026-12-26  4     70.0   1241.724 KWD
#3   5    Supplier E     KWD  2026-12-22  1     30.0   1350.000 KWD

🚫 Excluded (3)
Rank Row  Supplier       Cur  Valid Until Days  Score  Total Cost
----------------------------------------------------------------------------
-    2    Supplier B     USD  2027-01-02  6     -      1206.510 KWD
   ↳ Late: Lead time of 6 days exceeds the 5-day limit
-    3    Supplier C     EUR  Unknown     2     -      1298.700 KWD
   ↳ Unconfirmed: Valid Until is missing
-    6    Supplier F     USD  2026-12-07  5     -      1074.500 KWD
   ↳ Expired: Valid Until 2026-12-07 is before the decision date
----------------------------------------------------------------------------
🏆 Best Overall : Row 1: Supplier A (score 71.4, Normal 70/30)
💰 Best Price   : Row 4: Supplier D (1241.724 KWD)
⚡ Fastest Lead : Row 5: Supplier E (1 day(s))
📉 Max Savings  : 108.276 KWD (vs. Row 5: Supplier E)
============================================================================
```

---

## Installation

Requires Python 3.10 or newer.

Clone the repository:

```bash
git clone https://github.com/mohamednabel91/supplier-quote-comparison.git
```

Install the required package:

```bash
pip install -r requirements.txt
```

Run the application:

```bash
python supplier_quote_comparison.py
```

Run the desktop app (optional):

```bash
pip install -r requirements-gui.txt
python run_desktop.py
```

Run the tests:

```bash
pip install -r requirements-dev.txt
python -m pytest
```

The desktop window tests run only when PySide6 is installed; otherwise pytest skips them.

---

## Project Structure (v1.10.1)

`supplier_quote_comparison.py` starts the command-line tool and `run_desktop.py` starts the desktop app. The implementation lives under `src/quote_comparison`, and the tests live under `tests/`.

```text
supplier-quote-comparison/
|-- supplier_quote_comparison.py
|-- run_desktop.py
|-- src/
|   `-- quote_comparison/
|       |-- __init__.py
|       |-- assets/
|       |   |-- fonts/
|       |   |-- mn-logo-dark.svg
|       |   `-- mn-logo-light.svg
|       |-- cli.py
|       |-- commercial_matrix.py
|       |-- config.py
|       |-- desktop.py
|       |-- desktop_about.py
|       |-- desktop_art.py
|       |-- desktop_commercial.py
|       |-- desktop_fields.py
|       |-- desktop_results.py
|       |-- desktop_theme.py
|       |-- desktop_ui.py
|       |-- eligibility.py
|       |-- excel_report.py
|       |-- excel_template.py
|       |-- palette.py
|       |-- pdf_report.py
|       |-- pricing.py
|       `-- workbook_io.py
`-- tests/
```

- `__init__.py` holds the package description and version.
- `assets/` holds the author's logo files for the About window, and `assets/fonts/` the Noto Sans fonts for the PDF report.
- `cli.py` handles prompts and terminal output.
- `commercial_matrix.py` builds and exports the commercial comparison matrix.
- `config.py` defines settings, template columns, and sample quotes.
- `desktop.py` connects the desktop app to the engine without any Qt code.
- `desktop_ui.py` builds the main window and its three steps.
- `desktop_results.py` shows the results cards and tables.
- `desktop_commercial.py` holds the commercial terms editor and the matrix view.
- `desktop_about.py`, `desktop_art.py`, `desktop_fields.py`, and `desktop_theme.py` hold the About window, drawn icons, input fields, and Light/Dark styles.
- `eligibility.py` checks quote validity and lead time.
- `excel_report.py` exports comparison and eligibility reports.
- `excel_template.py` creates and reads quote templates.
- `palette.py` holds the Light and Dark colours, shared by the desktop app and the PDF report.
- `pdf_report.py` builds the PDF report. It does not use Qt, so the terminal can use it too.
- `pricing.py` calculates costs, converts currencies, and ranks offers.
- `workbook_io.py` saves and opens workbooks.

---

## Technology Stack

- Python
- OpenPyXL
- fpdf2 with uharfbuzz (PDF report)
- PySide6 (desktop app)
- CLI Interface
- Procurement Cost Analysis

---

## Version History

### v1.10.1

- Fixed clipped sidebar step names when they wrap onto more than one line.
- Updated the developer logo in About and added the commercial comparison matrix to the feature list.
- Preserved the original line endings of the SVG logo files and added regression tests for the sidebar layout.

### v1.10.0

- Added optional commercial terms per offer: quote reference, payment terms, delivery terms (Incoterms), warranty, and notes or exclusions.
- Desktop app: select a quote and click **Commercial terms…** to edit its details. The Results step shows a matrix of all offers alongside their cost, rank and eligibility status.
- Added **Export Matrix** to save the current commercial comparison as a separate Excel workbook, including excluded offers.
- Added tests for repeated supplier names, blank terms, matching costs and ranks, and the desktop editing and export workflow.

### v1.9.1

- Totals are calculated with exact decimals and rounded half up to three decimal places.
- Offers one fils apart are no longer reported as a tie, as cheapest or as most expensive.
- Invalid amounts are refused: not a number, infinite, below zero, or an exchange rate of zero.
- The Excel report rounds its live Total Cost formulas to three decimal places.
- Added regression tests for each of these cases.

### v1.9.0

- Added a PDF report of the current comparison: conditions, the four summary results, the ranked offers, excluded offers with reasons, and the exchange rates used.
- Desktop app: new **Export PDF** button next to **Export Excel report** on the Results step.
- Terminal: press `p` after the results to save a timestamped PDF.
- Arabic supplier names are shaped and written right to left, using the bundled Noto Sans and Noto Sans Arabic fonts.
- New dependencies: `fpdf2` and `uharfbuzz`. `pypdf` is used by the tests only.
- Added tests that compare the PDF text with the Excel report for the same input.

### v1.8.1

- Added the developer logo to the About window, next to "Developed by Mohamed Nabel". It switches with the Light and Dark themes.
- Added tests for the logo's size, theme switch, and file integrity.

### v1.8.0

- Added a PySide6 desktop app with three steps (Quotes, Rates and Conditions, Results) and Light and Dark themes.
- Quotes can be typed into a table, loaded from the sample, or imported from the Excel template, which can be downloaded from the start page.
- The conditions step shows a live count of eligible and excluded offers before comparing.
- Results show best overall, cheapest, fastest and savings cards, ranked offers, and every reason an offer was excluded, with export to the existing Excel reports.
- Added an About window with the version, what's new, the main features, and links.
- The terminal and desktop app now share the eligibility check and the workbook builders. Terminal results are unchanged.
- Added tests for the desktop workflow. Window tests are skipped when PySide6 is not installed.

### v1.7.2

- Organized the implementation under `src/quote_comparison`, with separate modules for pricing, eligibility, Excel files, and the terminal.
- Kept the existing launch command and added a test for exiting cleanly when standard input is closed.

### v1.7.1

- Refreshed Sample Quotes with six suppliers, four currencies, and validity dates relative to the run date.
- Added sample exchange-rate suggestions for the current run. Rates entered by the user can be reused during the session.
- Updated the eligibility tables in the terminal and standardized how exchange rates are displayed.
- Left-aligned the values in the Excel report's Eligibility sheet.

### v1.7.0

- Added optional quote expiry dates and independent validity and lead-time checks.
- Only eligible offers affect competitive scores, cheapest and fastest results, and savings.
- Added a fixed-value Excel eligibility report with the reasons for every offer and a unique filename on repeated exports.
- Kept the interactive Excel comparison for requests without eligibility checks.
- The Excel reader accepts the v1.4/v1.5, v1.6, and v1.7 layouts and lists the expected columns when the headers do not match.

### v1.6.0

- Quotes can be in any currency: choose it when entering a supplier, or fill the new Currency column in the Excel template (empty means KWD)
- The tool asks once for each foreign currency's rate to KWD and keeps it for the session
- Totals, scores, savings and rankings are all compared in KWD
- The terminal table shows each quote's currency and the rates used
- Excel report: Currency and Rate to KWD columns, totals in KWD, and an Exchange Rates sheet that recalculates the report when a rate is changed
- Templates from v1.4 and v1.5 still import as KWD
- Added tests for currencies, rates, import and the report

### v1.5.1

- Exit cleanly on Ctrl+C or end of input.
- Save reports and templates to separate files and allow retries after write failures.
- Validate the report quantity in `B2` when typed directly.
- Pause Excel comparisons until formula results are saved, then retry with the same workbook.

### v1.5.0

- Added weighted scoring: suppliers are ranked by a score that balances total cost and lead time
- Request priority before each comparison: Normal (70/30), Urgent (40/60), or Custom
- New Best Overall line, and ties are now shown instead of picking one supplier silently
- Excel report now includes Cost Score, Speed Score, and Score columns, with an editable price weight that recalculates the whole report and a green highlight on the top-scoring supplier
- Sample mode now has 5 suppliers with different trade-offs, so Normal and Urgent pick different winners
- Added tests for scoring, priority input, and the Excel report

### v1.4.1

- Blank cells in the Excel template no longer count as invalid, so an empty delivery cost (free delivery) is accepted
- Removed unused code from the main menu loop
- Fixed the README example: added lead times and corrected Max Savings to 45.000 KWD
- Added the minimum Python version (3.10) to the installation steps

### v1.4.0

- Added Excel import mode: the tool exports a blank template, you fill it in, and it reads it back
- Built-in number checks in the template and row-by-row validation on import
- Long supplier names no longer break the terminal table
- Added automated tests for the template and import logic

### v1.3.2

- Added dynamic Excel formulas for total cost calculation and summary metrics (`MIN` / `MAX`)
- Separated requested quantity into a dedicated cell (`B2`) for live recalculation

### v1.3.1

- Kept the post-comparison action menu active after exporting to Excel
- Added safe cross-platform handling for opening exported workbooks

### v1.3.0

- Added Excel Export
- Auto-sized columns
- Bold headers
- Timestamped reports
- Automatic workbook opening

### v1.2.0

- Dynamic supplier entry
- Enhanced input validation

### v1.1.0

- Supplier ranking improvements

### v1.0.0

- Initial Release

---

## Future Improvements

- Historical Comparison Archive

If you work in Procurement, Purchasing, Supply Chain, or Vendor Management and have suggestions for improvements, feel free to contribute.

---

## License

This project is licensed under the [MIT License](LICENSE).
Third-party dependencies retain their respective licenses.
The MN logo is the author's personal mark and is not covered by the MIT licence.
The PDF report embeds Noto Sans and Noto Sans Arabic, licensed under the [SIL Open Font License 1.1](src/quote_comparison/assets/fonts/OFL.txt).

---

## 👨‍💻 Author

**Mohamed Nabel**  
*Procurement & Operations Professional | Python Automation*

[![LinkedIn](https://img.shields.io/badge/LinkedIn-Connect-0A66C2?style=flat&logo=linkedin)](https://www.linkedin.com/in/mohamed-nabel-abdeldayem-b80174a5)
[![GitHub](https://img.shields.io/badge/GitHub-mohamednabel91-181717?style=flat&logo=github)](https://github.com/mohamednabel91)
