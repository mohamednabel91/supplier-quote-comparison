# Supplier Quote Comparison

A Python-based procurement tool designed to simplify supplier quotation analysis and support purchasing decisions.

The application calculates total landed cost based on:

- Unit Price
- Required Quantity
- Delivery Cost
- Lead Time

It ranks suppliers by a weighted score that balances price against delivery time, based on how urgent the request is. It also identifies the most economical offer, highlights the fastest delivery option, and calculates potential savings.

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

✅ Dynamic Supplier Entry

✅ Sample & Custom Quote Modes

✅ Excel Template Import

✅ Total Landed Cost Calculation

✅ Weighted Scoring (Normal / Urgent / Custom)

✅ Supplier Ranking by Score

✅ Fastest Lead Time Identification

✅ Cost Savings Analysis

✅ Input Validation & Error Handling

✅ Excel Report Export

✅ Automatic Excel Report Opening

✅ Timestamped Report Generation

---

## Screenshot

### Sample Comparison Output (Urgent Priority)

![Supplier Quote Comparison](screenshots/comparison_output.png)

---

## Weighted Scoring (v1.5.0)

The cheapest quote is not always the right one. When a request is urgent, a supplier who delivers in 2 days can be worth more than one who is slightly cheaper but needs a week.

After entering the quantity, choose the request priority:

```text
Request priority (price/lead time): (1) Normal 70/30  |  (2) Urgent 40/60  |  (3) Custom  [Enter = Normal]
```

| Priority | Price | Lead Time | When to use it |
|---|---|---|---|
| Normal (default) | 70% | 30% | Regular, planned purchases |
| Urgent | 40% | 60% | A delay would cost more than the price difference |
| Custom | 0-100% | the rest | Any other balance you need |

Each supplier gets two scores from 0 to 100: the lowest total cost gets 100 and the highest gets 0, and the same goes for lead time. The final score combines them using the chosen weights, and the table is ranked by it.

Example with two suppliers and a quantity of 500:

| Supplier | Total Cost | Lead Time | Normal (70/30) | Urgent (40/60) |
|---|---|---|---|---|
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
- At least 2 suppliers are required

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

1. Choose sample data, enter quotations manually, or import them from Excel.
2. Enter required quantity.
3. Choose the request priority (Normal, Urgent, or Custom).
4. The system calculates total landed cost and a weighted score for each supplier.
5. Suppliers are ranked by score.
6. Review the best overall, cheapest, and fastest options.
7. Export the comparison to Excel if needed.

---

## Example

The built-in sample (mode 1) has five suppliers, each with a different trade-off:

| Supplier | Unit Price | Delivery | Lead Time | Total Cost (Qty 500) |
|---|---|---|---|---|
| Supplier A | 2.500 | 5.000 | 3 days | 1255.000 KWD |
| Supplier B | 2.400 | 10.000 | 6 days | 1210.000 KWD |
| Supplier C | 2.600 | 0.000 | 2 days | 1300.000 KWD |
| Supplier D | 2.450 | 15.000 | 4 days | 1240.000 KWD |
| Supplier E | 2.700 | 0.000 | 1 day | 1350.000 KWD |

Normal priority (70/30), the cheapest supplier wins:

```text
#1    Supplier B     2.400        10.000      6      70.0    1210.000 KWD
#2    Supplier D     2.450        15.000      4      67.0    1240.000 KWD
#3    Supplier A     2.500        5.000       3      65.5    1255.000 KWD
#4    Supplier C     2.600        0.000       2      49.0    1300.000 KWD
#5    Supplier E     2.700        0.000       1      30.0    1350.000 KWD

🏆 Best Overall : Supplier B (score 70.0, Normal 70/30)
💰 Best Price   : Supplier B (1210.000 KWD)
⚡ Fastest Lead : Supplier E (1 day(s))
📉 Max Savings  : 140.000 KWD (vs. Supplier E)
```

Urgent priority (40/60), Supplier A wins. Supplier E is the fastest, but it costs too much to come out on top:

```text
#1    Supplier A     2.500        5.000       3      63.1    1255.000 KWD
#2    Supplier C     2.600        0.000       2      62.3    1300.000 KWD
#3    Supplier E     2.700        0.000       1      60.0    1350.000 KWD
#4    Supplier D     2.450        15.000      4      55.4    1240.000 KWD
#5    Supplier B     2.400        10.000      6      40.0    1210.000 KWD

🏆 Best Overall : Supplier A (score 63.1, Urgent 40/60)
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

Run the tests:

```bash
pip install -r requirements-dev.txt
python -m pytest
```

---

## Technology Stack

- Python
- OpenPyXL
- CLI Interface
- Procurement Cost Analysis

---

## Version History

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

- Commercial Comparison Matrix
- Multiple Currency Support
- PDF Export
- GUI Version (CustomTkinter)
- Historical Comparison Archive

If you work in Procurement, Purchasing, Supply Chain, or Vendor Management and have suggestions for improvements, feel free to contribute.

---

## 👨‍💻 Author

**Mohamed Nabel**  
*Procurement & Operations Professional | Python Automation*

[![LinkedIn](https://img.shields.io/badge/LinkedIn-Connect-0A66C2?style=flat&logo=linkedin)](https://www.linkedin.com/in/mohamed-abdeldayem-b80174a5)
[![GitHub](https://img.shields.io/badge/GitHub-mohamednabel91-181717?style=flat&logo=github)](https://github.com/mohamednabel91)
