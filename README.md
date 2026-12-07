# Supplier Quote Comparison

A Python-based procurement tool designed to simplify supplier quotation analysis and support purchasing decisions.

The application calculates total landed cost based on:

- Unit Price
- Required Quantity
- Delivery Cost
- Lead Time

It automatically ranks suppliers from lowest to highest total cost, identifies the most economical offer, highlights the fastest delivery option, and calculates potential savings.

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

✅ Supplier Ranking

✅ Fastest Lead Time Identification

✅ Cost Savings Analysis

✅ Input Validation & Error Handling

✅ Excel Report Export

✅ Automatic Excel Report Opening

✅ Timestamped Report Generation

---

## Screenshot

### Sample Comparison Output

![Supplier Quote Comparison](screenshots/comparison_output.png)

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
3. The system calculates total landed cost.
4. Suppliers are automatically ranked.
5. Review the cheapest and fastest options.
6. Export the comparison to Excel if needed.

---

## Example

Input:

```text
Supplier A
Unit Price: 2.500
Delivery: 5.000
Lead Time: 3 days

Supplier B
Unit Price: 2.400
Delivery: 10.000
Lead Time: 1 day

Quantity: 500
```

Output:

```text
Best Price   : Supplier B
Fastest Lead : Supplier B
Max Savings  : 45.000 KWD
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

- Weighted Supplier Evaluation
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
