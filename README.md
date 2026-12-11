# Monthly Billing Automation

**Turns a month of raw orders into ready-to-send bills in seconds: an Excel bill book with live formulas, one PDF invoice per customer, and a list of every bad row it refused to bill.**

Built for small businesses that sell on monthly credit: canteens and tea bars serving offices, caterers, water and milk suppliers, stationery vendors. It replaces the end-of-month routine of copying orders into Excel by hand, adding up each customer, typing invoices, and finding mistakes after the customer complains.

| Summary sheet (live formulas) | PDF invoice per customer |
|---|---|
| ![Summary sheet](docs/summary-sheet.png) | ![Invoice](docs/invoice.png) |

## What it does

1. **Reads the order log** from CSV or Excel, in any of the common date formats (`2026-11-03`, `03/11/2026`, `03-Nov-2026`).
2. **Checks every row before billing it.** Duplicates, unknown customers, items missing from the price list, zero or negative quantities and dates outside the month go to an **Issues** sheet with the reason, instead of silently changing someone's bill.
3. **Builds the bill book** (`Bill_Book_2026-11.xlsx`):
   - **Summary**: one row per customer with order count, gross, discount, net payable and a Paid / Unpaid dropdown. Every total is a formula, so correcting an order updates the bills.
   - **Item Sales**: quantity and sales per item, for stock planning.
   - **Orders**: the clean order data as a filterable Excel table.
   - **Issues**: the rows that were not billed, and why.
4. **Makes a PDF invoice per customer** with invoice number, daily breakdown, discount, net payable and amount in words (lakh / crore style).

## Run it

```bash
pip install -r requirements.txt
python billing.py --month 2026-11
```

Output:

```
Billed 222 order lines, Rs 91,060 gross.
Skipped 5 problem lines (see the Issues sheet).
Bill book: output/Bill_Book_2026-11.xlsx
Invoices:  6 PDFs in output/invoices
```

Use your own files:

```bash
python billing.py --month 2026-12 --orders december_orders.xlsx --prices price_list.csv --customers customers.csv --out bills/
```

| File | Columns |
|---|---|
| Orders | `date, customer_id, item_code, qty` |
| Price list | `item_code, item_name, rate` |
| Customers | `customer_id, customer_name, location, discount_pct` |

Business name, address and currency are set in `BUSINESS` at the top of `billing.py`.

## Sample data

Everything in `sample/` is fictional and made by `make_sample_data.py` (fixed seed, so the demo is repeatable). Five mistakes are planted on purpose so you can see the checker catch them.

## Tech

Python 3.10+, [openpyxl](https://openpyxl.readthedocs.io/) for the Excel workbook (formulas, tables, data validation, print setup), [ReportLab](https://www.reportlab.com/) for the PDFs.

## Ideas for a client version

- Read orders straight from Google Sheets or a POS export
- Email each invoice to the customer, and mark Paid from a bank statement
- A small Windows app with a "Make this month's bills" button

---
Built by Arslan Nawaz. Need your monthly billing, rosters or reports automated? Get in touch.
