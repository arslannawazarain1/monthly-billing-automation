"""Monthly billing automation.

Turns a raw order log (CSV or Excel) into:
  * one Excel bill book with live formulas (Summary, Item Sales, Orders, Issues),
  * one PDF invoice per customer,
and lists every problem row it skipped, so nothing is billed by mistake.

Usage:
    python billing.py --month 2026-11
    python billing.py --month 2026-11 --orders my_orders.xlsx --out bills/
"""
from __future__ import annotations

import argparse
import csv
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table as PdfTable, TableStyle

HERE = Path(__file__).parent
BUSINESS = {
    "name": "Greenleaf Cafe & Catering",
    "address": "Plot 12, Main Boulevard, Lahore",
    "phone": "+92 300 0000000",
    "currency": "Rs",
}

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
ISSUE_FILL = PatternFill("solid", fgColor="FCE4D6")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0'


# --------------------------------------------------------------------------- data
@dataclass
class Order:
    day: date
    customer_id: str
    item_code: str
    qty: int


def read_rows(path: Path) -> list[dict]:
    """Read a CSV or the first sheet of an Excel file into dicts."""
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        ws = load_workbook(path, read_only=True, data_only=True).active
        rows = list(ws.iter_rows(values_only=True))
        head = [str(h).strip().lower() for h in rows[0]]
        return [dict(zip(head, r)) for r in rows[1:] if any(v is not None for v in r)]
    with open(path, newline="", encoding="utf-8-sig") as f:
        return [{k.strip().lower(): v for k, v in r.items()} for r in csv.DictReader(f)]


def to_date(value) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d-%b-%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"unreadable date '{text}'")


def check_orders(raw, month: str, prices: dict, customers: dict):
    """Split raw rows into billable orders and issues (with a reason each)."""
    year, mon = map(int, month.split("-"))
    good, issues, seen = [], [], Counter()
    for n, r in enumerate(raw, start=2):  # row 1 is the header
        key = tuple(str(r.get(k, "")).strip() for k in ("date", "customer_id", "item_code", "qty"))
        seen[key] += 1
        try:
            d = to_date(r.get("date"))
            qty = int(float(r.get("qty")))
        except (TypeError, ValueError) as e:
            issues.append((n, *key, f"Bad date or quantity ({e})"))
            continue
        cid, code = key[1].upper(), key[2].upper()
        reason = None
        if seen[key] > 1:
            reason = "Exact duplicate of an earlier line"
        elif (d.year, d.month) != (year, mon):
            reason = f"Date is outside {month}"
        elif cid not in customers:
            reason = "Customer ID not in customer list"
        elif code not in prices:
            reason = "Item code not in price list"
        elif qty <= 0:
            reason = "Quantity must be more than zero"
        if reason:
            issues.append((n, *key, reason))
        else:
            good.append(Order(d, cid, code, qty))
    good.sort(key=lambda o: (o.customer_id, o.day, o.item_code))
    return good, issues


# --------------------------------------------------------------------------- excel
def style_header(ws, row: int, ncols: int):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill, cell.font, cell.border = HEADER_FILL, HEADER_FONT, BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def autosize(ws, widths: dict[int, int]):
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w


def build_workbook(orders, issues, prices, customers, month, out: Path) -> Path:
    wb = Workbook()
    title = datetime.strptime(month, "%Y-%m").strftime("%B %Y")

    # Orders sheet: the clean data every formula points at.
    wo = wb.active
    wo.title = "Orders"
    head = ["Date", "Customer ID", "Customer", "Item Code", "Item", "Qty", "Rate", "Amount"]
    wo.append(head)
    for i, o in enumerate(orders, start=2):
        wo.append([o.day, o.customer_id, customers[o.customer_id]["customer_name"], o.item_code,
                   prices[o.item_code]["item_name"], o.qty, prices[o.item_code]["rate"], f"=F{i}*G{i}"])
        wo.cell(row=i, column=1).number_format = "DD-MMM-YYYY"
        for c in (7, 8):
            wo.cell(row=i, column=c).number_format = MONEY
    last = len(orders) + 1
    tab = Table(displayName="OrdersTable", ref=f"A1:H{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    wo.add_table(tab)
    wo.freeze_panes = "A2"
    autosize(wo, {1: 14, 2: 12, 3: 22, 4: 10, 5: 20, 6: 7, 7: 9, 8: 11})

    # Summary sheet: one row per customer, all live formulas.
    ws = wb.create_sheet("Summary", 0)
    ws["A1"] = f"{BUSINESS['name']} - Monthly Bills, {title}"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws["A2"] = "Totals are formulas on the Orders sheet: fix an order there and every bill updates."
    ws["A2"].font = Font(italic=True, color="7F7F7F")
    cols = ["Customer ID", "Customer", "Location", "Orders", "Gross", "Discount %", "Discount", "Net Payable", "Status"]
    ws.append([])
    ws.append(cols)
    style_header(ws, 4, len(cols))
    r = 5
    for cid, c in customers.items():
        ws.append([cid, c["customer_name"], c["location"],
                   f'=COUNTIF(Orders!$B$2:$B${last},A{r})',
                   f'=SUMIF(Orders!$B$2:$B${last},A{r},Orders!$H$2:$H${last})',
                   c["discount_pct"] / 100,
                   f"=ROUND(E{r}*F{r},0)",
                   f"=E{r}-G{r}",
                   "Unpaid"])
        for col in range(1, len(cols) + 1):
            ws.cell(row=r, column=col).border = BOX
        for col in (5, 7, 8):
            ws.cell(row=r, column=col).number_format = MONEY
        ws.cell(row=r, column=6).number_format = "0%"
        r += 1
    ws.append(["", "TOTAL", "", f"=SUM(D5:D{r-1})", f"=SUM(E5:E{r-1})", "",
               f"=SUM(G5:G{r-1})", f"=SUM(H5:H{r-1})", f'=COUNTIF(I5:I{r-1},"Unpaid")&" unpaid"'])
    for col in range(1, len(cols) + 1):
        cell = ws.cell(row=r, column=col)
        cell.fill, cell.font, cell.border = TOTAL_FILL, Font(bold=True), BOX
    for col in (5, 7, 8):
        ws.cell(row=r, column=col).number_format = MONEY
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type="list", formula1='"Unpaid,Paid,Part paid"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(f"I5:I{r-1}")
    ws.freeze_panes = "A5"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    autosize(ws, {1: 12, 2: 22, 3: 16, 4: 9, 5: 12, 6: 11, 7: 11, 8: 13, 9: 12})

    # Item sales: what sold, for stock planning.
    wi = wb.create_sheet("Item Sales", 1)
    wi.append(["Item Code", "Item", "Rate", "Qty Sold", "Sales"])
    style_header(wi, 1, 5)
    for i, (code, p) in enumerate(prices.items(), start=2):
        wi.append([code, p["item_name"], p["rate"],
                   f"=SUMIF(Orders!$D$2:$D${last},A{i},Orders!$F$2:$F${last})",
                   f"=SUMIF(Orders!$D$2:$D${last},A{i},Orders!$H$2:$H${last})"])
        for col in (3, 5):
            wi.cell(row=i, column=col).number_format = MONEY
    autosize(wi, {1: 11, 2: 20, 3: 9, 4: 10, 5: 12})

    # Issues: rows that were NOT billed, with the reason.
    wx = wb.create_sheet("Issues")
    wx.append(["Source Row", "Date", "Customer ID", "Item Code", "Qty", "Why it was not billed"])
    style_header(wx, 1, 6)
    for row in issues:
        wx.append(list(row))
        for col in range(1, 7):
            wx.cell(row=wx.max_row, column=col).fill = ISSUE_FILL
    if not issues:
        wx.append(["", "", "", "", "", "No problems found"])
    autosize(wx, {1: 11, 2: 12, 3: 12, 4: 10, 5: 6, 6: 38})

    path = out / f"Bill_Book_{month}.xlsx"
    wb.save(path)
    return path


# --------------------------------------------------------------------------- pdf
ONES = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten",
        "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen",
        "Eighteen", "Nineteen"]
TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"]


def words(n: int) -> str:
    """Whole number in words, South Asian style (thousand, lakh, crore)."""
    if n == 0:
        return "Zero"
    def two(x):
        return ONES[x] if x < 20 else (TENS[x // 10] + (" " + ONES[x % 10] if x % 10 else ""))
    parts = []
    for size, name in ((10**7, "Crore"), (10**5, "Lakh"), (1000, "Thousand"), (100, "Hundred")):
        if n >= size:
            parts.append(f"{two(n // size) if size > 100 else ONES[n // size]} {name}")
            n %= size
    if n:
        parts.append(two(n))
    return " ".join(parts)


def build_invoice(cid, cust, lines, month, out: Path, number: str) -> Path:
    cur = BUSINESS["currency"]
    title = datetime.strptime(month, "%Y-%m").strftime("%B %Y")
    path = out / f"Invoice_{month}_{cid}.pdf"
    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm,
                            topMargin=16 * mm, bottomMargin=16 * mm,
                            title=f"Invoice {number}", author=BUSINESS["name"])
    story = [
        Paragraph(f"<font size=18 color='#1F4E78'><b>{BUSINESS['name']}</b></font>", styles["Normal"]),
        Spacer(1, 3 * mm),
        Paragraph(f"{BUSINESS['address']} &nbsp;|&nbsp; {BUSINESS['phone']}", styles["Normal"]),
        Spacer(1, 8 * mm),
    ]
    meta = PdfTable([
        ["Invoice No.", number, "Bill To", cust["customer_name"]],
        ["Billing Month", title, "Location", cust["location"]],
        ["Issue Date", date.today().strftime("%d %b %Y"), "Customer ID", cid],
    ], colWidths=[28 * mm, 50 * mm, 28 * mm, 68 * mm])
    meta.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (2, 0), (2, -1), "Helvetica-Bold"),
        ("TEXTCOLOR", (0, 0), (0, -1), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (2, 0), (2, -1), colors.HexColor("#1F4E78")),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story += [meta, Spacer(1, 6 * mm)]

    # Group by day + item so the invoice stays short.
    grouped = defaultdict(int)
    for o in lines:
        grouped[(o.day, o.item_code)] += o.qty
    data = [["Date", "Item", "Qty", f"Rate ({cur})", f"Amount ({cur})"]]
    gross = 0
    for (d, code), qty in sorted(grouped.items()):
        rate = PRICES[code]["rate"]
        gross += qty * rate
        data.append([d.strftime("%d-%b"), PRICES[code]["item_name"], qty, f"{rate:,}", f"{qty * rate:,}"])
    disc = round(gross * cust["discount_pct"] / 100)
    net = gross - disc
    data.append(["", "", "", "Gross", f"{gross:,}"])
    data.append(["", "", "", f"Discount {cust['discount_pct']}%", f"-{disc:,}"])
    data.append(["", "", "", "Net Payable", f"{net:,}"])
    t = PdfTable(data, colWidths=[24 * mm, 68 * mm, 18 * mm, 32 * mm, 32 * mm], repeatRows=1)
    n = len(data)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
        ("ROWBACKGROUNDS", (0, 1), (-1, n - 4), [colors.white, colors.HexColor("#F2F2F2")]),
        ("LINEBELOW", (0, n - 4), (-1, n - 4), 0.8, colors.HexColor("#1F4E78")),
        ("FONTNAME", (3, n - 3), (-1, -1), "Helvetica-Bold"),
        ("BACKGROUND", (3, n - 1), (-1, n - 1), colors.HexColor("#DDEBF7")),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
    ]))
    story += [t, Spacer(1, 5 * mm),
              Paragraph(f"<b>Amount in words:</b> {cur} {words(net)} Only", styles["Normal"]),
              Spacer(1, 10 * mm),
              Paragraph("<font color='#7F7F7F' size=8>Generated automatically from the monthly order "
                        "log. Please report any difference within 7 days.</font>", styles["Normal"])]
    doc.build(story)
    return path


# --------------------------------------------------------------------------- main
PRICES: dict = {}


def main(argv=None):
    ap = argparse.ArgumentParser(description="Make the monthly bill book and invoices.")
    ap.add_argument("--month", required=True, help="Billing month as YYYY-MM, e.g. 2026-11")
    ap.add_argument("--orders", type=Path, help="Order log (CSV or XLSX). Default: sample/orders_<month>.csv")
    ap.add_argument("--prices", type=Path, default=HERE / "sample" / "price_list.csv")
    ap.add_argument("--customers", type=Path, default=HERE / "sample" / "customers.csv")
    ap.add_argument("--out", type=Path, default=HERE / "output")
    a = ap.parse_args(argv)

    orders_path = a.orders or HERE / "sample" / f"orders_{a.month}.csv"
    PRICES.clear()
    for r in read_rows(a.prices):
        PRICES[str(r["item_code"]).strip().upper()] = {"item_name": r["item_name"], "rate": int(float(r["rate"]))}
    customers = {str(r["customer_id"]).strip().upper(): {
        "customer_name": r["customer_name"], "location": r["location"],
        "discount_pct": int(float(r.get("discount_pct") or 0))} for r in read_rows(a.customers)}

    orders, issues = check_orders(read_rows(orders_path), a.month, PRICES, customers)
    (a.out / "invoices").mkdir(parents=True, exist_ok=True)
    book = build_workbook(orders, issues, PRICES, customers, a.month, a.out)

    by_customer = defaultdict(list)
    for o in orders:
        by_customer[o.customer_id].append(o)
    count = 0
    for seq, (cid, lines) in enumerate(sorted(by_customer.items()), start=1):
        build_invoice(cid, customers[cid], lines, a.month, a.out / "invoices",
                      f"INV-{a.month.replace('-', '')}-{seq:03d}")
        count += 1

    total = sum(PRICES[o.item_code]["rate"] * o.qty for o in orders)
    print(f"Billed {len(orders)} order lines, {BUSINESS['currency']} {total:,} gross.")
    print(f"Skipped {len(issues)} problem lines (see the Issues sheet).")
    print(f"Bill book: {book}")
    print(f"Invoices:  {count} PDFs in {a.out / 'invoices'}")


if __name__ == "__main__":
    main()
