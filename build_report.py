"""Turn a messy sales CSV export into a clean, formula-driven Excel report.

Steps:
  1. Read the raw CSV.
  2. Clean it: remove duplicates, normalise dates, regions, product names,
     prices, quantities and discounts; drop rows that cannot be repaired.
  3. Write a workbook with:
       - Summary      KPIs and breakdowns built from live SUMIFS/COUNTIFS formulas,
                      native Excel charts and conditional formatting
       - Clean Data   the cleaned rows as an Excel table (Revenue is a formula)
       - Cleaning Log what was changed and why

Example:
    python build_report.py --input sample_data/sales_raw.csv --output output/sales_report.xlsx
"""

from __future__ import annotations

import argparse
import csv
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.table import Table, TableStyleInfo

# ---------------------------------------------------------------------------
# Reference data
# ---------------------------------------------------------------------------

PRODUCT_CATEGORIES = {
    "Wireless Mouse": "Accessories",
    "Mechanical Keyboard": "Accessories",
    "USB-C Hub": "Accessories",
    "27in Monitor": "Displays",
    "34in Ultrawide Monitor": "Displays",
    "Laptop Stand": "Office",
    "Ergonomic Chair": "Office",
    "Standing Desk": "Office",
}
PRODUCT_LOOKUP = {name.casefold(): name for name in PRODUCT_CATEGORIES}

REGIONS = ["North", "South", "East", "West"]
REGION_LOOKUP = {r.casefold(): r for r in REGIONS} | {f"{r[0]}.".casefold(): r for r in REGIONS}

# Day-first is assumed for slash dates (dd/mm/yyyy), matching the source system.
DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%b %d, %Y", "%Y/%m/%d"]

# ---------------------------------------------------------------------------
# Cleaning
# ---------------------------------------------------------------------------


@dataclass
class Order:
    order_id: str
    order_date: date
    region: str
    sales_rep: str
    product: str
    category: str
    quantity: int
    unit_price: float
    discount: float
    customer: str


class CleaningError(ValueError):
    """Raised when a row cannot be repaired; the message is the drop reason."""


def parse_date(text: str) -> date:
    text = text.strip()
    if not text:
        raise CleaningError("Missing order date")
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise CleaningError("Unparseable order date")


def parse_price(text: str) -> float:
    cleaned = text.strip().upper().replace("USD", "").replace("$", "").replace(",", "").strip()
    try:
        value = float(cleaned)
    except ValueError:
        raise CleaningError("Missing or invalid unit price") from None
    if value <= 0:
        raise CleaningError("Missing or invalid unit price")
    return round(value, 2)


def parse_quantity(text: str) -> int:
    text = text.strip()
    if not text:
        raise CleaningError("Missing quantity")
    try:
        value = float(text)
    except ValueError:
        raise CleaningError("Invalid quantity") from None
    if value <= 0 or not value.is_integer():
        raise CleaningError("Zero or negative quantity")
    return int(value)


def parse_discount(text: str) -> float:
    text = text.strip()
    if not text:
        return 0.0
    if text.endswith("%"):
        return float(text[:-1]) / 100
    value = float(text)
    return value / 100 if value > 1 else value


def clean(rows: list[dict[str, str]]) -> tuple[list[Order], Counter, Counter]:
    """Return cleaned orders, a counter of fixes applied and a counter of dropped rows."""
    fixes: Counter = Counter()
    dropped: Counter = Counter()
    seen_ids: set[str] = set()
    orders: list[Order] = []

    for raw in rows:
        row = {k.strip(): (v or "") for k, v in raw.items()}
        order_id = row["Order ID"].strip()

        if order_id in seen_ids:
            dropped["Duplicate order ID"] += 1
            continue
        seen_ids.add(order_id)

        row_fixes: list[str] = []
        try:
            order_date = parse_date(row["Order Date"])
            if not row["Order Date"].strip()[:4].isdigit() or "/" in row["Order Date"]:
                row_fixes.append("Dates converted to ISO format")

            region = REGION_LOOKUP.get(row["Region"].strip().casefold())
            if region is None:
                raise CleaningError("Unknown region")
            if region != row["Region"]:
                row_fixes.append("Region names standardised")

            product = PRODUCT_LOOKUP.get(row["Product"].strip().casefold())
            if product is None:
                raise CleaningError("Unknown product")
            if product != row["Product"]:
                row_fixes.append("Product names standardised")

            quantity = parse_quantity(row["Qty"])
            if str(quantity) != row["Qty"]:
                row_fixes.append("Quantities converted to whole numbers")

            unit_price = parse_price(row["Unit Price"])
            if any(ch in row["Unit Price"] for ch in "$,") or "USD" in row["Unit Price"].upper():
                row_fixes.append("Currency symbols removed from prices")

            try:
                discount = parse_discount(row["Discount"])
            except ValueError:
                raise CleaningError("Invalid discount") from None
            if not row["Discount"].strip():
                row_fixes.append("Blank discounts set to 0%")
            elif "%" in row["Discount"] or float(row["Discount"]) > 1:
                row_fixes.append("Percent discounts converted to decimals")

            customer = row["Customer"].strip()
            if not customer:
                customer = "Unknown"
                row_fixes.append("Missing customers filled as 'Unknown'")
        except CleaningError as exc:
            dropped[str(exc)] += 1
            continue

        fixes.update(row_fixes)

        orders.append(Order(order_id, order_date, region, row["Sales Rep"].strip(), product,
                            PRODUCT_CATEGORIES[product], quantity, unit_price, discount, customer))

    orders.sort(key=lambda o: (o.order_date, o.order_id))
    return orders, fixes, dropped


# ---------------------------------------------------------------------------
# Workbook
# ---------------------------------------------------------------------------

NAVY = "1F4E78"
LIGHT = "DDEBF7"
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
SECTION_FONT = Font(bold=True, size=12, color=NAVY)
TOTAL_FONT = Font(bold=True)
TOTAL_BORDER = Border(top=Side(style="thin", color=NAVY))
MONEY = '"$"#,##0.00'
MONEY0 = '"$"#,##0'

DATA_SHEET = "Clean Data"
DATA_COLUMNS = [
    # header, width, number format
    ("Order ID", 11, None),
    ("Order Date", 12, "yyyy-mm-dd"),
    ("Region", 9, None),
    ("Sales Rep", 15, None),
    ("Product", 24, None),
    ("Category", 13, None),
    ("Quantity", 10, "0"),
    ("Unit Price", 12, MONEY),
    ("Discount", 10, "0%"),
    ("Revenue", 13, MONEY),
    ("Customer", 24, None),
]


def style_header(cells) -> None:
    for cell in cells:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_data_sheet(wb: Workbook, orders: list[Order]) -> int:
    """Write cleaned rows; returns the last data row number."""
    ws = wb.create_sheet(DATA_SHEET)
    ws.append([c[0] for c in DATA_COLUMNS])
    for r, o in enumerate(orders, start=2):
        ws.append([o.order_id, o.order_date, o.region, o.sales_rep, o.product, o.category,
                   o.quantity, o.unit_price, o.discount,
                   f"=ROUND(G{r}*H{r}*(1-I{r}),2)",  # Revenue is a live formula
                   o.customer])
    last = len(orders) + 1

    for idx, (_, width, fmt) in enumerate(DATA_COLUMNS, start=1):
        letter = get_column_letter(idx)
        ws.column_dimensions[letter].width = width
        if fmt:
            for (cell,) in ws.iter_rows(min_row=2, max_row=last, min_col=idx, max_col=idx):
                cell.number_format = fmt

    table = Table(displayName="SalesData", ref=f"A1:{get_column_letter(len(DATA_COLUMNS))}{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "A2"

    # Highlight heavy discounts and the top 10% of orders by revenue.
    ws.conditional_formatting.add(
        f"I2:I{last}",
        CellIsRule(operator="greaterThanOrEqual", formula=["0.2"],
                   fill=PatternFill("solid", bgColor="FCE4D6"), font=Font(color="C65911")),
    )
    top_rule = Rule(type="top10", rank=10, percent=True,
                    dxf=DifferentialStyle(fill=PatternFill("solid", bgColor="C6EFCE"),
                                          font=Font(color="006100", bold=True)))
    ws.conditional_formatting.add(f"J2:J{last}", top_rule)
    return last


def write_summary_sheet(wb: Workbook, orders: list[Order], last: int, source: str) -> None:
    ws = wb.active
    ws.title = "Summary"
    ws.sheet_view.showGridLines = False

    d = f"'{DATA_SHEET}'!"
    col = {
        "id": f"{d}$A$2:$A${last}", "date": f"{d}$B$2:$B${last}", "region": f"{d}$C$2:$C${last}",
        "product": f"{d}$E$2:$E${last}", "qty": f"{d}$G$2:$G${last}",
        "discount": f"{d}$I$2:$I${last}", "revenue": f"{d}$J$2:$J${last}",
    }

    ws["A1"] = "Sales Report"
    ws["A1"].font = Font(bold=True, size=18, color=NAVY)
    first, final = orders[0].order_date, orders[-1].order_date
    ws["A2"] = (f"Period {first:%d %b %Y} - {final:%d %b %Y}  |  Source: {source}  |  "
                f"All figures are live formulas over the '{DATA_SHEET}' sheet.")
    ws["A2"].font = Font(italic=True, color="595959")

    # KPI cards ------------------------------------------------------------
    kpis = [
        ("Total Revenue", f"=SUM({col['revenue']})", MONEY0),
        ("Orders", f"=COUNTA({col['id']})", "#,##0"),
        ("Units Sold", f"=SUM({col['qty']})", "#,##0"),
        ("Avg Order Value", "=IFERROR(A5/B5,0)", MONEY),
        ("Avg Discount", f"=AVERAGE({col['discount']})", "0.0%"),
    ]
    for i, (label, formula, fmt) in enumerate(kpis, start=1):
        head = ws.cell(row=4, column=i, value=label)
        val = ws.cell(row=5, column=i, value=formula)
        head.font = Font(bold=True, color="595959", size=9)
        head.fill = PatternFill("solid", fgColor=LIGHT)
        head.alignment = Alignment(horizontal="center")
        val.font = Font(bold=True, size=14, color=NAVY)
        val.fill = PatternFill("solid", fgColor=LIGHT)
        val.alignment = Alignment(horizontal="center")
        val.number_format = fmt
    ws.row_dimensions[5].height = 24

    def section(row: int, title: str, headers: list[str]) -> None:
        ws.cell(row=row, column=1, value=title).font = SECTION_FONT
        for i, h in enumerate(headers, start=1):
            ws.cell(row=row + 1, column=i, value=h)
        style_header(ws[row + 1][: len(headers)])

    def total_row(row: int, first_row: int, cols: dict[int, str]) -> None:
        ws.cell(row=row, column=1, value="Total")
        for c, fmt in cols.items():
            letter = get_column_letter(c)
            cell = ws.cell(row=row, column=c, value=f"=SUM({letter}{first_row}:{letter}{row - 1})")
            cell.number_format = fmt
        for c in range(1, max(cols) + 1):
            ws.cell(row=row, column=c).font = TOTAL_FONT
            ws.cell(row=row, column=c).border = TOTAL_BORDER

    # Revenue by region ------------------------------------------------------
    section(7, "Revenue by Region", ["Region", "Orders", "Units", "Revenue", "Share"])
    r0 = 9
    for i, region in enumerate(REGIONS):
        r = r0 + i
        ws.cell(row=r, column=1, value=region)
        ws.cell(row=r, column=2, value=f"=COUNTIFS({col['region']},A{r})").number_format = "#,##0"
        ws.cell(row=r, column=3, value=f"=SUMIFS({col['qty']},{col['region']},A{r})").number_format = "#,##0"
        ws.cell(row=r, column=4, value=f"=SUMIFS({col['revenue']},{col['region']},A{r})").number_format = MONEY0
        ws.cell(row=r, column=5, value=f"=IFERROR(D{r}/$A$5,0)").number_format = "0.0%"
    region_last = r0 + len(REGIONS) - 1
    total_row(region_last + 1, r0, {2: "#,##0", 3: "#,##0", 4: MONEY0, 5: "0.0%"})
    ws.conditional_formatting.add(f"D{r0}:D{region_last}",
                                  DataBarRule(start_type="num", start_value=0, end_type="max",
                                              color="5B9BD5"))

    # Monthly revenue --------------------------------------------------------
    months = sorted({o.order_date.replace(day=1) for o in orders})
    m_title = region_last + 3
    section(m_title, "Monthly Revenue", ["Month", "Orders", "Units", "Revenue", "vs Prev Month"])
    m0 = m_title + 2
    for i, month in enumerate(months):
        r = m0 + i
        ws.cell(row=r, column=1, value=month).number_format = "mmm yyyy"
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="left")
        window = (f"{col['date']},\">=\"&A{r},"
                  f"{col['date']},\"<\"&DATE(YEAR(A{r}),MONTH(A{r})+1,1)")
        ws.cell(row=r, column=2, value=f"=COUNTIFS({window})").number_format = "#,##0"
        ws.cell(row=r, column=3, value=f"=SUMIFS({col['qty']},{window})").number_format = "#,##0"
        ws.cell(row=r, column=4, value=f"=SUMIFS({col['revenue']},{window})").number_format = MONEY0
        growth = ws.cell(row=r, column=5, value=f"=IFERROR(D{r}/D{r - 1}-1,\"\")" if i else "-")
        growth.number_format = '+0.0%;-0.0%;0.0%'
        growth.alignment = Alignment(horizontal="right")
    m_last = m0 + len(months) - 1
    total_row(m_last + 1, m0, {2: "#,##0", 3: "#,##0", 4: MONEY0})
    ws.conditional_formatting.add(f"D{m0}:D{m_last}",
                                  ColorScaleRule(start_type="min", start_color="F8696B",
                                                 mid_type="percentile", mid_value=50, mid_color="FFEB84",
                                                 end_type="max", end_color="63BE7B"))
    ws.conditional_formatting.add(f"E{m0 + 1}:E{m_last}",
                                  CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000")))
    ws.conditional_formatting.add(f"E{m0 + 1}:E{m_last}",
                                  CellIsRule(operator="greaterThan", formula=["0"], font=Font(color="00703C")))

    # Revenue by product -----------------------------------------------------
    p_title = m_last + 3
    section(p_title, "Revenue by Product", ["Product", "Category", "Orders", "Units", "Revenue"])
    p0 = p_title + 2
    for i, product in enumerate(PRODUCT_CATEGORIES):
        r = p0 + i
        ws.cell(row=r, column=1, value=product)
        ws.cell(row=r, column=2, value=PRODUCT_CATEGORIES[product])
        ws.cell(row=r, column=3, value=f"=COUNTIFS({col['product']},A{r})").number_format = "#,##0"
        ws.cell(row=r, column=4, value=f"=SUMIFS({col['qty']},{col['product']},A{r})").number_format = "#,##0"
        ws.cell(row=r, column=5, value=f"=SUMIFS({col['revenue']},{col['product']},A{r})").number_format = MONEY0
    p_last = p0 + len(PRODUCT_CATEGORIES) - 1
    total_row(p_last + 1, p0, {3: "#,##0", 4: "#,##0", 5: MONEY0})
    ws.conditional_formatting.add(f"E{p0}:E{p_last}",
                                  DataBarRule(start_type="num", start_value=0, end_type="max",
                                              color="70AD47"))

    for letter, width in zip("ABCDE", (24, 14, 14, 16, 14)):
        ws.column_dimensions[letter].width = width

    # Native Excel charts ----------------------------------------------------
    bar = BarChart()
    bar.type = "col"
    bar.title = "Revenue by Region"
    bar.style = 10
    bar.legend = None
    bar.add_data(Reference(ws, min_col=4, min_row=r0 - 1, max_row=region_last), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=region_last))
    bar.y_axis.number_format = MONEY0
    bar.height, bar.width = 7.5, 14
    ws.add_chart(bar, "G4")

    line = LineChart()
    line.title = "Monthly Revenue"
    line.style = 12
    line.legend = None
    line.add_data(Reference(ws, min_col=4, min_row=m0 - 1, max_row=m_last), titles_from_data=True)
    line.set_categories(Reference(ws, min_col=1, min_row=m0, max_row=m_last))
    line.series[0].marker.symbol = "circle"
    line.series[0].smooth = False
    line.x_axis.number_format = "mmm"
    line.y_axis.number_format = MONEY0
    line.height, line.width = 7.5, 14
    ws.add_chart(line, "G20")

    prod = BarChart()
    prod.type = "bar"
    prod.title = "Revenue by Product"
    prod.style = 10
    prod.legend = None
    prod.add_data(Reference(ws, min_col=5, min_row=p0 - 1, max_row=p_last), titles_from_data=True)
    prod.set_categories(Reference(ws, min_col=1, min_row=p0, max_row=p_last))
    prod.x_axis.scaling.orientation = "maxMin"  # keep table order top-to-bottom
    prod.y_axis.number_format = MONEY0
    prod.height, prod.width = 7.5, 14
    ws.add_chart(prod, "G36")

    # openpyxl 3.1 hides chart axes unless told otherwise.
    for chart in (bar, line, prod):
        chart.x_axis.delete = False
        chart.y_axis.delete = False

    ws.freeze_panes = "A3"


def write_log_sheet(wb: Workbook, raw_count: int, clean_count: int,
                    fixes: Counter, dropped: Counter) -> None:
    ws = wb.create_sheet("Cleaning Log")
    ws.append(["Step", "Rows"])
    style_header(ws[1])
    ws.append(["Rows in raw file", raw_count])
    for reason, n in sorted(dropped.items(), key=lambda kv: -kv[1]):
        ws.append([f"Dropped: {reason}", -n])
    ws.append(["Rows in clean data", clean_count])
    ws[ws.max_row][0].font = TOTAL_FONT
    ws[ws.max_row][1].font = TOTAL_FONT
    ws.append([])
    ws.append(["Fix applied (rows kept)", "Rows"])
    style_header(ws[ws.max_row])
    for fix, n in sorted(fixes.items(), key=lambda kv: -kv[1]):
        ws.append([fix, n])
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 10


def excel_round(value: float) -> float:
    """Round half away from zero to 2 dp, like Excel's ROUND (Python's round() differs)."""
    return float(Decimal(repr(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def build_report(input_path: Path, output_path: Path) -> dict:
    with input_path.open(newline="", encoding="utf-8-sig") as fh:
        rows = list(csv.DictReader(fh))
    orders, fixes, dropped = clean(rows)
    if not orders:
        raise SystemExit("No valid rows after cleaning - nothing to report.")

    wb = Workbook()
    last = write_data_sheet(wb, orders)
    write_summary_sheet(wb, orders, last, input_path.name)
    write_log_sheet(wb, len(rows), len(orders), fixes, dropped)
    wb.calculation = CalcProperties(fullCalcOnLoad=True)  # Excel recalculates on open

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

    revenue_by_region: dict[str, float] = defaultdict(float)
    for o in orders:
        revenue_by_region[o.region] += excel_round(o.quantity * o.unit_price * (1 - o.discount))
    return {"raw": len(rows), "clean": len(orders), "fixes": fixes, "dropped": dropped,
            "revenue_by_region": dict(revenue_by_region)}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Clean a messy sales CSV into an Excel report.")
    parser.add_argument("-i", "--input", type=Path, default=Path("sample_data/sales_raw.csv"))
    parser.add_argument("-o", "--output", type=Path, default=Path("output/sales_report.xlsx"))
    args = parser.parse_args(argv)

    if not args.input.exists():
        parser.error(f"input file not found: {args.input}")

    stats = build_report(args.input, args.output)
    print(f"Read {stats['raw']} raw rows -> {stats['clean']} clean rows")
    for reason, n in stats["dropped"].most_common():
        print(f"  dropped {n:>3}  {reason}")
    for fix, n in stats["fixes"].most_common():
        print(f"  fixed   {n:>3}  {fix}")
    total = sum(stats["revenue_by_region"].values())
    print(f"Total revenue (check value): ${total:,.2f}")
    for region in REGIONS:
        print(f"  {region:<6} ${stats['revenue_by_region'].get(region, 0):,.2f}")
    print(f"Report written to {args.output.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
