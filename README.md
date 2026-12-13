# Excel Report Automation

A Python script that turns a messy sales CSV export into a clean, formula-driven Excel
report - the kind of weekly or monthly report that is often rebuilt by hand.

Run it once and you get a workbook with a cleaned data table, a summary sheet built from
live Excel formulas, native charts, conditional formatting and a log of every fix applied.
Because the summary uses real formulas, the report stays correct if someone edits the data
in Excel afterwards.

## Before and after

**Before** - `sample_data/sales_raw.csv` (500 rows, synthetic, generated with a fixed seed):

```
Order ID,Order Date,Region,Sales Rep,Product,Qty,Unit Price,Discount,Customer
SO-10001,2025-09-01,E.,Casey Patel,27in monitor,1,$285.60,10%,Acme Consulting
SO-10002,23/10/2025, East,Casey Patel,27in Monitor,2,272.81,15%,Blue Harbor Consulting
SO-10004,2025/01/08,EAST,Jordan Kim,Mechanical Keyboard,5,USD 92.26,,Silverline Supplies
SO-10005,08/08/2025,NORTH,Alex Morgan,  Ergonomic Chair , 1.0 ,USD 343.00,0.10,Blue Harbor Studio
SO-10006,"Dec 23, 2025",south,Chris Diaz,Standing Desk,2,519.69,0,Silverline Logistics
```

Problems in the raw file: four different date formats, inconsistent region spellings
(`E.`, ` East`, `EAST`), product names in mixed case with stray spaces, prices with `$`,
`USD` and thousands separators, discounts as `10%`, `0.10` or blank, quantities like
` 1.0 `, missing values, negative quantities and duplicated orders.

**After** - `output/sales_report.xlsx`:

| Order ID | Order Date | Region | Product         | Category    | Quantity | Unit Price | Discount | Revenue   |
|----------|------------|--------|-----------------|-------------|---------:|-----------:|---------:|----------:|
| SO-10004 | 2025-01-08 | East   | Mechanical Keyboard | Accessories | 5    | $92.26     | 0%       | =formula  |
| SO-10005 | 2025-08-08 | North  | Ergonomic Chair | Office      | 1        | $343.00    | 10%      | =formula  |
| SO-10001 | 2025-09-01 | East   | 27in Monitor    | Displays    | 1        | $285.60    | 10%      | =formula  |

Result of the sample run: **500 raw rows -> 459 clean rows** (12 duplicates and 29
unrepairable rows removed), with every change recorded on the *Cleaning Log* sheet.

## What the workbook contains

| Sheet            | Contents |
|------------------|----------|
| **Summary**      | KPI cards (total revenue, orders, units, average order value, average discount); revenue by region, by month and by product, all calculated with `SUMIFS` / `COUNTIFS` / `SUM` formulas; month-over-month change; three native Excel charts (column, line, bar); data bars and a colour scale |
| **Clean Data**   | Cleaned rows as a styled Excel table with filters and a frozen header. `Category` is looked up from the product name, `Revenue` is a live formula (`=ROUND(Qty*Price*(1-Discount),2)`). Discounts of 20%+ and the top 10% of orders by revenue are highlighted |
| **Cleaning Log** | Rows dropped (and why) and fixes applied (and how many rows) |

Example summary formula:

```
=SUMIFS('Clean Data'!$J$2:$J$460, 'Clean Data'!$C$2:$C$460, A9)
```

## Quick start

Requires Python 3.10+.

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS / Linux
source .venv/bin/activate

pip install -r requirements.txt

# Optional: regenerate the synthetic input (same seed -> same file)
python generate_sample_data.py --rows 488 --seed 42

# Build the report
python build_report.py --input sample_data/sales_raw.csv --output output/sales_report.xlsx
```

Example console output:

```
Read 500 raw rows -> 459 clean rows
  dropped  12  Duplicate order ID
  dropped  10  Missing or invalid unit price
  dropped  10  Missing quantity
  dropped   5  Missing order date
  dropped   4  Zero or negative quantity
  fixed   374  Region names standardised
  fixed   355  Dates converted to ISO format
  ...
Total revenue (check value): $335,648.07
```

The workbook is saved without cached formula results and is flagged to recalculate when
opened, so open it in Excel, LibreOffice or Google Sheets to see the numbers.
Some file previewers that do not calculate formulas will show empty summary cells.

## Project structure

```
excel-report-automation/
├── build_report.py           # cleaning + workbook generation
├── generate_sample_data.py   # synthetic messy CSV generator (seeded)
├── requirements.txt
├── sample_data/
│   └── sales_raw.csv         # 500-row messy input
├── output/
│   └── sales_report.xlsx     # generated sample report
└── LICENSE
```

## Adapting it to your data

- Column names and cleaning rules live in `clean()` and the small `parse_*` helpers.
- Reference data (products, categories, regions, accepted date formats) is defined at the
  top of `build_report.py`.
- Summary tables are built in `write_summary_sheet()`; add a section by copying one of the
  existing blocks.

All data in this repository is synthetic. Names of customers and sales reps are invented.

## License

MIT - see [LICENSE](LICENSE).

---

Need something similar? I take freelance work.
