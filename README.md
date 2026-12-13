# Monthly sales report that cleans itself (Excel)

![Report](docs/report.png)

Paste in a messy monthly sales export. The workbook cleans it and builds a one-page report. No macros, no links, no add-ins.

**The data is made up.** It is a made-up wholesale distributor with five depots. Two months of sales (October and November 2026), 2,367 exported lines, with errors planted on purpose so the cleaning could be checked line by line.

## The problem it solves

Many small businesses export sales from an old accounting system and spend a day each month fixing the file before they can trust it. In this export:

- dates come in four formats, and some are not real dates (for example 31/11/2026);
- amounts and quantities are saved as text ("KES 12,500.00", "12 pcs");
- the same branch, customer and product is spelled many ways;
- credit notes are negative lines;
- some lines are exported twice.

## How to use it

1. Paste the new export into the Raw_export tab (columns A to H).
2. On the Report tab, type any date in the month you want.
3. Read the Checks tab. It lists what was left out and why, and which new spellings to add.
4. Add each new spelling to the Lookups tab and its rows join the report.

## What the report shows

Net sales, gross sales, returns, invoices, average invoice and change on last month. A sentence that names the best branch and product. Net sales by day and by category, a branch table with last month and change, top 8 products, top 5 customers and payment methods.

## What the cleaning did to the made-up export

| Step | Rows |
|---|---|
| Rows in the export | 2,367 |
| Used in the report | 2,194 |
| Left out: duplicates | 84 |
| Left out: date missing or not real | 38 |
| Left out: amount missing | 29 |
| Left out: branch not in Lookups | 7 |
| Left out: product not in Lookups | 15 |
| Kept, with a new customer name to check | 77 |

Different branch spellings fell from 49 to 5, and product spellings from 104 to 17. Adding the 5 unmapped values to Lookups brought 22 more rows into the report with no formula changes.

SUM on the raw Amount column gives KES 11.2 million. The cleaned total is KES 15.7 million, because SUM skips amounts saved as text and counts duplicates. The Checks tab shows this side by side.

November 2026 on the made-up data: net sales KES 8,370,015, up 13.5% on October.

![Checks tab](docs/checks.png)

## How it was checked

A separate Python script compared all 2,367 cleaned lines with the known correct answers (24,134 cleaned fields: date, invoice, branch, customer, product, category, quantity, amount, payment, type, status): 0 differences. It also compared the November totals for net sales, gross sales, returns, invoices, each branch, the top 8 products, the top 5 customers and the fix list: all matched. The workbook recalculates with 0 formula errors (72,656 formulas). Switching the month to October and adding the missing lookups were tested on a copy.

## Limits

- Up to 3,000 exported lines. The report shows up to six branches, 30 products, 40 customers, five payment methods and five product categories.
- Dates are read day first. Another date style needs one more rule on the Clean tab.
- Misspelt customer names are kept under a tidied-up spelling and flagged. The workbook does not guess which customer is meant.

Author: Victor Orebo, data analyst, Nairobi.

## Files

| File | What it is |
|---|---|
| `Self_Cleaning_Monthly_Report.xlsx` | The workbook. Paste an export into Raw_export and pick the month on Report. |
| `data/raw_export.json` | The made-up messy export (2,367 lines). |
| `data/truth.json` | The known correct answer for every line, used only to check the cleaning. |
| `data/lookup_*.csv` | The spelling tables that fill the Lookups tab. |
| `generate_data.py` | Makes the made-up export and the answers (fixed random seed). |
| `build_xlsx.py` | Builds the workbook with formulas. |
| `verify.py` | Compares every cleaned line and the report totals with the known answers. |
