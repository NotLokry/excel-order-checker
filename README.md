# Excel order checker: find duplicate and broken order rows

A free Excel file that checks a list of orders before you add it up. Paste in your orders, and every row with a problem turns red, with the reason next to it. No macros, only formulas you can read.

**[Download free-order-checker.xlsx](https://github.com/NotLokry/excel-order-checker/raw/main/free-order-checker.xlsx)**

![Order list in Excel with a duplicate, an impossible date and a misspelled region marked in red](red-rows.png)

## What it finds

| Problem | Example |
|---|---|
| Duplicate order ID | The same order pasted twice |
| Date Excel can't read | `31/02/2025`, or a date stored as text |
| Region not on your list | `Nroth` instead of `North` |
| Product not on your list | A misspelled or old product name |
| Quantity that isn't a number | `3 pcs` |
| Price that isn't a number | Missing, or typed as text |
| Missing order ID | An empty cell |

The Result sheet counts each problem, says how to fix it, and shows how much money the duplicates count twice.

![Result sheet with the number of rows checked and the rows to fix](result.png)

## How to use it

1. **Lists:** type your regions and products in the yellow cells.
2. **Sales:** clear the example orders in columns A to F, then paste your own as values. You need six columns: order ID, date, region, product, quantity and unit price.
3. **Result:** see how many rows need fixing, and why.

## Do it yourself in your own sheet

You can add the main checks to any Excel sheet. Select your rows, starting at row 2, and choose Home > Conditional Formatting > New Rule > Use a formula. These examples expect order IDs in column A, dates in column B and prices in column F.

| To mark | Formula |
|---|---|
| Repeated order IDs, but not the first one | `=COUNTIF($A$2:$A2,$A2)>1` |
| Dates that are really text | `=ISTEXT($B2)` |
| Missing prices, or prices typed as text | `=NOT(ISNUMBER($F2))` |

If your Excel uses semicolons in formulas, replace the commas with semicolons.

## Good to know

- Each order ID can appear once. If your orders have several products each, give every line its own ID.
- It's best for up to a few thousand orders. The duplicate check slows down on very large files.
- It was tested with 492 made-up orders in LibreOffice, and it found all 75 bad rows. It hasn't been tested in Google Sheets.
- It was made with the help of AI tools.
- You can use and change the file for your own business.

## Monthly totals and charts

The checker finds mistakes but doesn't add up your sales. My paid template (€7) runs the same checks and adds a monthly dashboard with charts: [Excel Sales Dashboard That Catches Bad Rows](https://payhip.com/b/tqLW8).

Found a problem it misses? Open an issue and describe the row.
