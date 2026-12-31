# BRAIN-B: Automated Python Budget Tracker

A command-line program written in Python that records your income, expenses, and savings in an Excel workbook.

## What it does

When you run it, BRAIN-B shows a running total for each category, then asks which one you want to add to.

| Menu | Category | What gets saved |
|---|---|---|
| 1 | Other | Date, source, income or expense |
| 2 | Gas | Date, source, income or expense |
| 3 | School Needs | Date, source, income or expense |
| 4 | Gym | Date, source, income or expense |
| 5 | Savings Deposit | Date and amount |
| 6 | Exit | Closes the program |

A category total is its income minus its expenses. Savings deposits are subtracted from the overall total, since that money has left your wallet.

The program rejects blank sources, invalid menu choices, and amounts that are not numbers.

## Requirements

You need Python 3.8 or newer and [openpyxl](https://openpyxl.readthedocs.io/), a library that reads and writes Excel files.

## Setup

1. Clone the repository and open its folder.

   ```bash
   git clone https://github.com/YOUR_USERNAME/YOUR_REPO.git
   cd YOUR_REPO
   ```

2. Install openpyxl.

   ```bash
   pip install openpyxl
   ```

3. Create a blank workbook. Save this as `setup_sheet.py` and run it once. **It overwrites any existing `BRAIN_B_SHEET.xlsx`.**

   ```python
   from openpyxl import Workbook

   wb = Workbook()
   sheet = wb.active
   sheet.title = "Main"

   titles = {"H": "Other", "L": "Gas", "P": "School Needs",
             "T": "Gym", "X": "Savings Deposit"}
   for column, title in titles.items():
       sheet[f"{column}1"] = title

   headers = ["Date", "Source", "Income", "Expense"] * 4 + ["Date", "Deposit"]
   for column, header in enumerate(headers, start=8):  # 8 is column H
       sheet.cell(row=2, column=column, value=header)

   wb.save("BRAIN_B_SHEET.xlsx")
   ```

4. Run the tracker from the same folder.

   ```bash
   python main.py
   ```

## Workbook layout

Entries go in the `Main` sheet, starting at row 3 and ending at row 1000.

| Category | Columns |
|---|---|
| Other | H to K |
| Gas | L to O |
| School Needs | P to S |
| Gym | T to W |
| Savings Deposit | X to Y |

## Known limitations

Close the workbook before adding an entry, because Excel can block the program from saving. Negative amounts are currently accepted. Each category holds up to 998 entries.

## Planned improvements

- Merge the four repeated category functions into one
- Reject negative amounts
- Remove unused imports and the leftover debug print
