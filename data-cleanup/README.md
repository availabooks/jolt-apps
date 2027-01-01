# Data Cleanup

Checks a block of data for common problems: extra spaces, numbers stored as text, blank rows, duplicate rows and values that don't match their column. Most problems are fixed with one click, and every fix can be undone.

## First steps

1. Open your workbook. On Excel's **Home** tab, click **Run** to open JET.
2. Paste `code@joltautomations/data-cleanup` into **Enter a code** and click the play button. The first time, check what it may do and click **Approve & run**.
3. Select your data, or click any one cell inside it.
4. Click **Check the selection**. You'll see the block it checked (for example `Sheet1!A1:F250 · 250 rows × 6 columns`) and a list of problems with a count for each.
5. Click **Fix** or **Remove** next to a problem to fix it, or **Select them** to see the cells.

## Which data it checks

- If you select one cell, it checks the block of filled cells around it (what Ctrl+A selects in Excel).
- If you select a range, it checks that range. If you select whole columns or rows, it keeps only the part that has data.
- Up to 300,000 cells at a time.

**First row is headers**: Data Cleanup guesses this for you. It's ticked when the first row is all text and some row below has a number. Change it if the guess is wrong, and the data is checked again. A header row is never treated as a number, a blank row, a duplicate or an odd value, though its extra spaces are still fixed.

## What it finds

| Problem | What it finds | Button |
| --- | --- | --- |
| **Extra spaces** | Spaces at the start or end, two or more spaces in a row, tabs, and non-breaking spaces (often pasted from web pages). They make lookups and matches fail. The fix trims the ends and turns each run of spaces into one space. Line breaks you typed in a cell (Alt+Enter) are kept. | **Fix** |
| **Numbers stored as text** | Text that looks like a number, such as `1,234.50`, `$99`, `(42)`, `-3.5` or `12%`, so SUM and charts ignore it. The fix turns it into a real number. Percentages get the `0%` format, amounts with `$`, `€`, `£` or `¥` get a currency format, and the rest get General. Values with a leading zero, like `00123` (IDs, ZIP codes), are left alone. | **Fix** |
| **Blank rows** | Completely empty rows inside the data. A row with formulas in it is never counted, even when the formulas show nothing. They break sorting, filtering and PivotTables. | **Remove** |
| **Duplicate rows** | Rows that repeat an earlier row, ignoring upper and lower case and extra spaces. The first copy is kept. | **Remove** |
| **Odd values in a column** | Text in a mostly-number column, or numbers in a mostly-text column, when the odd ones are 20% or less of the column. Text that "Numbers stored as text" would fix counts as a number here. | **Select them** |

A check mark means no problems of that kind were found.

**Select them** selects the odd cells so you can check them by hand. It selects up to 200 at a time.

## What it changes in your workbook

- **Fix** changes only cells with typed-in values, never cells with formulas. A row with a formula in it is never removed as a blank row or a duplicate.
- Before each fix, the data is read again, so the fix matches what's in the sheet now.
- **Remove** works inside the checked block only. The rows below move up within the block, and empty rows are left at the bottom of the block. Nothing outside the block moves. Number formats move with their rows, but cell formatting such as fill colour stays where it is.
- **Convert to table** turns the block into an Excel Table, with filter buttons and banded rows, using your **First row is headers** setting.

## Undo

After a fix, an **Undo** button appears with the fix's name, for example **Undo "Extra spaces"**. It puts back the values, formulas and number formats that fix changed. Click it again to undo the fix before, and so on.

- Fixes are undone newest first. The last 20 fixes can be undone while Data Cleanup is open.
- Undo puts back what the cells held before the fix, so undo before you change those cells yourself.
- **Convert to table** isn't covered. To undo it, use **Table Design** > **Convert to Range** in Excel.

## Tips

- Data Cleanup keeps a running count of the cells and rows it has fixed, shown at the bottom of the panel.
- After **Check again**, the list shows the current state of the data.

## Privacy

Nothing leaves your computer. Data Cleanup has no network access. It reads and changes your workbook only in Excel.

## Help

Questions, problems or ideas: https://github.com/availabooks/jolt-apps/issues
