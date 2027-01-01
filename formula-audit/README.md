# Formula Audit

Finds the formulas most likely to be wrong: error values, formulas that break the pattern around them, numbers typed into formulas, links to other files and volatile functions. Click a finding to go to the cell, or write a report to a new sheet.

## First steps

1. Open your workbook. On Excel's **Home** tab, click **Run** to open JET.
2. Paste `code@joltautomations/formula-audit` into **Enter a code** and click the play button. The first time, check what it may do and click **Approve & run**.
3. Click **Scan workbook** to check every sheet, or **Scan this sheet** to check only the sheet you're on.
4. Click any finding to go to its cell.

## What it finds

| Check | What it finds |
| --- | --- |
| **Errors** | Cells showing `#REF!`, `#N/A`, `#DIV/0!` or any other error. An error that was typed in rather than calculated is marked "(typed in, not calculated)". |
| **Inconsistent formulas** | A formula that differs from the formulas on both sides of it, when those two match each other (above and below, or left and right). Often a copy-paste slip or a value someone overwrote by hand. Formulas are compared the way Excel copies them, so `=A1+1` in row 1 and `=A2+1` in row 2 count as the same. |
| **Typed-in numbers** | Numbers written into a formula, such as `=B2*1.07`. The numbers 0, 1, 2 and 100 (and 100%) are left out, because they're almost always fine. Numbers inside text in quotes, cell addresses and function names don't count. Up to five numbers are shown per cell. |
| **Links to other files** | Formulas that read from another workbook, such as `[Book.xlsx]Sheet1!A1`. |
| **Volatile functions** | Formulas using `INDIRECT`, `OFFSET`, `NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `CELL` or `INFO`. These recalculate on every change, which slows big workbooks. |

One cell can show up under more than one check.

## Working with the findings

- Each check has a box with its count. Untick a box to hide that kind of finding. Point at a box to see why that check matters.
- When findings are on more than one sheet, a list lets you pick **All sheets** or one sheet.
- The first 200 findings are listed. Click **Show more** to see the next 200.
- Each finding shows the sheet and cell, what's wrong, and the formula.

## Report sheet

Click **Write report to a sheet** to add a new sheet called "Formula Audit" (or "Formula Audit (2)" and so on, if that name is taken). It lists the findings that pass your filters (all of them, not only the ones shown on screen), with these columns: **Category**, **Sheet**, **Cell** (a link to the cell), **Detail** and **Formula**. Formulas are written as text, so the report shows them without running them.

## What it changes in your workbook

Nothing, unless you write the report. Formula Audit only reads. It never fixes or changes a formula. There's no Undo button: to remove a report, delete its sheet.

## Tips and limits

- Hidden sheets are scanned too.
- If the scan would read more than 1,000,000 cells, Formula Audit asks first, because it may take a minute or two. Click **Scan** to go ahead. Big sheets are read in parts, and the progress shows while it works.
- The findings don't update as you edit. Scan again after you make changes.
- A finding is a reason to look, not proof of a mistake. A typed-in number or a volatile function can be exactly what you meant.

## Privacy

Nothing leaves your computer. Formula Audit has no network access. It only reads your workbook, in Excel.

## Help

Questions, problems or ideas: https://github.com/availabooks/jolt-apps/issues
