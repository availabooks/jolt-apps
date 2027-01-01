# Workbook Map

A searchable list of everything in your workbook: sheets (hidden ones too), tables, PivotTables, charts and named ranges. Click anything to go to it, or add a Contents sheet with a link to every sheet.

## First steps

1. Open your workbook. On Excel's **Home** tab, click **Run** to open JET.
2. Paste `code@joltautomations/workbook-map` into **Enter a code** and click the play button. The first time, check what it may do and click **Approve & run**.
3. The list fills in by itself. The line at the top counts your sheets, tables, PivotTables, charts and named ranges.
4. Click a sheet, table, PivotTable, chart or name to go straight to it.

## What you see

| Part | What it shows | What a click does |
| --- | --- | --- |
| **Sheets** | Each sheet's name and size, such as `A1:H200 · 200 rows × 8 columns`, or "empty" | Goes to the sheet and selects its first cell with data |
| Tables, PivotTables, charts | Listed under the sheet they're on | Selects the table or PivotTable, or picks the chart |
| **Named ranges** | Each name and what it refers to. A name that belongs to one sheet says so, for example "(Budget only)" | Selects the range the name refers to |

- The sheet you're on is highlighted, and the highlight follows you as you switch sheets.
- The size of a sheet counts only cells with something in them. Cells that only have formatting are ignored.
- Hidden names are not listed.

## Search

Type in **Search sheets, tables, charts and names** to narrow the list. It matches, ignoring case:

- sheet names (a matching sheet keeps everything on it),
- the names of tables, PivotTables and charts,
- named ranges by their name or by what they refer to, so you can search for a sheet name or a cell address.

## Hidden sheets

Hidden sheets are listed and counted, but you can't click their name. Click **Unhide** next to the sheet (or **Unhide (very hidden)** for a sheet hidden so it doesn't show in Excel's Unhide list). The sheet becomes visible and Workbook Map takes you to it.

## Contents sheet

Click **Create Contents sheet** to add a sheet called "Contents" at the front of the workbook. It has one row for each sheet, with these columns:

- **Sheet**: a link that takes you to the sheet
- **Used range**, **Rows** and **Columns**
- **Tables**: the names of the tables on it
- **Charts** and **PivotTables**: how many there are
- **Notes**: "Hidden sheet" or "Very hidden sheet" when it applies

If there is already a sheet called "Contents", Workbook Map asks first. Choose **Replace** to delete it and make a new one, or **Keep** to add a second one called "Contents (2)" (or the next free number).

The Contents sheet doesn't update by itself. When you add or rename sheets, create it again.

## What it changes in your workbook

Nothing, unless you click **Create Contents sheet** or **Unhide**. Workbook Map has no Undo button. To remove a Contents sheet, delete the sheet. To hide a sheet again, use Excel's **Hide**.

## Tips

- The list refreshes by itself when sheets are added or removed. If something looks out of date (for example after you add a table or a chart), click **Refresh**.
- Some named ranges hold a formula or a number instead of a range. Clicking one shows a message saying so.

## Privacy

Nothing leaves your computer. Workbook Map has no network access. It only reads your workbook, in Excel.

## Help

Questions, problems or ideas: https://github.com/availabooks/jolt-apps/issues
