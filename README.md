# JOLT example apps

Three small, complete Excel apps built with [JOLT](https://jolt.technologylearningcompany.com/). Each one is a few hundred lines of plain JavaScript and HTML, with no build step. They're published on [JAM](https://jolt.technologylearningcompany.com/jam/), the JOLT app market.

| App | Install code | What it does |
| --- | --- | --- |
| [Data Cleanup](data-cleanup/) | `jam:jolt/data-cleanup` | Finds problems in a block of data and fixes each with one click, with Undo: extra spaces, numbers stored as text, blank and duplicate rows, and values that don't fit their column. |
| [Workbook Map](workbook-map/) | `jam:jolt/workbook-map` | Lists every sheet (hidden ones too), table, PivotTable, chart and named range, so you can click to any of them. It can also add a Contents sheet of links. |
| [Formula Audit](formula-audit/) | `jam:jolt/formula-audit` | Finds error values, formulas that break the pattern around them, numbers typed into formulas, links to other files and volatile functions, and can write a report sheet. |
| [R for Excel](r/) (preview) | not yet published | Runs R ([webR](https://docs.r-wasm.org/webr/)) on data from the workbook. It builds a prompt that tells your AI assistant about your data, runs the R code the AI writes, and writes the tables and plots back to sheets. Each analysis has its own tab, and you can download one as a file and import it into another workbook. |
| [SQL for Excel](sql/) (preview) | not yet published | Runs SQL (PostgreSQL, through [PGlite](https://pglite.dev)) on the workbook's tables. Its data model finds every Excel Table, detects keys and relationships from `_id` columns, and draws them as a diagram you can rearrange. It builds a prompt that tells your AI assistant about the whole model, runs the SQL the AI writes, shows the AI's explanation of how the query works, and writes the results back to sheets. Each query has its own tab, any tab can open in a window of its own, and every tab shares the same imported data. The data can be downloaded as a PostgreSQL .sql file, such a file loaded into new sheets or for one session, tables only in the database saved to sheets, everything exported and imported as CSV files with a metadata.json, and the whole database saved and restored as a compressed .sql.gz or an exact PGlite snapshot. A Metadata sheet can hold the model's types, keys and references, so they're read rather than guessed. |
| [Datasets](data/) (preview) | not yet published | Lists datasets to practise with. Click one to read its description, then import it: each table goes on a sheet of its own as an Excel Table, with its numbers, dates and text kept as they should be. A checkbox deletes the workbook's other sheets first. |

## Try one

1. Install JOLT or JET in Excel. See [Install](https://jolt.technologylearningcompany.com/docs/install.html).
2. Open JET with the **Run** button on the Home tab.
3. Paste an install code into **Enter a code** and click the play button.
4. Optionally, click **Review with your AI** to have your own AI assistant check the code first.
5. Click **Approve & run**.

## Make your own

Each folder is a complete JOLT project:

| File | What's in it |
| --- | --- |
| `jolt.json` | Name, version, description, permissions, and where to start |
| `index.html` | The page: one element that the app fills in |
| `styles.css` | The look, using JET's theme colours so dark mode works |
| `main.js` | The UI (built with [VanJS](https://vanjs.org/), which JOLT bundles) and every call to Excel, through `jolt.run` |
| `analyze.js` | The logic, as pure functions that are easy to read and test |

R for Excel uses `data.js` and `prompt.js` for its pure logic instead of `analyze.js`. It also has:
- `rsession.js`, which starts and runs R;
- `jolt.R`, the R helpers, including `excel_out()`;
- `popout.js`, which moves any tab into a window of its own (the same module as SQL for Excel's);
- `vendor/webr.mjs`, webR's loader, copied in because installed apps can't import code from other sites.

SQL for Excel keeps its pure logic in `data.js`, `model.js` and `prompt.js`. It also has:
- `modelview.js`, the Data model tab;
- `diagram.js`, the diagram of tables and relationships;
- `popout.js`, which moves any tab into a window of its own;
- `dump.js`, which writes and reads database files (.sql dumps);
- `metadata.js`, which keeps the data model on a Metadata sheet in the workbook;
- `export.js` and `zip.js`, which export the data as CSV files and a metadata.json in a .zip, and import them;
- `excel.js`, its Office calls;
- `db.js`, which runs PostgreSQL in a web worker;
- `vendor/pglite-worker.js`, PGlite bundled into one file. `sql/HANDOFF.md` says how to rebuild it.

Datasets is in a repo of its own, [availabooks/data](https://github.com/availabooks/data), along with its datasets. Its README says how to add one.

To build on one:
1. Open JADE in Excel (**Build** on the Home tab) and start a project.
2. Copy the folder's files in, then change them.
3. With VS Code and JUICE, open the folder and run "JUICE: Connect to Office".

To publish your version on JAM, change `id` in `jolt.json` to `<your GitHub name>/<app>` and follow [Publish your own app](https://jolt.technologylearningcompany.com/jam/#publish-your-own-app).

These apps are maintained in the JOLT repository and copied here for each release. Please report issues here.
