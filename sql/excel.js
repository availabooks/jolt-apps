// @ts-check
import { freeSheetName, sheetName, tableSheetName } from "./data.js";

/**
 * Every call to Excel, through `jolt.run(async (context) => …)`, which is Excel.run: reading Tables and
 * ranges for the data model, and writing results to sheets.
 *
 * @typedef {import("./data.js").Grid} Grid
 * @typedef {{ kind: "table" | "range", table?: string, sheet?: string, address?: string, headers: boolean, name: string }} Source
 *   Where a model table's data is: an Excel Table (which can grow) or a fixed range.
 */

/** Larger blocks are slow to read and to import. */
export const MAX_CELLS = 2_000_000;

/** Cells read in one request: their values and number formats stay well under Excel on the web's 5 MB reply limit. */
const READ_CELLS = 50_000;

/** The block to use: the selection, or the data around the active cell when only one cell is selected. */
export async function selectedBlock() {
  /** @param {(sel: Excel.Range) => Excel.Range} pick */
  const read = (pick) =>
    jolt.run(async (context) => {
      const range = pick(context.workbook.getSelectedRange());
      range.load("address,cellCount,isNullObject");
      await context.sync();
      if (range.isNullObject) throw new Error("The selection has no data in it.");
      return { address: range.address, cells: range.cellCount };
    });
  // A whole selected column or row is mostly empty: keep only the part that has data.
  const selection = await read((sel) => sel.getIntersectionOrNullObject(sel.worksheet.getUsedRange()));
  if (selection.cells > 1) return selection;
  try {
    // One cell: use the "current region", the block of filled cells around it (Ctrl+A in Excel).
    return await read((sel) => sel.getSurroundingRegion());
  } catch {
    return read((sel) => sel.worksheet.getUsedRange());
  }
}

/** Names and full-range addresses of every Excel Table in the workbook. */
export async function readTables() {
  return jolt.run(async (context) => {
    const items = context.workbook.tables;
    items.load("items/name");
    await context.sync();
    const ranges = items.items.map((t) => t.getRange().load("address"));
    await context.sync();
    return items.items.map((t, i) => ({ name: t.name, address: ranges[i].address }));
  });
}

/** The names of every Excel Table and sheet in the workbook, lowercase, to tell which sources are gone. */
export async function workbookSources() {
  return jolt.run(async (context) => {
    const tables = context.workbook.tables.load("items/name");
    const sheets = context.workbook.worksheets.load("items/name");
    await context.sync();
    return { tables: new Set(tables.items.map((t) => t.name.toLowerCase())), sheets: new Set(sheets.items.map((s) => s.name.toLowerCase())) };
  });
}

/**
 * Read a source's values and number formats. `textColumns` picks the columns whose displayed text is also
 * needed (numbers going into text columns, so "01234" keeps its zero); only those are read, to keep it quick.
 * @param {Source} s
 * @param {(values: unknown[][], formats: string[][], headers: boolean) => number[]} [textColumns]
 * @param {(done: number, total: number) => void} [onRows] told how many rows are read after each batch
 */
export async function readRange(s, textColumns, onRows) {
  return jolt.run(async (context) => {
    let range;
    let headers = s.headers;
    if (s.kind === "table") {
      const t = context.workbook.tables.getItemOrNullObject(s.table ?? "");
      t.load("isNullObject,showHeaders");
      await context.sync();
      if (t.isNullObject) throw new Error(`There's no table called "${s.table}" any more. Remove ${s.name} from the data model.`);
      headers = t.showHeaders;
      range = t.getRange();
    } else {
      const sheet = context.workbook.worksheets.getItemOrNullObject(s.sheet ?? "");
      await context.sync();
      if (sheet.isNullObject) throw new Error(`There's no sheet called "${s.sheet}" any more. Remove ${s.name} from the data model.`);
      range = sheet.getRange(s.address);
    }
    range.load("cellCount,rowCount,columnCount,address");
    await context.sync();
    if (range.cellCount > MAX_CELLS) throw new Error(`${s.name} has ${range.cellCount.toLocaleString()} cells. The limit is ${MAX_CELLS.toLocaleString()}.`);
    const { rowCount, columnCount } = range;
    // A block of rows at a time: Excel on the web won't send much more than 5 MB in one reply.
    /** @type {unknown[][]} */
    const values = [];
    /** @type {string[][]} */
    const formats = [];
    const step = Math.max(1, Math.floor(READ_CELLS / columnCount));
    for (let r = 0; r < rowCount; r += step) {
      const part = range
        .getCell(r, 0)
        .getResizedRange(Math.min(step, rowCount - r) - 1, columnCount - 1)
        .load("values,numberFormat");
      await context.sync();
      for (const row of part.values) values.push(row);
      for (const row of /** @type {string[][]} */ (part.numberFormat)) formats.push(row);
      onRows?.(values.length, rowCount);
    }
    /** @type {string[][] | null} */
    let texts = null;
    const wanted = textColumns?.(values, formats, headers) ?? [];
    if (wanted.length) {
      const out = values.map(() => /** @type {string[]} */ ([]));
      const textStep = Math.max(1, Math.floor(READ_CELLS / wanted.length));
      for (let r = 0; r < rowCount; r += textStep) {
        const n = Math.min(textStep, rowCount - r);
        const cols = wanted.map((c) => range.getCell(r, c).getResizedRange(n - 1, 0).load("text"));
        await context.sync();
        wanted.forEach((c, i) => cols[i].text.forEach((row, k) => (out[r + k][c] = String(row[0] ?? ""))));
      }
      texts = out;
    }
    return { values, formats, texts, headers, address: range.address };
  });
}

// ---- Writing ---------------------------------------------------------------------------------------------

/** Border colour for data cells, close to Excel's own gridlines. */
const GRIDLINE = "#D9D9D9";

/**
 * Write a grid of cells with its styling, starting at `anchor`. Queues the changes; the caller syncs.
 * @param {Excel.Range} anchor top-left cell @param {Grid} grid @param {{ table?: boolean, tableName?: string }} [options]
 *   tableName: the Excel Table's name (valid and unused), instead of Excel's own (Table1…)
 */
export function putGrid(anchor, grid, options = {}) {
  if (!grid.values.length) return;
  const range = anchor.getResizedRange(grid.values.length - 1, grid.width - 1);
  range.values = grid.values;
  /** @param {import("./data.js").Mark} m */
  const area = (m) => anchor.getOffsetRange(m.row, m.col).getResizedRange(m.rows - 1, m.cols - 1);
  /** @param {Excel.Range} r @param {"EdgeTop" | "EdgeBottom" | "EdgeLeft" | "EdgeRight" | "InsideHorizontal" | "InsideVertical"} edge @param {string} color @param {"Thin" | "Medium"} [weight] */
  const line = (r, edge, color, weight = "Thin") => {
    const b = r.format.borders.getItem(edge);
    b.style = "Continuous";
    b.color = color;
    b.weight = weight;
  };
  // An Excel Table brings its own style, so the borders and header styling are only for plain ranges.
  if (!options.table) {
    // Light grey lines stand in for the gridlines our sheets hide. They go first so the header and end lines draw over them.
    for (const m of grid.marks) {
      if (m.kind !== "table") continue;
      const r = area(m);
      for (const edge of /** @type {const} */ (["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"])) line(r, edge, GRIDLINE);
    }
  }
  for (const m of grid.marks) {
    const r = area(m);
    if (m.kind === "title") r.format.font.bold = true;
    if (m.kind === "header" && !options.table) {
      r.format.font.italic = true;
      line(r, "EdgeTop", "#000000", "Medium");
      line(r, "EdgeBottom", "#000000");
    }
    if (m.kind === "end" && !options.table) line(r, "EdgeBottom", "#000000");
    if (m.kind === "text") r.format.font.name = "Consolas";
    if (m.kind === "format" && m.format) r.numberFormat = Array.from({ length: m.rows }, () => [m.format]);
    if (m.kind === "table") r.format.autofitColumns();
  }
  if (options.table) {
    const t = grid.marks.find((m) => m.kind === "table");
    if (t) {
      const table = anchor.worksheet.tables.add(area(t), true);
      if (options.tableName) table.name = options.tableName;
    }
  }
}

/** Sheets this app has made, so it can clear them before writing to them again. Kept in the workbook. */
export const madeSheets = new Set(/** @type {string[]} */ ([]));

const saveMadeSheets = () => void jolt.storage.set("madeSheets", [...madeSheets]);

export function loadMadeSheets() {
  const made = jolt.storage.get("madeSheets");
  if (Array.isArray(made)) for (const m of made) madeSheets.add(String(m));
}

/** A new, empty sheet with a free name based on `base`, activated. @param {Excel.RequestContext} context @param {string} base */
async function newSheet(context, base) {
  const sheets = context.workbook.worksheets;
  sheets.load("items/name");
  await context.sync();
  return addSheet(context, freeSheetName(base, sheets.items.map((s) => s.name)));
}

/** Add a sheet called `name` (free, and valid), without gridlines, and activate it. @param {Excel.RequestContext} context @param {string} name */
function addSheet(context, name) {
  const sheet = context.workbook.worksheets.add(name);
  sheet.showGridlines = false;
  sheet.activate();
  madeSheets.add(name);
  saveMadeSheets();
  return sheet;
}

/**
 * Write a grid to a new sheet as an Excel Table, with one name, made from `name`, for both the sheet and
 * the Table (see tableSheetName). Returns the name used.
 * @param {Grid} grid @param {string} name
 */
export async function writeTableGrid(grid, name) {
  return jolt.run(async (context) => {
    const wb = context.workbook;
    const sheets = wb.worksheets.load("items/name");
    const tables = wb.tables.load("items/name");
    const names = wb.names.load("items/name");
    await context.sync();
    const n = tableSheetName(name, [...sheets.items, ...tables.items, ...names.items].map((x) => x.name));
    putGrid(addSheet(context, n).getRange("A1"), grid, { table: true, tableName: n });
    await context.sync();
    return n;
  });
}

/**
 * Write a grid to a new sheet named after `name`, or at the selected cell (overwriting what's there).
 * @param {Grid} grid @param {"sheet" | "selection"} where @param {string} name @param {{ table?: boolean }} [options]
 */
export async function writeGrid(grid, where, name, options = {}) {
  await jolt.run(async (context) => {
    const anchor = where === "sheet" ? (await newSheet(context, name)).getRange("A1") : context.workbook.getSelectedRange().getCell(0, 0);
    putGrid(anchor, grid, options);
    await context.sync();
  });
}

/**
 * Write grids to the named sheet, stacked from A1 with a blank row between them. The sheet is made if it
 * doesn't exist; if this app made it, it's cleared first, so running again replaces the last results.
 * A sheet the user made isn't cleared.
 * @param {string} name @param {Grid[]} grids @param {{ table?: boolean }} [options]
 */
export async function writeToSheet(name, grids, options = {}) {
  const n = sheetName(name);
  await jolt.run(async (context) => {
    let sheet = context.workbook.worksheets.getItemOrNullObject(n);
    await context.sync();
    if (sheet.isNullObject) {
      sheet = context.workbook.worksheets.add(n);
      sheet.showGridlines = false;
      madeSheets.add(n);
    } else if (madeSheets.has(n)) {
      // Clear the last run's results. Tables go first: clearing their cells would leave empty tables behind.
      sheet.tables.load("items");
      await context.sync();
      for (const t of sheet.tables.items) t.delete();
      sheet.getRange().clear();
    }
    let row = 0;
    for (const grid of grids) {
      putGrid(sheet.getRange("A1").getOffsetRange(row, 0), grid, options);
      row += grid.values.length + 1;
    }
    await context.sync();
  });
  saveMadeSheets();
}

/**
 * Write a table of data to a new sheet, as an Excel Table: the header, then the rows, in batches so a big
 * table doesn't exceed what one request to Excel can carry. Each column's number format is set before its
 * values are written, so text columns ("@") keep values like 01234 as text. Returns the sheet's name.
 * @param {{ sheet: string, table: string, header: string[], rows: (string | number | boolean)[][], formats: string[], onRows?: (done: number, total: number) => void }} t
 *   table: the Excel Table's name, already valid and unused; onRows: told how many rows are written after each batch
 */
export async function writeTableSheet({ sheet, table, header, rows, formats, onRows }) {
  return jolt.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();
    const name = freeSheetName(sheet, sheets.items.map((s) => s.name));
    const ws = sheets.add(name);
    const width = header.length;
    const n = rows.length;
    ws.getRangeByIndexes(0, 0, 1, width).values = [header];
    await context.sync();
    const batch = Math.max(1, Math.floor(20_000 / Math.max(1, width)));
    for (let r = 0; r < n; r += batch) {
      const part = rows.slice(r, r + batch);
      // The formats go with each batch too: for every row at once, they alone could be more than a request can carry.
      formats.forEach((f, c) => {
        if (f && f !== "General") ws.getRangeByIndexes(1 + r, c, part.length, 1).numberFormat = part.map(() => [f]);
      });
      ws.getRangeByIndexes(1 + r, 0, part.length, width).values = part;
      await context.sync();
      onRows?.(r + part.length, n);
    }
    const t = ws.tables.add(ws.getRangeByIndexes(0, 0, n + 1, width), true);
    t.name = table;
    ws.getRangeByIndexes(0, 0, n + 1, width).format.autofitColumns();
    await context.sync();
    return name;
  });
}

/** The values of an Excel Table, header row first, or null if there's no Table of that name. @param {string} name */
export async function readTableValues(name) {
  return jolt.run(async (context) => {
    const t = context.workbook.tables.getItemOrNullObject(name);
    await context.sync();
    if (t.isNullObject) return null;
    const range = t.getRange().load("values");
    await context.sync();
    return /** @type {unknown[][]} */ (range.values);
  });
}

/**
 * Write the metadata: a title and a note at the top of its sheet, then each section as an Excel Table, side
 * by side from row 4 with a blank column between them. The sheet is the one that already holds the first
 * section's Table, or a new one (named `sheet`, or a free variation of it, so a sheet of the user's own is
 * never cleared).
 * @param {{ sheet: string, title: string, note: string, sections: { table: string, header: string[], rows: (string | number | boolean)[][] }[] }} m
 */
export async function writeMetadataSheet({ sheet, title, note, sections }) {
  await jolt.run(async (context) => {
    const existing = sections.map((s) => context.workbook.tables.getItemOrNullObject(s.table));
    await context.sync();
    const first = existing.find((t) => !t.isNullObject);
    /** @type {Excel.Worksheet} */
    let ws;
    if (!first) {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();
      ws = sheets.add(freeSheetName(sheet, sheets.items.map((s) => s.name)));
    } else {
      ws = first.worksheet;
      for (const t of existing) if (!t.isNullObject) t.delete();
      ws.getRange().clear();
    }
    ws.getRange("A1").values = [[title]];
    ws.getRange("A1").format.font.bold = true;
    ws.getRange("A2").values = [[note]];
    ws.getRange("A2").format.font.italic = true;
    let col = 0;
    for (const s of sections) {
      // An Excel Table needs a row under its header, even an empty one.
      const body = s.rows.length ? s.rows : [s.header.map(() => "")];
      const range = ws.getRangeByIndexes(3, col, body.length + 1, s.header.length);
      range.values = [s.header, ...body];
      const t = ws.tables.add(range, true);
      t.name = s.table;
      range.format.autofitColumns();
      col += s.header.length + 1;
    }
    await context.sync();
  });
}
