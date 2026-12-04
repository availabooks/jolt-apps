// @ts-check
import van from "van";
import { convertColumn, inferSqlType, joinLinks, looksLikeHeaders, splitAddress, sqlName, sqlNames, toCSV, toFrame, uniqueNames, SQL_TYPES } from "./data.js";
import { MAX_CELLS, readRange, readTables, readTableValues, selectedBlock, workbookSources, writeMetadataSheet, writeTableSheet } from "./excel.js";
import {
  DIAGRAM_HEADER,
  DIAGRAM_TABLE,
  METADATA_HEADER,
  METADATA_SHEET,
  METADATA_TABLE,
  applyDiagram,
  applyMetadata,
  buildDiagram,
  buildMetadata,
  parseDiagram,
  parseMetadata,
} from "./metadata.js";
import { loaded, query, restoreDB, snapshotDB, startDB } from "./db.js";
import {
  autoLayout,
  BOX,
  createTableSQL,
  detectKeys,
  effectiveColumns,
  emptyModel,
  indexSQL,
  keyProblemsSQL,
  missingColumns,
  newId,
  foreignKeySQL,
  notNullSQL,
  orphanCheckSQL,
  parseModel,
  primaryKeySQL,
  queryLayout,
  quoteIdent,
  relKey,
  serializeModel,
} from "./model.js";
import { createDiagram } from "./diagram.js";
import { buildDump, columnsSQL, constraintsSQL, EXCEL_FORMATS, excelCell, excelTableName, parseDump, requalify, skipStatement, sqlFamily } from "./dump.js";
import { buildExport, datasetSize, DATASETS_URL, fkName, parseDatasets, parseExport } from "./export.js";
import { gunzip, gzip, isGzip, isTar, isZip, makeZip, readZip } from "./zip.js";
import { summarize } from "./prompt.js";
import { busy, confirmIn, downloadFile, message, off, pickFiles, plural, progress, promptIn, rowsText, work } from "./ui.js";

/**
 * The Data model tab, and the model behind it: one per workbook, shared by every query tab.
 *
 * When the app opens, every Excel Table in the workbook is added to the model and its keys are detected
 * (see model.js). The data is imported into PostgreSQL the first time a query needs it, and then reused
 * by every tab. A table is imported again only when its definition changes (a name, a type or the key),
 * or when the user clicks Reload data.
 *
 * The data can be downloaded as a database file (a .sql dump, see dump.js), and such a file loaded either
 * into new sheets as Excel Tables, or straight into the database for this session only ("file" tables).
 * Tables only in the database can be saved to sheets. The whole database can also be saved as a snapshot
 * (PGlite's data folder, with the model inside it) and restored exactly.
 *
 * The workbook can also hold the model itself, on a Metadata sheet (see metadata.js): tables it lists take
 * their names, types, keys and relationships from it instead of being guessed, and the diagram takes its
 * layout (tables' positions, links' corners and ends). Once it exists it's rewritten whenever the model or
 * the diagram changes.
 *
 * @typedef {import("./model.js").Model} Model
 * @typedef {import("./model.js").ModelTable} ModelTable
 * @typedef {import("./model.js").Relationship} Relationship
 * @typedef {import("./model.js").EffColumn} EffColumn
 * @typedef {import("./data.js").Frame} Frame
 * @typedef {import("./data.js").SqlType} SqlType
 * @typedef {import("./prompt.js").PromptModel} PromptModel
 * @typedef {{ rows: number, failures: { column: string, type: SqlType, count: number, examples: string[] }[], warnings: string[] }} ImportReport
 */

const { div, p, h2, h3, button, details, summary, input, select, option, label, span, small, table, colgroup, col, thead, tbody, tr, td, th, ul, li } = van.tags;

/** @type {Model} */
let model = emptyModel();
/** Bumped after every change to the model, so the parts of the page that show it are drawn again. */
export const modelVersion = van.state(0);
export const getModel = () => model;

/** Each table's data as last read from the workbook, by table id. For this session only. @type {Record<string, Frame>} */
const frames = {};
/** Why a table couldn't be read, by table id. @type {Record<string, string>} */
const readErrors = {};
/** What happened when each table was imported, by table id. @type {Record<string, ImportReport>} */
const reports = {};
/** Problems found when checking each relationship, by relationship id. @type {Record<string, string>} */
const relProblems = {};
/** The relationships and tables the last check covered, so it's only run again when they change. */
let checked = "";

/** The state of the imported data, shown on every tab. */
export const dataStatus = van.state(/** @type {{ at: Date | null, tables: number, rows: number }} */ ({ at: null, tables: 0, rows: 0 }));
/** PostgreSQL's version once it has started, like "18.3". */
export const pgVersion = van.state("");

/** @type {import("./diagram.js").Selection} */
const initialSelection = null;
const selected = van.state(initialSelection);

// ---- Saving ----------------------------------------------------------------------------------------------

/** @type {ReturnType<typeof setTimeout> | undefined} */
let saveTimer;

/**
 * Redraw what shows the model and save it in the workbook: soon, so dragging doesn't save on every move, or
 * straight away (`now`) after a big change like clearing the model or loading a file.
 */
function changed({ now = false } = {}) {
  modelVersion.val++;
  diagram?.render();
  clearTimeout(saveTimer);
  const store = () => void jolt.storage.set("model", JSON.parse(JSON.stringify(model)));
  if (now) store();
  else saveTimer = setTimeout(store, 400);
  if (model.metadataSheet) {
    clearTimeout(metadataTimer);
    metadataTimer = setTimeout(() => void syncMetadata(), 1500);
  }
}

// ---- The Metadata sheet ----------------------------------------------------------------------------------

/** @type {ReturnType<typeof setTimeout> | undefined} */
let metadataTimer;
/** The metadata and layout rows last written to (or read from) the sheet, so it's only written when they change. */
let lastMetadata = "";

/** The model's metadata rows and the diagram's layout rows. */
const metadataRows = () => ({ columns: buildMetadata(model, columnsOf), diagram: buildDiagram(model, columnsOf) });

/**
 * Write the model and the diagram's layout to the Metadata sheet, if they've changed since it was last
 * written or read (or always, with `force`).
 * @param {boolean} [force]
 */
async function syncMetadata(force = false) {
  clearTimeout(metadataTimer);
  metadataTimer = undefined;
  const rows = metadataRows();
  const signature = JSON.stringify(rows);
  if (!force && signature === lastMetadata) return;
  try {
    await writeMetadataSheet({
      sheet: METADATA_SHEET,
      title: "SQL for Excel data model",
      note: "SQL for Excel reads this sheet when it opens: each table listed takes its SQL names, types, keys and references from the first table, and its place in the diagram (and its links' corners and ends) from the second. It's rewritten when you change the data model or the diagram in the app.",
      sections: [
        { table: METADATA_TABLE, header: METADATA_HEADER, rows: rows.columns },
        { table: DIAGRAM_TABLE, header: DIAGRAM_HEADER, rows: rows.diagram },
      ],
    });
    lastMetadata = signature;
  } catch (e) {
    jolt.notify(`Couldn't update the Metadata sheet: ${message(e)}`, "error");
  }
}

/** Write a change still waiting to be written, before the sheet is read again. */
async function flushMetadata() {
  if (metadataTimer !== undefined) await syncMetadata();
}

/** Read the Metadata sheet, or null if the workbook has none (or it isn't readable as metadata). */
async function readMetadata() {
  const values = await readTableValues(METADATA_TABLE).catch(() => null);
  return values ? parseMetadata(values) : null;
}

/** Read the diagram's layout from the Metadata sheet, or null if it has none. */
async function readDiagramLayout() {
  const values = await readTableValues(DIAGRAM_TABLE).catch(() => null);
  return values ? parseDiagram(values) : null;
}

/** Read the model saved in the workbook. */
export function loadModel() {
  const saved = jolt.storage.get("model");
  try {
    model = saved ? parseModel(/** @type {object} */ (saved)) : emptyModel();
  } catch {
    model = emptyModel();
  }
  modelVersion.val++;
}

// ---- Reading the workbook --------------------------------------------------------------------------------

/**
 * The columns whose displayed text is needed: numbers that will be imported into a text column, so a zip
 * code like 01234 keeps its leading zero.
 * @param {ModelTable} t @param {unknown[][]} values @param {string[][]} formats @param {boolean} headers
 */
function textColumnsFor(t, values, formats, headers) {
  const width = values.reduce((w, r) => Math.max(w, r.length), 0);
  const labels = Array.from({ length: width }, (_, c) => (headers ? String(values[0]?.[c] ?? "").trim() : ""));
  const keys = uniqueNames(labels.map((l, c) => l || `V${c + 1}`));
  const body = headers ? values.slice(1) : values;
  const wanted = [];
  for (let c = 0; c < width; c++) {
    const cells = body.map((r) => r[c]);
    if (!cells.some((v) => typeof v === "number")) continue;
    const type = t.columns[keys[c]]?.type ?? inferSqlType(cells, (headers ? formats.slice(1) : formats).map((r) => r?.[c] ?? "General"));
    if (type === "text") wanted.push(c);
  }
  return wanted;
}

/**
 * Read one table's data from the workbook. Problems are kept in readErrors and shown on the table.
 * @param {ModelTable} t @param {(done: number, total: number) => void} [onRows] told how many rows are read, a batch at a time
 */
async function readFrame(t, onRows) {
  // A table loaded from a database file isn't in the workbook: its data came with the file.
  if (t.kind === "file") return;
  try {
    const r = await readRange({ ...t }, (values, formats, headers) => textColumnsFor(t, values, formats, headers), onRows);
    const frame = toFrame(r.values, { formats: r.formats, texts: r.texts, headers: r.headers });
    if (!frame.rows) throw new Error(`${t.name} has no rows of data.`);
    frames[t.id] = frame;
    delete readErrors[t.id];
    if (t.kind === "range") t.missing = false;
  } catch (e) {
    readErrors[t.id] = message(e);
    // A table gone from the workbook keeps its last data, which is still in the database (see ensureData).
    if (/no (table|sheet) called/.test(message(e))) t.missing = true;
    else delete frames[t.id];
  }
}

/** Mark the tables whose Excel Table or sheet is gone from the workbook, and those that are back. */
async function markMissing() {
  const { tables, sheets } = await workbookSources();
  for (const t of model.tables) {
    if (t.kind === "table") t.missing = !tables.has((t.table ?? "").toLowerCase());
    else if (t.kind === "range") t.missing = !sheets.has((t.sheet ?? "").toLowerCase());
  }
}

/** The diagram's width in diagram units at about 80% zoom, so a new layout is readable without much zooming. */
const layoutWidth = () => (diagram?.element.clientWidth || 340) / 0.8;

/** How many columns a table has, for laying out the diagram. @param {ModelTable} t */
const columnCount = (t) => frames[t.id]?.columns.length ?? t.fileColumns?.length ?? Math.max(1, new Set([...Object.keys(t.columns), ...t.primaryKey]).size);

/**
 * Add every Excel Table that isn't in the model yet, detect its keys and relationships, and read every
 * table's data again. Tables already in the model keep the user's choices. Returns the tables added.
 *
 * After the user has cleared the model, Tables are only added when asked: `force` (Find tables) adds them
 * all and turns automatic adding back on; `only` adds just the named Excel Tables (lowercase).
 * @param {{ force?: boolean, only?: Set<string> | null }} [options]
 */
export async function discover({ force = false, only = null } = {}) {
  if (force) delete model.noDiscover;
  await flushMetadata();
  // The metadata's own Table isn't data.
  const ours = new Set([METADATA_TABLE.toLowerCase(), DIAGRAM_TABLE.toLowerCase()]);
  const found = (await readTables().catch(() => /** @type {{ name: string, address: string }[]} */ ([]))).filter((f) => !ours.has(f.name.toLowerCase()));
  // A cleared model ignores the Metadata sheet too, until Find tables. Adding just some Tables doesn't need it.
  const meta = only || model.noDiscover ? null : await readMetadata();
  const known = new Map(model.tables.filter((t) => t.kind === "table").map((t) => [(t.table ?? "").toLowerCase(), t]));
  /** @type {ModelTable[]} */
  const added = [];
  for (const f of found) {
    const t = known.get(f.name.toLowerCase());
    if (t) {
      t.missing = false;
      t.table = f.name;
      continue;
    }
    if (only ? !only.has(f.name.toLowerCase()) : model.noDiscover) continue;
    const name = uniqueNames([...model.tables.map((x) => x.name), sqlName(f.name, "table")]).at(-1) ?? "table";
    const nt = /** @type {ModelTable} */ ({ id: newId(), name, kind: "table", table: f.name, headers: true, columns: {}, primaryKey: [], keySource: "auto", notes: [] });
    model.tables.push(nt);
    added.push(nt);
  }
  // Ranges the metadata lists are part of the model too.
  for (const mt of meta?.tables ?? []) {
    const m = /^(.+)!([A-Z]+\d+(?::[A-Z]+\d+)?)$/i.exec(mt.source);
    if (!m || model.tables.some((t) => t.kind === "range" && `${t.sheet}!${t.address}`.toLowerCase() === mt.source.toLowerCase())) continue;
    const nt = /** @type {ModelTable} */ ({ id: newId(), name: mt.name, kind: "range", sheet: m[1].replace(/^'|'$/g, ""), address: m[2], headers: true, columns: {}, primaryKey: [], keySource: "user", notes: [] });
    model.tables.push(nt);
    added.push(nt);
  }
  const names = new Set(found.map((f) => f.name.toLowerCase()));
  for (const t of model.tables) if (t.kind === "table" && !names.has((t.table ?? "").toLowerCase())) t.missing = true;
  const toRead = model.tables.filter((t) => !t.missing && t.kind !== "file");
  for (const [i, t] of toRead.entries()) {
    if (busy.val) {
      busy.val = `Reading ${t.name}…`;
      progress.val = { done: i, total: toRead.length, unit: "Table" };
    }
    await readFrame(t, (done, total) => busy.val && (busy.val = rowsText(`Reading ${t.name}`, done, total)));
  }
  progress.val = null;
  // Tables in the Metadata sheet take everything from it; only the others are guessed at.
  const covered = meta ? applyMetadata(model, meta) : new Set();
  // The diagram's layout too, so tables it places aren't laid out again.
  const layout = meta ? await readDiagramLayout() : null;
  if (layout) applyDiagram(model, layout, columnsOf);
  if (meta) {
    model.metadataSheet = true;
    lastMetadata = JSON.stringify(metadataRows());
  } else if (!only && !model.noDiscover && model.metadataSheet) {
    // The sheet was deleted: stop writing it.
    delete model.metadataSheet;
  }
  const guess = added.filter((t) => !covered.has(t.id));
  if (guess.length) detectKeys(model, frames, new Set(guess.map((t) => t.id)));
  autoLayout(model, columnCount, { width: layoutWidth() });
  if (added.length && added.length === model.tables.length) needsFit = true;
  // What the Metadata sheet set, or new tables, are saved at once, in case the panel closes straight away.
  changed({ now: !!meta || added.length > 0 });
  requestAnimationFrame(fitWhenShown);
  return added;
}

// ---- Importing into PostgreSQL ---------------------------------------------------------------------------

/** The key's column names. @param {ModelTable} t @param {EffColumn[]} cols */
const keyNames = (t, cols) => t.primaryKey.map((k) => cols.find((c) => c.key === k)?.name).filter((n) => n !== undefined);

/**
 * Make sure every table in the model is in PostgreSQL with its current definition, importing those that
 * aren't, and check the keys and relationships. Data already imported is reused.
 * @param {(status: string) => void} [status]
 */
export async function ensureData(status = (m) => (busy.val = m)) {
  status("Starting PostgreSQL…");
  pgVersion.val = await startDB();
  const present = model.tables.filter((t) => !t.missing);
  // Tables removed from the model, or renamed, go first. A table gone from the workbook keeps its data until
  // it's removed from the model, so it can still be saved to sheets or downloaded.
  for (const [id, l] of [...loaded]) {
    const t = model.tables.find((x) => x.id === id);
    if (t && t.name === l.name) continue;
    await query(`DROP TABLE IF EXISTS ${quoteIdent(l.name)} CASCADE`);
    loaded.delete(id);
  }
  /** @param {ModelTable} t @param {EffColumn[]} cols */
  const fingerprintOf = (t, cols) => JSON.stringify([t.name, cols.map((c) => [c.name, c.type, !!c.notNull]), keyNames(t, cols)]);
  // Tables from a database file are already in PostgreSQL, or can't be until the file is loaded again. Of
  // the rest, only those not read yet, or changed since they were imported, need work: they're counted first,
  // so the progress bar counts just them.
  const todo = present.filter((t) => t.kind !== "file" && (!frames[t.id] || loaded.get(t.id)?.fingerprint !== fingerprintOf(t, effectiveColumns(t, frames[t.id]))));
  /** @param {ModelTable} t */
  const reading = (t) => (/** @type {number} */ done, /** @type {number} */ total) => status(rowsText(`Reading ${t.name}`, done, total));
  let imported = 0;
  for (const [i, t] of todo.entries()) {
    progress.val = { done: i, total: todo.length, unit: "Table" };
    if (!frames[t.id]) {
      status(`Reading ${t.name}…`);
      await readFrame(t, reading(t));
    }
    let frame = frames[t.id];
    if (!frame) continue;
    let cols = effectiveColumns(t, frame);
    const fingerprint = fingerprintOf(t, cols);
    if (loaded.get(t.id)?.fingerprint === fingerprint) continue;
    // A column changed to text needs the cells' displayed text, which is only read when it's needed.
    if (cols.some((c) => c.type === "text" && !c.column.texts && c.column.cells.some((v) => typeof v === "number"))) {
      status(`Reading ${t.name}…`);
      await readFrame(t, reading(t));
      frame = frames[t.id];
      if (!frame) continue;
      cols = effectiveColumns(t, frame);
    }
    status(`Importing ${t.name} (${plural(frame.rows, "row")})…`);
    await importTable(t, frame, cols);
    loaded.set(t.id, { name: t.name, fingerprint });
    imported++;
  }
  progress.val = null;
  const scope = JSON.stringify([model.relationships.map((r) => [r.id, relKey(r)]), [...loaded.values()].map((l) => l.fingerprint)]);
  if (imported || scope !== checked) {
    status("Checking relationships…");
    await checkRelationships();
    checked = scope;
  }
  if (imported) setStatus();
  changed();
}

/** Show how much data is in the database now. */
function setStatus() {
  const tables = model.tables.filter((t) => loaded.has(t.id));
  dataStatus.val = { at: new Date(), tables: tables.length, rows: tables.reduce((n, t) => n + (reports[t.id]?.rows ?? 0), 0) };
}

/** @param {ModelTable} t @param {Frame} frame @param {EffColumn[]} cols */
async function importTable(t, frame, cols) {
  const converted = cols.map((c) => convertColumn(c.column, c.type));
  const name = quoteIdent(t.name);
  await query(`DROP TABLE IF EXISTS ${name} CASCADE`);
  await query(createTableSQL(t.name, cols));
  if (frame.rows) await query(`COPY ${name} FROM '/dev/blob' (FORMAT csv)`, toCSV(converted.map((c) => c.values)));
  const warnings = [];
  const key = keyNames(t, cols);
  if (key.length) {
    try {
      await query(primaryKeySQL(t.name, key));
    } catch {
      const r = await query(keyProblemsSQL(t.name, key)).catch(() => null);
      const [repeated, blank] = /** @type {number[]} */ (r?.rows[0] ?? [0, 0]);
      const parts = [repeated ? `${plural(Number(repeated), "key value")} appear more than once` : "", blank ? `${plural(Number(blank), "row")} have a blank key` : ""].filter(Boolean);
      warnings.push(`The primary key (${key.join(", ")}) isn't unique${parts.length ? `: ${parts.join(", and ")}` : ""}. It wasn't added in PostgreSQL, but the data was imported.`);
    }
  }
  // NOT NULL goes on after the data, like the key, so blanks are reported rather than stopping the import.
  for (const c of cols) {
    if (!c.notNull || key.includes(c.name)) continue;
    try {
      await query(notNullSQL(t.name, c.name));
    } catch {
      warnings.push(`${c.name} should have no blanks (NOT NULL), but some cells are blank, so it wasn't enforced.`);
    }
  }
  reports[t.id] = {
    rows: frame.rows,
    failures: converted.map((c, i) => ({ column: cols[i].name, type: cols[i].type, count: c.failures, examples: c.examples })).filter((f) => f.count),
    warnings,
  };
}

/** Index each foreign key, and count the rows whose reference has no match. */
async function checkRelationships() {
  for (const k of Object.keys(relProblems)) delete relProblems[k];
  // The foreign keys this app adds to tables from the workbook go first, so deleted or changed relationships
  // don't leave theirs behind. Tables loaded from a file keep the foreign keys the file gave them.
  const workbook = new Set(model.tables.filter((t) => t.kind !== "file" && loaded.has(t.id)).map((t) => loaded.get(t.id)?.name));
  const before = await query(constraintsSQL("public"));
  for (const c of before.rows) {
    if (c[1] === "f" && workbook.has(String(c[0]))) await query(`ALTER TABLE ${quoteIdent(String(c[0]))} DROP CONSTRAINT IF EXISTS ${quoteIdent(String(c[6]))}`).catch(() => {});
  }
  /** Foreign keys PostgreSQL has now: "table:col,col>table". */
  const have = new Set(before.rows.filter((c) => c[1] === "f" && !workbook.has(String(c[0]))).map((c) => `${c[0]}:${String(c[2]).split("\u001f")}>${c[3]}`));
  for (const r of model.relationships) {
    const from = model.tables.find((t) => t.id === r.from.table);
    const to = model.tables.find((t) => t.id === r.to.table);
    if (!from || !to || !loaded.has(from.id) || !loaded.has(to.id) || !frames[from.id] || !frames[to.id]) continue;
    const fc = effectiveColumns(from, frames[from.id]);
    const tc = effectiveColumns(to, frames[to.id]);
    const fromCols = r.from.columns.map((k) => fc.find((c) => c.key === k));
    const toCols = r.to.columns.map((k) => tc.find((c) => c.key === k));
    if (fromCols.some((c) => !c) || toCols.some((c) => !c)) {
      relProblems[r.id] = "Some of its columns are no longer in the data.";
      continue;
    }
    const f = /** @type {EffColumn[]} */ (fromCols);
    const t = /** @type {EffColumn[]} */ (toCols);
    await query(indexSQL(from.name, f.map((c) => c.name))).catch(() => {});
    let orphans = 0;
    try {
      const res = await query(orphanCheckSQL(from.name, f.map((c) => c.name), to.name, t.map((c) => c.name)));
      orphans = Number(res.rows[0]?.[0] ?? 0);
      if (orphans) relProblems[r.id] = `${plural(orphans, "row")} of ${from.name} ${orphans === 1 ? "has" : "have"} a ${f.map((c) => c.name).join(", ")} with no match in ${to.name}.`;
    } catch {
      const pairs = f.map((c, i) => `${from.name}.${c.name} (${c.type}) and ${to.name}.${t[i].name} (${t[i].type})`).join("; ");
      relProblems[r.id] = `PostgreSQL can't compare ${pairs}. Give both columns the same type.`;
      continue;
    }
    // The relationship as a foreign key in PostgreSQL too. With unmatched rows it's NOT VALID: those rows
    // stay, and only new or changed rows are checked.
    if (have.has(`${from.name}:${f.map((c) => c.name)}>${to.name}`)) continue;
    try {
      await query(foreignKeySQL(from.name, f.map((c) => c.name), to.name, t.map((c) => c.name), orphans === 0));
    } catch {
      const note = `It isn't a foreign key in PostgreSQL, because ${to.name} has no primary key on ${t.map((c) => c.name).join(", ")} there (its key values may repeat).`;
      relProblems[r.id] = relProblems[r.id] ? `${relProblems[r.id]} ${note}` : note;
    }
  }
}

/** The database was restarted, so nothing is imported any more. */
export function forgetData() {
  dataStatus.val = { at: null, tables: 0, rows: 0 };
  checked = "";
  // Tables from a database file only lived in the database.
  for (const t of model.tables) {
    if (t.kind !== "file") continue;
    delete frames[t.id];
    delete reports[t.id];
  }
  changed();
}

/** Read every table from the workbook again and import it again, so edits in the workbook are included. */
export async function reloadData() {
  await work("Reading the workbook…", async () => {
    await discover();
    for (const l of loaded.values()) l.fingerprint = "";
    await ensureData();
    jolt.notify(`Reloaded ${plural(dataStatus.val.tables, "table")} from the workbook.`, "success");
  });
}

// ---- The model for prompts -------------------------------------------------------------------------------

const SAMPLE_ROWS = 5;

/** The data model as the AI prompt describes it. @param {boolean} includeSample */
export function promptModel(includeSample) {
  /** @type {PromptModel} */
  const out = { tables: [], relationships: [] };
  /** @param {string} id @param {string[]} keys */
  const colNames = (id, keys) => {
    const t = model.tables.find((x) => x.id === id);
    const cols = t && frames[t.id] ? effectiveColumns(t, frames[t.id]) : [];
    return keys.map((k) => cols.find((c) => c.key === k)?.name ?? k);
  };
  /** @param {string} id */
  const tableName = (id) => model.tables.find((x) => x.id === id)?.name ?? "?";
  for (const t of model.tables) {
    const frame = frames[t.id];
    if (t.missing || !frame) continue;
    const cols = effectiveColumns(t, frame);
    const values = cols.map((c) => convertColumn(c.column, c.type).values);
    /** @type {Map<string, string>} */
    const refs = new Map();
    for (const r of model.relationships.filter((x) => x.from.table === t.id)) {
      const target = colNames(r.to.table, r.to.columns);
      r.from.columns.forEach((k, i) => refs.set(k, `${tableName(r.to.table)}.${target[i]}`));
    }
    const report = reports[t.id];
    const notes = [
      ...(report?.failures ?? []).map((f) => `${plural(f.count, "value")} in ${f.column} couldn't be read as ${f.type} and ${f.count === 1 ? "is" : "are"} NULL (for example "${f.examples[0]}").`),
      ...(report?.warnings ?? []),
      ...model.relationships.filter((r) => r.from.table === t.id && relProblems[r.id]).map((r) => relProblems[r.id]),
    ];
    out.tables.push({
      name: t.name,
      where: whereFrom(t),
      rows: frame.rows,
      columns: cols.map((c, i) => ({ name: c.name, label: c.label, type: c.column.declared ?? c.type, key: t.primaryKey.includes(c.key), refs: refs.get(c.key) ?? "", summary: summarize(values[i], c.type) })),
      sample: includeSample ? Array.from({ length: Math.min(SAMPLE_ROWS, frame.rows) }, (_, r) => values.map((v) => v[r] ?? "NULL")) : null,
      notes,
    });
  }
  for (const r of model.relationships) {
    const from = colNames(r.from.table, r.from.columns);
    const to = colNames(r.to.table, r.to.columns);
    const one = from.length === 1;
    out.relationships.push(
      `${tableName(r.from.table)}.${one ? from[0] : `(${from.join(", ")})`} → ${tableName(r.to.table)}.${one ? to[0] : `(${to.join(", ")})`}: each row of ${tableName(r.from.table)} refers to at most one row of ${tableName(r.to.table)}; a row of ${tableName(r.to.table)} can have many rows of ${tableName(r.from.table)}, or none.`,
    );
  }
  return out;
}

/** Where a table's data comes from, in words. @param {ModelTable} t */
const whereFrom = (t) =>
  t.kind === "table" ? `Excel Table ${t.table}` : t.kind === "range" ? `range ${t.sheet}!${t.address}` : `the database file ${t.file}, for this session only`;

// ---- Changing the model ----------------------------------------------------------------------------------

/** @param {string} id */
const tableById = (id) => model.tables.find((t) => t.id === id);

/** The columns to show for a table: from its data, or what the model remembers when it can't be read. @param {ModelTable} t */
function columnsOf(t) {
  const frame = frames[t.id];
  if (frame) return effectiveColumns(t, frame);
  if (t.fileColumns) {
    return t.fileColumns.map((c) => {
      const type = sqlFamily(c.type);
      return { key: c.name, label: c.name, name: c.name, type, auto: true, inferred: type, column: { key: c.name, label: c.name, name: c.name, inferred: type, cells: [], texts: null, declared: c.type } };
    });
  }
  const keys = [...new Set([...t.primaryKey, ...Object.keys(t.columns)])];
  return keys.map((k) => ({ key: k, label: k, name: t.columns[k]?.name ?? sqlName(k, "column"), type: t.columns[k]?.type ?? /** @type {SqlType} */ ("text"), auto: !t.columns[k]?.type, inferred: /** @type {SqlType} */ ("text"), column: { key: k, label: k, name: k, inferred: /** @type {SqlType} */ ("text"), cells: [], texts: null } }));
}

/** Set the primary key, removing relationships that pointed at the old one. @param {ModelTable} t @param {string[]} key */
function setKey(t, key) {
  const order = columnsOf(t).map((c) => c.key);
  t.primaryKey = order.filter((k) => key.includes(k));
  t.keySource = "user";
  const before = model.relationships.length;
  model.relationships = model.relationships.filter((r) => r.to.table !== t.id || (r.to.columns.length === t.primaryKey.length && r.to.columns.every((k) => t.primaryKey.includes(k))));
  const removed = before - model.relationships.length;
  if (removed) jolt.notify(`Removed ${plural(removed, "relationship")} that pointed at the old key of ${t.name}.`, "info");
  changed();
}

/**
 * Relate a column to another table's key. For a key of several columns, the other columns are matched by name.
 * @param {{ table: string, column: string }} from @param {{ table: string, column?: string }} to the key column dropped on, if any
 */
function relate(from, to) {
  const source = tableById(from.table);
  const target = tableById(to.table);
  if (!source || !target) return;
  if (!target.primaryKey.length) return jolt.notify(`${target.name} has no primary key yet. Select it and tick Key for its key column, then try again.`, "info");
  if (to.column && !target.primaryKey.includes(to.column)) return jolt.notify(`Relationships point at a primary key. Drop onto a key column of ${target.name} (marked 🔑).`, "info");
  const mine = columnsOf(source);
  const theirs = columnsOf(target);
  const anchor = to.column ?? target.primaryKey[0];
  /** @type {string[]} */
  const columns = [];
  for (const k of target.primaryKey) {
    if (k === anchor) columns.push(from.column);
    else {
      const name = theirs.find((c) => c.key === k)?.name;
      const match = mine.find((c) => c.name === name && c.key !== from.column);
      if (!match) return jolt.notify(`${target.name}'s key has several columns. ${source.name} needs a column named ${name} for it too.`, "info");
      columns.push(match.key);
    }
  }
  const rel = { from: { table: source.id, columns }, to: { table: target.id, columns: [...target.primaryKey] } };
  const existing = model.relationships.find((r) => relKey(r) === relKey(rel));
  if (existing) {
    selected.val = { kind: "relationship", id: existing.id };
    diagram?.render();
    return;
  }
  // A column refers to one table at a time.
  model.relationships = model.relationships.filter((r) => !(r.from.table === source.id && r.from.columns.some((k) => columns.includes(k))));
  model.dismissed = model.dismissed.filter((k) => k !== relKey(rel));
  const r = { id: newId(), ...rel, source: /** @type {const} */ ("user"), corners: [] };
  model.relationships.push(r);
  selected.val = { kind: "relationship", id: r.id };
  changed();
}

/** @param {Relationship} r */
function deleteRelationship(r) {
  model.relationships = model.relationships.filter((x) => x.id !== r.id);
  if (r.source === "auto") model.dismissed.push(relKey(r));
  if (selected.val?.id === r.id) selected.val = null;
  changed();
}

/** @param {ModelTable} t */
async function removeTable(t) {
  const ok = await confirmIn(
    modelDoc(),
    t.kind === "file"
      ? `Remove ${t.name} from the data model? It was loaded from ${t.file}; load the file again to get it back.`
      : `Remove ${t.name} from the data model? The data stays in the workbook.${t.kind === "table" && !t.missing && !model.noDiscover ? " Excel Tables are added again when the app next opens, or when you click Find tables." : ""}`,
    { title: "Remove table", ok: "Remove" },
  );
  if (!ok) return;
  model.tables = model.tables.filter((x) => x.id !== t.id);
  model.relationships = model.relationships.filter((r) => r.from.table !== t.id && r.to.table !== t.id);
  delete frames[t.id];
  selected.val = null;
  changed();
}

async function addSelectedRange() {
  await work("Reading the selection…", async () => {
    const block = await selectedBlock();
    const inTable = (await readTables()).find((t) => t.address === block.address);
    if (inTable) {
      const known = model.tables.find((t) => t.kind === "table" && t.table?.toLowerCase() === inTable.name.toLowerCase());
      if (known) {
        selected.val = { kind: "table", id: known.id };
        diagram?.reveal(known.id);
        diagram?.render();
        return jolt.notify(`The selection is the Excel Table ${inTable.name}, which is already in the model as ${known.name}.`, "info");
      }
      return void (await discover());
    }
    const [sheet, address] = splitAddress(block.address);
    const name = uniqueNames([...model.tables.map((t) => t.name), sqlName(sheet, "range")]).at(-1) ?? "range";
    const probe = await readRange({ kind: "range", sheet, address, headers: false, name });
    /** @type {ModelTable} */
    const t = { id: newId(), name, kind: "range", sheet, address, headers: looksLikeHeaders(probe.values), columns: {}, primaryKey: [], keySource: "auto", notes: [] };
    model.tables.push(t);
    await readFrame(t);
    detectKeys(model, frames, new Set([t.id]));
    autoLayout(model, columnCount, { width: layoutWidth() });
    selected.val = { kind: "table", id: t.id };
    changed();
    diagram?.reveal(t.id);
    jolt.notify(`Added ${sheet}!${address} as ${name}. A range doesn't grow: rows typed below it aren't included. An Excel Table (Ctrl+T) does grow.`, "success");
  });
}

/** @param {ModelTable | null} t null for every table */
async function redetect(t) {
  const what = t ? t.name : "every table";
  const ok = await confirmIn(modelDoc(), `Detect the primary key and relationships of ${what} again from the column names and data? Keys and relationships you set for ${t ? "it" : "them"} are replaced. Relationships you drew yourself are kept.`, {
    title: "Re-detect keys",
    ok: "Re-detect",
  });
  if (!ok) return;
  detectKeys(model, frames, t ? new Set([t.id]) : undefined, { redo: true });
  changed();
}

async function arrange() {
  const ok = await confirmIn(modelDoc(), "Arrange every table again? Corners you added to lines are removed.", { title: "Auto-arrange", ok: "Arrange" });
  if (!ok) return;
  autoLayout(model, columnCount, { all: true, width: layoutWidth() });
  for (const r of model.relationships) r.corners = [];
  changed();
  diagram?.fit();
}

// ---- Database files --------------------------------------------------------------------------------------

/** The schema a database file is loaded into first, so its tables can't clash with the model's. */
const LOAD = "sfe_load";

/** Columns are joined by this character in the constraint listings (see constraintsSQL). */
const SEP = "\u001f";

/** The first line of a statement that isn't a comment, shortened, to name it in a message. @param {string} sql */
const firstLine = (sql) => {
  const line = sql.split("\n").find((l) => l.trim() && !l.trim().startsWith("--"))?.trim() ?? sql.trim();
  return line.length > 70 ? `${line.slice(0, 69)}…` : line;
};

/** Say which of the model's tables aren't in the database, and why, so a download doesn't leave them out unnoticed. */
function warnLeftOut() {
  const out = model.tables.filter((t) => !loaded.has(t.id));
  if (!out.length) return;
  /** @param {ModelTable} t */
  const why = (t) => (t.missing ? "it's no longer in the workbook" : t.kind === "file" ? `${t.file} needs to be imported again` : (readErrors[t.id] ?? "it couldn't be read"));
  jolt.notify(`Left out of the download: ${out.map((t) => `${t.name} (${why(t)})`).join("; ")}.`, "error");
}

/**
 * The data in the database: every table in the model, imported first if it isn't yet, with its columns'
 * types, its primary key, its rows (as text), and the relationships as foreign keys.
 * @returns {Promise<{ tables: import("./dump.js").DumpTable[], foreignKeys: import("./dump.js").DumpForeignKey[] }>}
 */
async function collectDatabase() {
  await ensureData();
  warnLeftOut();
  const tables = model.tables.filter((t) => loaded.has(t.id));
  if (!tables.length) throw new Error("There's no data to download yet. Add tables to the data model first.");
  busy.val = "Writing the database file…";
  const cols = await query(columnsSQL("public"));
  const cons = await query(constraintsSQL("public"));
  /** @type {import("./dump.js").DumpTable[]} */
  const out = [];
  for (const [i, t] of tables.entries()) {
    busy.val = `Reading ${t.name} from the database…`;
    progress.val = { done: i, total: tables.length, unit: "Table" };
    const columns = cols.rows.filter((r) => r[0] === t.name).map((r) => ({ name: String(r[1]), type: String(r[2]), notNull: r[3] === true }));
    if (!columns.length) continue;
    // As text, exactly as PostgreSQL writes each value.
    const data = await query(`SELECT ${columns.map((c) => `${quoteIdent(c.name)}::text`).join(", ")} FROM ${quoteIdent(t.name)}`);
    const pk = cons.rows.find((r) => r[0] === t.name && r[1] === "p");
    out.push({ name: t.name, columns, rows: /** @type {(string | null)[][]} */ (data.rows), primaryKey: pk ? String(pk[2]).split(SEP) : [] });
  }
  progress.val = null;
  busy.val = "Writing the database file…";
  const names = new Set(out.map((t) => t.name));
  /** @type {import("./dump.js").DumpForeignKey[]} */
  const foreignKeys = [];
  const seen = new Set();
  // Foreign keys PostgreSQL already has (tables loaded from a file), then the model's relationships.
  for (const r of cons.rows) {
    if (r[1] !== "f" || r[5] !== "public" || !names.has(String(r[0])) || !names.has(String(r[3]))) continue;
    const f = { table: String(r[0]), columns: String(r[2]).split(SEP), refTable: String(r[3]), refColumns: String(r[4]).split(SEP), valid: r[7] !== false };
    seen.add(`${f.table}:${f.columns}>${f.refTable}`);
    foreignKeys.push(f);
  }
  for (const r of model.relationships) {
    const from = tableById(r.from.table);
    const to = tableById(r.to.table);
    if (!from || !to || !names.has(from.name) || !names.has(to.name)) continue;
    // Columns PostgreSQL can't compare can't have a foreign key between them.
    if (relProblems[r.id]?.startsWith("PostgreSQL can't compare")) continue;
    const fc = columnsOf(from);
    const tc = columnsOf(to);
    const f = {
      table: from.name,
      columns: r.from.columns.map((k) => fc.find((c) => c.key === k)?.name ?? k),
      refTable: to.name,
      refColumns: r.to.columns.map((k) => tc.find((c) => c.key === k)?.name ?? k),
      valid: !relProblems[r.id],
    };
    const k = `${f.table}:${f.columns}>${f.refTable}`;
    // A foreign key needs the other table's key to be unique, which the dump only promises if it has that primary key.
    const target = out.find((x) => x.name === to.name);
    if (seen.has(k) || !target || target.primaryKey.join(SEP) !== f.refColumns.join(SEP)) continue;
    seen.add(k);
    foreignKeys.push(f);
  }
  return { tables: out, foreignKeys };
}

/** The data as a database file (.sql). @returns {Promise<string>} */
export async function databaseDump() {
  return buildDump({ version: pgVersion.val, made: new Date(), ...(await collectDatabase()) });
}

// ---- CSV export ------------------------------------------------------------------------------------------

/**
 * The data as an export: a CSV file for each table, and metadata.json with the types, keys, foreign keys
 * and the diagram's layout (see export.js).
 * @returns {Promise<{ name: string, text: string }[]>}
 */
export async function exportFiles() {
  const data = await collectDatabase();
  busy.val = "Writing the files…";
  /** @type {import("./export.js").Layout} */
  const layout = { tables: {}, links: {} };
  for (const t of model.tables) if (t.x !== undefined && t.y !== undefined) layout.tables[t.name] = { x: t.x, y: t.y };
  for (const r of model.relationships) {
    const from = tableById(r.from.table);
    if (!from) continue;
    const cols = columnsOf(from);
    const name = fkName({ table: from.name, columns: r.from.columns.map((k) => cols.find((c) => c.key === k)?.name ?? k) });
    layout.links[name] = { corners: r.corners, stubs: r.stubs ?? {}, sides: r.sides ?? {}, order: r.order ?? {} };
  }
  return buildExport({ version: pgVersion.val, made: new Date(), ...data, layout });
}

/** @param {Document} doc */
async function downloadExport(doc) {
  await work("Reading the data…", async () => {
    const files = await exportFiles();
    busy.val = "Packing the .zip…";
    const zip = await makeZip(files.map((f) => ({ name: f.name, data: f.text })));
    downloadFile("SQL for Excel export.zip", zip, "application/zip", "☰ menu > Export data > .sql file", doc);
  });
}

/**
 * Load an export: CSV files and metadata.json, from a .zip or chosen together. It becomes a database file
 * (the same tables and foreign keys), which is loaded like one; then the tables it added take their places
 * in the diagram, and their links their corners and ends.
 * @param {{ name: string, text: string }[]} files @param {string} label names the export, as a database file's name would
 * @param {"sheets" | "session"} where
 * @returns {Promise<{ tables: number, rows: number, problems: string[] }>}
 */
export async function importFiles(files, label, where) {
  const pkg = parseExport(files);
  if (!pkg.tables.length) throw new Error(`No tables could be read from ${label}${pkg.problems.length ? `: ${pkg.problems[0]}` : "."}`);
  const before = new Set(model.tables.map((t) => t.id));
  const reloaded = new Set(model.tables.filter((t) => t.kind === "file" && t.file === label).map((t) => t.id));
  const dump = buildDump({ version: pgVersion.val, made: new Date(), tables: pkg.tables, foreignKeys: pkg.foreignKeys });
  const r = await loadDatabase(dump, label, where);
  // Only the tables this import added (or loaded again) take the export's layout.
  const mine = model.tables.filter((t) => !before.has(t.id) || reloaded.has(t.id));
  const ids = new Set(mine.map((t) => t.id));
  applyDiagram({ ...model, tables: mine, relationships: model.relationships.filter((x) => ids.has(x.from.table) && ids.has(x.to.table)) }, pkg.layout, columnsOf);
  changed({ now: true });
  return { ...r, problems: [...pkg.problems, ...r.problems] };
}

/** @param {Document} doc */
async function downloadDatabase(doc) {
  await work("Reading the data…", async () => {
    downloadFile("SQL for Excel database.sql", await databaseDump(), "application/sql", undefined, doc);
  });
}

/** Download the data as a .sql file compressed with gzip, which psql restores after gunzip. @param {Document} doc */
async function downloadDatabaseGz(doc) {
  await work("Reading the data…", async () => {
    const sql = await databaseDump();
    busy.val = "Compressing…";
    const packed = await gzip(sql);
    downloadFile("SQL for Excel database.sql.gz", new Blob([packed], { type: "application/gzip" }), "application/gzip", "☰ menu > Export data > .sql file", doc);
  });
}

// ---- Database snapshots ----------------------------------------------------------------------------------

const SNAPSHOT_FORMAT = "sql-for-excel-snapshot";
/** Where a snapshot keeps the data model, inside the database, while it's saved. */
const SNAPSHOT_SCHEMA = "sql_for_excel";

/**
 * The whole database as a snapshot: PGlite's data folder as a .tar.gz, an exact copy (tables, keys,
 * indexes, views, and tables queries made). The data model goes inside it, so restoring it brings the
 * diagram and relationships back too: it's written to a table of its own just before the copy is made,
 * and removed straight after.
 * @returns {Promise<Blob>}
 */
export async function takeSnapshot() {
  await ensureData();
  warnLeftOut();
  busy.val = "Saving the database…";
  const info = {
    format: SNAPSHOT_FORMAT,
    version: 1,
    made: new Date().toISOString(),
    postgresql: pgVersion.val,
    model: JSON.parse(serializeModel(model)),
    // Each table's name in the database, and its columns' keys and names, to match the model to the copy.
    tables: Object.fromEntries(
      model.tables.filter((t) => loaded.has(t.id)).map((t) => [t.id, { name: loaded.get(t.id)?.name, columns: columnsOf(t).map((c) => [c.key, c.name]) }]),
    ),
  };
  await query(`DROP SCHEMA IF EXISTS ${SNAPSHOT_SCHEMA} CASCADE`);
  await query(`CREATE SCHEMA ${SNAPSHOT_SCHEMA}`);
  try {
    await query(`CREATE TABLE ${SNAPSHOT_SCHEMA}.snapshot (info text)`);
    await query(`COPY ${SNAPSHOT_SCHEMA}.snapshot (info) FROM '/dev/blob' (FORMAT csv)`, toCSV([[JSON.stringify(info)]]));
    return await snapshotDB();
  } finally {
    await query(`DROP SCHEMA IF EXISTS ${SNAPSHOT_SCHEMA} CASCADE`).catch(() => {});
  }
}

/** @param {Document} doc */
async function downloadSnapshot(doc) {
  await work("Reading the data…", async () => {
    const blob = await takeSnapshot();
    downloadFile("SQL for Excel database.pglite.tar.gz", blob, "application/gzip", "☰ menu > Export data > .sql file", doc);
  });
}

/**
 * Replace the database with a snapshot, and the data model with the one inside it. Every table in the
 * snapshot becomes a table for this session (as if loaded from a file), keeping its place in the diagram
 * and its relationships; keys come from the database itself. Excel Tables aren't added again by
 * themselves afterwards (as after Clear), so they can't clash with the restored tables: Save the database
 * to sheets keeps them in the workbook, and Find tables adds the workbook's own again.
 * @param {Blob} blob @param {string} file the snapshot's name
 * @returns {Promise<{ tables: number, rows: number }>}
 */
export async function restoreSnapshot(blob, file) {
  busy.val = "Starting PostgreSQL…";
  await startDB();
  busy.val = `Restoring ${file}…`;
  try {
    pgVersion.val = await restoreDB(blob);
  } catch (e) {
    forgetData();
    throw new Error(`${file} couldn't be restored: ${message(e)}. A snapshot can only be restored by the same version of SQL for Excel's PostgreSQL (${pgVersion.val}).`);
  }
  /** @type {any} */
  let info = null;
  try {
    const r = await query(`SELECT info FROM ${SNAPSHOT_SCHEMA}.snapshot`);
    info = JSON.parse(String(r.rows[0]?.[0] ?? "null"));
  } catch {
    // A PGlite data folder from elsewhere: no model inside, so the tables are laid out afresh.
  }
  await query(`DROP SCHEMA IF EXISTS ${SNAPSHOT_SCHEMA} CASCADE`).catch(() => {});
  const saved = info?.format === SNAPSHOT_FORMAT ? parseModel(info.model) : emptyModel();
  /** @type {Record<string, { name: string, columns: [string, string][] }>} */
  const map = info?.tables ?? {};
  busy.val = "Reading the database…";
  const found = await readSchema("public");
  for (const store of [frames, readErrors, reports, relProblems]) for (const k of Object.keys(store)) delete store[k];
  /** @type {ModelTable[]} */
  const tables = [];
  /** @type {Map<string, Map<string, string>>} old table id → column key → name */
  const names = new Map();
  /** @type {Map<string, ModelTable>} old table id → restored table */
  const byOld = new Map();
  for (const f of found) {
    const old = saved.tables.find((t) => map[t.id]?.name === f.name) ?? saved.tables.find((t) => t.name === f.name);
    /** @type {ModelTable} */
    const t = {
      id: old?.id ?? newId(),
      name: f.name,
      kind: "file",
      table: f.name,
      file,
      headers: true,
      columns: {},
      primaryKey: f.primaryKey,
      keySource: "user",
      notes: [],
      fileColumns: f.columns.map((c) => ({ name: c.name, type: c.type })),
      ...(old?.x !== undefined ? { x: old.x, y: old.y } : {}),
    };
    tables.push(t);
    if (old) {
      byOld.set(old.id, t);
      names.set(old.id, new Map(map[old.id]?.columns ?? []));
    }
    frames[t.id] = {
      rows: f.rows.length,
      columns: f.columns.map((c, i) => ({ key: c.name, label: c.name, name: c.name, inferred: sqlFamily(c.type), declared: c.type, cells: f.rows.map((r) => r[i]), texts: null })),
    };
    reports[t.id] = { rows: f.rows.length, failures: [], warnings: [] };
    loaded.set(t.id, { name: f.name, fingerprint: "file" });
  }
  // The saved relationships, with their columns as the database names them; then foreign keys the database has.
  /** @type {Relationship[]} */
  const relationships = [];
  for (const r of saved.relationships) {
    const from = byOld.get(r.from.table);
    const to = byOld.get(r.to.table);
    if (!from || !to) continue;
    /** @param {string} id @param {string} k */
    const col = (id, k) => names.get(id)?.get(k) ?? k;
    relationships.push({ ...r, from: { table: from.id, columns: r.from.columns.map((k) => col(r.from.table, k)) }, to: { table: to.id, columns: r.to.columns.map((k) => col(r.to.table, k)) } });
  }
  const have = new Set(relationships.map(relKey));
  for (const f of found) {
    const from = tables.find((t) => t.name === f.name);
    for (const fk of f.foreignKeys) {
      const to = tables.find((t) => t.name === fk.refTable);
      if (!from || !to) continue;
      const rel = { from: { table: from.id, columns: fk.columns }, to: { table: to.id, columns: fk.refColumns } };
      if (!have.has(relKey(rel))) relationships.push({ id: newId(), ...rel, source: "user", corners: [] });
    }
  }
  model = { tables, relationships, dismissed: [], noDiscover: true };
  selected.val = null;
  autoLayout(model, columnCount, { width: layoutWidth() });
  checked = "";
  needsFit = true;
  setStatus();
  changed({ now: true });
  await ensureData();
  return { tables: tables.length, rows: found.reduce((n, f) => n + f.rows.length, 0) };
}

// ---- Import: whatever was exported, from files or URLs -----------------------------------------------------

/** Where an import's tables go: new sheets as Excel Tables, or the database for this session only. */
const importWhere = van.state(/** @type {"sheets" | "session"} */ ("sheets"));

/**
 * @typedef {{ name: string, bytes: Uint8Array }} Upload a file chosen or downloaded, with its bytes
 * @typedef {{ kind: "snapshot", name: string, blob: Blob }
 *   | { kind: "sql", files: { name: string, text: string }[] }
 *   | { kind: "csv", label: string, files: { name: string, text: string }[] }} Uploaded
 */

/** Does this text look like SQL rather than CSV? For a file whose name doesn't say. @param {string} text */
const looksLikeSQL = (text) => /^\s*(--|\/\*|SET\b|CREATE\b|BEGIN\b|INSERT\b|COPY\b|SELECT\b)/i.test(text) || /\bCREATE\s+TABLE\b/i.test(text);

/**
 * What the files hold, from their bytes first and their names second: a database snapshot (a tar, usually
 * gzipped), database files (.sql, or .sql.gz), or an export (a .zip, or its CSV files and metadata.json).
 * Throws an Error for the user when they're a mix, or there's more than one snapshot.
 * @param {Upload[]} uploads
 * @returns {Promise<Uploaded>}
 */
async function sortUploads(uploads) {
  const dec = new TextDecoder();
  /** @type {{ name: string, blob: Blob }[]} */
  const snapshots = [];
  /** @type {{ name: string, text: string }[]} */
  const sql = [];
  /** @type {{ name: string, text: string }[]} */
  const csv = [];
  for (const u of uploads) {
    if (isZip(u.bytes)) {
      const buffer = u.bytes.buffer.slice(u.bytes.byteOffset, u.bytes.byteOffset + u.bytes.byteLength);
      for (const z of await readZip(/** @type {ArrayBuffer} */ (buffer))) if (/\.(csv|json)$/i.test(z.name)) csv.push({ name: z.name, text: dec.decode(z.data) });
      continue;
    }
    const bytes = isGzip(u.bytes) ? await gunzip(u.bytes) : u.bytes;
    if (isTar(bytes)) {
      snapshots.push({ name: u.name, blob: new Blob([u.bytes]) });
      continue;
    }
    const text = dec.decode(bytes);
    const name = u.name.replace(/\.gz$/i, "");
    if (/\.(csv|json)$/i.test(name)) csv.push({ name, text });
    else if (/\.(sql|txt)$/i.test(name) || looksLikeSQL(text)) sql.push({ name: u.name, text });
    else csv.push({ name: `${name}.csv`, text });
  }
  const kinds = [snapshots, sql, csv].filter((x) => x.length).length;
  if (!kinds) throw new Error("There was nothing to import: the .zip had no CSV files in it.");
  if (kinds > 1) throw new Error("Those are different kinds of file. Import a snapshot, .sql files, or CSV files (with their metadata.json) one kind at a time.");
  if (snapshots.length > 1) throw new Error("Import one database snapshot at a time: each one replaces the whole database.");
  if (snapshots.length) return { kind: "snapshot", ...snapshots[0] };
  if (sql.length) return { kind: "sql", files: sql };
  const label = uploads.length === 1 ? uploads[0].name : (uploads.find((u) => /\.json$/i.test(u.name))?.name ?? uploads[0].name);
  return { kind: "csv", label, files: csv };
}

/**
 * Import files, however they were exported: a snapshot replaces the database and the data model; .sql files
 * and CSV exports go into new sheets or the database for this session, as `where` says.
 * @param {Upload[]} uploads @param {"sheets" | "session"} where
 */
async function importUploads(uploads, where) {
  /** @type {Uploaded | null} */
  let found = null;
  await work(`Reading ${uploads.length === 1 ? uploads[0].name : plural(uploads.length, "file")}…`, async () => {
    found = await sortUploads(uploads);
  });
  const u = /** @type {Uploaded | null} */ (found);
  if (!u) return;
  if (u.kind === "snapshot") {
    const ok = await confirmIn(
      modelDoc(),
      `Restore ${u.name}? It's a database snapshot, so the database and the data model are replaced by the snapshot's, for this session: use Save the database to sheets to keep its tables in the workbook. The workbook isn't changed, and Excel Tables won't be added by themselves until you click Find tables.`,
      { title: "Restore a database snapshot", ok: "Restore" },
    );
    if (!ok) return;
    return work(`Reading ${u.name}…`, async () => {
      const r = await restoreSnapshot(u.blob, u.name);
      jolt.notify(`Restored ${plural(r.tables, "table")} (${plural(r.rows, "row")}) from ${u.name}.`, "success");
    });
  }
  const label = u.kind === "csv" ? u.label : u.files.map((f) => f.name).join(", ");
  if (where === "sheets") {
    const ok = await confirmIn(modelDoc(), `Import ${label}? Each table is written to a new sheet as an Excel Table, and added to the data model with its keys and relationships${u.kind === "csv" ? " and place in the diagram" : ""}.`, {
      title: "Import data",
      ok: "Import",
    });
    if (!ok) return;
  }
  /** @param {{ tables: number, rows: number, problems: string[] }} r @param {string} from */
  const report = (r, from) => {
    const what = `${plural(r.tables, "table")} (${plural(r.rows, "row")}) from ${from}`;
    jolt.notify(where === "sheets" ? `Imported ${what} into new sheets.` : `Imported ${what} for this session.`, "success");
    if (r.problems.length) jolt.notify(`Some of it couldn't be used: ${r.problems.slice(0, 3).join(" · ")}${r.problems.length > 3 ? ` …and ${r.problems.length - 3} more.` : ""}`, "info");
  };
  await work(`Importing ${label}…`, async () => {
    if (u.kind === "csv") return report(await importFiles(u.files, u.label, where), u.label);
    for (const f of u.files) {
      busy.val = `Importing ${f.name}…`;
      report(await loadDatabase(f.text, f.name, where), f.name);
    }
  });
}

/** Ask for files (any kind Export makes, or a .zip's CSV files and metadata.json) and import them. @param {Document} doc */
async function importFromFiles(doc) {
  const picked = await pickFiles(".sql,.gz,.tgz,.tar,.zip,.csv,.json,.txt,application/sql,application/gzip,application/zip,text/csv,application/json,text/plain", doc);
  if (!picked.length) return;
  await importUploads(await Promise.all(picked.map(async (f) => ({ name: f.name, bytes: new Uint8Array(await f.arrayBuffer()) }))), importWhere.val);
}

/**
 * A URL to download from: a github.com page for a file becomes the file itself, since the page is HTML.
 * @param {string} text
 */
function downloadURL(text) {
  const url = new URL(text);
  if (url.protocol !== "https:" && url.protocol !== "http:") throw new Error(`${text} isn't a web address.`);
  const blob = url.hostname === "github.com" && url.pathname.match(/^\/([^/]+)\/([^/]+)\/blob\/(.+)$/);
  return blob ? new URL(`https://raw.githubusercontent.com/${blob[1]}/${blob[2]}/${blob[3]}`) : url;
}

/** Ask for one or more URLs (of any kind of file Export makes) and import what they hold. */
async function importFromURL() {
  const text = (
    await promptIn(
      modelDoc(),
      "The address of a .sql or .sql.gz file, a database snapshot, a .zip of CSV files, or a CSV file. For several CSV files and their metadata.json, put a space between the addresses. The site has to allow downloads from other pages (most file hosts and raw.githubusercontent.com do).",
      "",
      { title: "Import from a URL", ok: "Import" },
    )
  )?.trim();
  if (!text) return;
  /** @type {Upload[]} */
  const uploads = [];
  await work("Downloading…", async () => {
    for (const each of text.split(/\s+/)) {
      /** @type {URL} */
      let url;
      try {
        url = downloadURL(each);
      } catch (e) {
        throw new Error(e instanceof TypeError ? `${each} isn't a web address.` : message(e));
      }
      const name = decodeURIComponent(url.pathname.split("/").filter(Boolean).pop() ?? "") || url.hostname;
      busy.val = `Downloading ${name}…`;
      /** @type {Response} */
      let res;
      try {
        res = await fetch(url);
      } catch {
        throw new Error(`Couldn't download ${url.href}. Check the address; if it's right, the site doesn't allow downloads from other pages, so download the file and use From a file instead.`);
      }
      if (!res.ok) throw new Error(`Couldn't download ${url.href}: the site answered ${res.status}${res.statusText ? ` ${res.statusText}` : ""}.`);
      uploads.push({ name, bytes: new Uint8Array(await res.arrayBuffer()) });
    }
  });
  if (uploads.length === text.split(/\s+/).length) await importUploads(uploads, importWhere.val);
}

// ---- Jolt Data: datasets to practise with ----------------------------------------------------------------

/** Whether the Jolt Data panel is showing, above the diagram. */
const joltDataOpen = van.state(false);
/** The datasets, once read; null before. */
const datasets = van.state(/** @type {import("./export.js").Dataset[] | null} */ (null));
const datasetsLoading = van.state(false);
const datasetsError = van.state("");
/** The id of the dataset whose description is open. */
const datasetOpen = van.state("");

/** Show the Jolt Data panel, reading the list of datasets the first time. */
function openJoltData() {
  joltDataOpen.val = true;
  if (!datasets.val && !datasetsLoading.val) void refreshDatasets();
}

/** Read the list of datasets. */
async function refreshDatasets() {
  datasetsLoading.val = true;
  datasetsError.val = "";
  try {
    /** @type {Response} */
    let res;
    try {
      res = await fetch(DATASETS_URL, { cache: "no-cache" });
    } catch {
      throw new Error("Couldn't download the list of datasets. Check your internet connection, then click Refresh.");
    }
    if (!res.ok) throw new Error(`Couldn't download the list of datasets: the site answered ${res.status}${res.statusText ? ` ${res.statusText}` : ""}.`);
    datasets.val = parseDatasets(await res.text(), DATASETS_URL);
  } catch (e) {
    datasetsError.val = message(e);
  } finally {
    datasetsLoading.val = false;
  }
}

/**
 * Download a dataset and import it like any .zip from Export data, into new sheets or just the data model.
 * @param {import("./export.js").Dataset} d @param {"sheets" | "session"} where
 */
async function importDataset(d, where) {
  /** @type {Upload | null} */
  let upload = null;
  await work(`Downloading ${d.name}…`, async () => {
    /** @type {Response} */
    let res;
    try {
      res = await fetch(d.url);
    } catch {
      throw new Error(`Couldn't download ${d.name}. Check your internet connection and try again.`);
    }
    if (!res.ok) throw new Error(`Couldn't download ${d.name}: the site answered ${res.status}${res.statusText ? ` ${res.statusText}` : ""}.`);
    upload = { name: d.name, bytes: new Uint8Array(await res.arrayBuffer()) };
  });
  if (upload) await importUploads([upload], where);
}

/** Import's "Into" choice in the ☰ menu, as two joined buttons. */
const IntoChoice = () => {
  /** @param {"sheets" | "session"} where @param {string} text @param {string} title */
  const into = (where, text, title) =>
    button({ class: () => `menu-choice${importWhere.val === where ? " on" : ""}`, role: "radio", "aria-checked": () => String(importWhere.val === where), title, onclick: () => (importWhere.val = where) }, text);
  return div(
    { class: "menu-switch", role: "radiogroup", "aria-label": "Import into" },
    span({ class: "muted" }, "Into"),
    into("sheets", "New sheets", "Write each table to a new sheet as an Excel Table"),
    into("session", "This session only", "Load the tables into the database without changing the workbook"),
  );
};

/**
 * Jolt Data: datasets to practise with, as the Datasets app lists them. Click one to read what's in it,
 * then import it into new sheets, or into the data model only (for this session, leaving the workbook alone).
 */
const JoltData = () => {
  /** @param {import("./export.js").Dataset} d */
  const item = (d) =>
    li(
      { class: () => `ds-item${datasetOpen.val === d.id ? " open" : ""}` },
      button(
        { class: "ds-name", "aria-expanded": () => String(datasetOpen.val === d.id), onclick: () => (datasetOpen.val = datasetOpen.val === d.id ? "" : d.id) },
        d.name,
        datasetSize(d) ? small(datasetSize(d)) : null,
      ),
      () =>
        datasetOpen.val === d.id
          ? div(
              { class: "ds-details" },
              div({ class: "ds-description" }, ...(d.description.trim() ? d.description.trim().split(/\n\s*\n/) : ["There's no description of this dataset."]).map((para) => p(para.trim()))),
              div(
                { class: "ds-actions" },
                // Where it goes is the ☰ menu's Import "Into" choice.
                button(
                  {
                    class: "primary",
                    title: () =>
                      importWhere.val === "sheets"
                        ? "Write each table to a new sheet as an Excel Table, and add it to the data model. Change this in the ☰ menu, under Import."
                        : "Load the tables into the data model for this session, without changing the workbook. Change this in the ☰ menu, under Import.",
                    onclick: () => importDataset(d, importWhere.val),
                    disabled: off,
                  },
                  () => (importWhere.val === "sheets" ? "Import to Model and Sheets" : "Import into Model only"),
                ),
              ),
            )
          : div(),
    );
  return div(
    { class: "panel jolt-data" },
    div(
      { class: "details-head" },
      h3("Jolt Data"),
      button({ class: "link", title: "Close", "aria-label": "Close Jolt Data", onclick: () => (joltDataOpen.val = false) }, "✕"),
    ),
    p(
      { class: "muted" },
      "Datasets to practise with. Click one to see what's in it, then import it: its tables, keys and relationships are added to the data model. Where it goes follows the ☰ menu's Import choice: into the model and new sheets, one per table, or into the model only, which leaves the workbook alone and lasts for this session.",
    ),
    () => {
      if (datasetsLoading.val) return p({ class: "muted" }, "Reading the list of datasets…");
      if (datasetsError.val) return div(p({ class: "warn" }, datasetsError.val), button({ onclick: refreshDatasets }, "Refresh"));
      if (!datasets.val?.length) return div(p({ class: "muted" }, "There are no datasets yet."), button({ onclick: refreshDatasets }, "Refresh"));
      return ul({ class: "ds-list" }, ...datasets.val.map(item));
    },
  );
};

/**
 * @typedef {import("./dump.js").DumpTable & { foreignKeys: { columns: string[], refTable: string, refColumns: string[] }[] }} LoadedTable
 */

/**
 * Load a database file. PostgreSQL itself reads it, in a schema of its own (LOAD), so its tables can't clash
 * with the model's; then they're either written to new sheets as Excel Tables, or moved into the database
 * for this session. Statements that don't apply here (settings, owners, permissions) are skipped, and ones
 * that fail are reported but don't stop the rest.
 * @param {string} text @param {string} file the file's name @param {"sheets" | "session"} where
 * @returns {Promise<{ tables: number, rows: number, problems: string[] }>}
 */
export async function loadDatabase(text, file, where) {
  const items = parseDump(text);
  const hasTables = items.some((i) => i.kind === "copy" || /^\s*CREATE\s+(UNLOGGED\s+)?TABLE\b/i.test(i.text.replace(/^(\s*--[^\n]*\n)*/, "")));
  if (!hasTables) throw new Error(`${file} has no tables in it. Import a .sql file made by Export data, or by pg_dump.`);
  busy.val = "Starting PostgreSQL…";
  pgVersion.val = await startDB();
  await query(`DROP SCHEMA IF EXISTS ${LOAD} CASCADE`);
  await query(`CREATE SCHEMA ${LOAD}`);
  /** @type {string[]} */
  const problems = [];
  try {
    busy.val = `Reading ${file}…`;
    await query(`SET search_path TO ${LOAD}, public`);
    try {
      // Progress counts tables (each one's data is a COPY), or statements in a file of INSERTs.
      const copies = items.filter((i) => i.kind === "copy").length;
      let copied = 0;
      for (const [n, item] of items.entries()) {
        if (item.kind === "copy") {
          const table = /^\s*COPY\s+(?:[\w"]+\.)?("(?:[^"]|"")+"|\w+)/i.exec(item.head)?.[1]?.replace(/^"|"$/g, "").replace(/""/g, '"') ?? "a table";
          busy.val = `Importing ${table} from ${file}…`;
          progress.val = { done: copied++, total: copies, unit: "Table" };
        } else if (!copies && n % 50 === 0) progress.val = { done: n, total: items.length, unit: "Statement" };
        try {
          if (item.kind === "copy") await query(requalify(item.head.replace(/\bFROM\s+stdin\b/i, "FROM '/dev/blob'"), LOAD), item.data);
          else if (!skipStatement(item.text)) await query(requalify(item.text, LOAD));
        } catch (e) {
          problems.push(`${firstLine(item.kind === "copy" ? item.head : item.text)}: ${message(e)}`);
        }
      }
    } finally {
      progress.val = null;
      await query("RESET search_path").catch(() => {});
    }
    const found = await readSchema(LOAD);
    if (!found.length) throw new Error(`No tables could be loaded from ${file}${problems.length ? `: ${problems[0]}` : "."}`);
    if (where === "sheets") await loadIntoSheets(found, problems);
    else await loadForSession(found, file);
    return { tables: found.length, rows: found.reduce((n, t) => n + t.rows.length, 0), problems };
  } finally {
    await query(`DROP SCHEMA IF EXISTS ${LOAD} CASCADE`).catch(() => {});
  }
}

/**
 * The tables in a schema (or just some of them): each one's columns, keys, foreign keys and rows (as text).
 * @param {string} schema @param {Set<string>} [only] table names
 */
async function readSchema(schema, only) {
  const cols = await query(columnsSQL(schema));
  const cons = await query(constraintsSQL(schema));
  /** @type {LoadedTable[]} */
  const out = [];
  const names = [...new Set(cols.rows.map((r) => String(r[0])))].filter((n) => !only || only.has(n));
  for (const [i, name] of names.entries()) {
    busy.val = `Reading ${name}…`;
    progress.val = { done: i, total: names.length, unit: "Table" };
    const columns = cols.rows.filter((r) => r[0] === name).map((r) => ({ name: String(r[1]), type: String(r[2]), notNull: r[3] === true }));
    const data = await query(`SELECT ${columns.map((c) => `${quoteIdent(c.name)}::text`).join(", ")} FROM ${schema}.${quoteIdent(name)}`);
    const pk = cons.rows.find((r) => r[0] === name && r[1] === "p");
    const foreignKeys = cons.rows
      .filter((r) => r[0] === name && r[1] === "f" && r[5] === schema)
      .map((r) => ({ columns: String(r[2]).split(SEP), refTable: String(r[3]), refColumns: String(r[4]).split(SEP) }));
    out.push({ name, columns, rows: /** @type {(string | null)[][]} */ (data.rows), primaryKey: pk ? String(pk[2]).split(SEP) : [], foreignKeys });
  }
  progress.val = null;
  return out;
}

/**
 * Write tables to new sheets as Excel Tables, each with a free name. Tables too big to be read back are
 * skipped, with a note in `problems`.
 * @param {LoadedTable[]} found @param {string[]} problems
 * @returns {Promise<Map<string, string>>} table name → Excel Table name
 */
async function writeToSheets(found, problems) {
  const taken = (await readTables()).map((t) => t.name);
  /** @type {Map<string, string>} */
  const excelNames = new Map();
  for (const [i, f] of found.entries()) {
    progress.val = { done: i, total: found.length, unit: "Table" };
    const cells = (f.rows.length + 1) * f.columns.length;
    if (cells > MAX_CELLS) {
      problems.push(`${f.name} has ${cells.toLocaleString()} cells, more than the ${MAX_CELLS.toLocaleString()} a table here can have, so it wasn't written`);
      continue;
    }
    const types = f.columns.map((c) => sqlFamily(c.type));
    const xname = excelTableName(f.name, taken);
    taken.push(xname);
    busy.val = `Writing ${f.name} to a new sheet…`;
    await writeTableSheet({
      sheet: f.name,
      table: xname,
      header: f.columns.map((c) => c.name),
      rows: f.rows.map((r) => r.map((v, i) => excelCell(v, types[i]))),
      formats: types.map((t) => EXCEL_FORMATS[t]),
      onRows: (done, total) => (busy.val = rowsText(`Writing ${f.name} to a new sheet`, done, total)),
    });
    excelNames.set(f.name, xname);
  }
  progress.val = null;
  return excelNames;
}

/**
 * Make tables just written to sheets part of the model, with their names, types, NOT NULLs, keys and foreign
 * keys from the database or file they came from. `reuse` gives model tables to turn into them (tables
 * loaded for the session, which keep their places and lines in the diagram); the rest are added as new
 * Excel Tables. Then the Metadata sheet is written and the data imported from the sheets.
 * @param {LoadedTable[]} found @param {Map<string, string>} excelNames @param {Map<string, ModelTable>} [reuse] by table name
 */
async function adoptSheets(found, excelNames, reuse = new Map()) {
  for (const [name, t] of reuse) {
    const xname = excelNames.get(name);
    if (!xname) continue;
    t.kind = "table";
    t.table = xname;
    t.headers = true;
    t.missing = false;
    delete t.file;
    delete t.fileColumns;
    delete t.sheet;
    delete t.address;
    delete frames[t.id];
    delete readErrors[t.id];
    // Imported again, from its sheet.
    const l = loaded.get(t.id);
    if (l) l.fingerprint = "";
  }
  busy.val = "Adding the tables to the data model…";
  const fresh = [...excelNames].filter(([name]) => !reuse.has(name)).map(([, x]) => x.toLowerCase());
  const added = await discover({ only: new Set(fresh) });
  const byExcel = new Map([...added, ...reuse.values()].map((t) => [(t.table ?? "").toLowerCase(), t]));
  /** @type {Map<string, ModelTable>} table name → model table */
  const tables = new Map();
  for (const f of found) {
    const t = byExcel.get((excelNames.get(f.name) ?? "").toLowerCase());
    if (!t) continue;
    tables.set(f.name, t);
    if (!reuse.has(f.name)) {
      // The table's own name, if no other table has it.
      const want = sqlName(f.name, "table");
      if (!model.tables.some((x) => x !== t && x.name.toLowerCase() === want.toLowerCase())) t.name = want;
    }
    t.columns = Object.fromEntries(f.columns.map((c) => [c.name, { type: sqlFamily(c.type), ...(c.notNull && !f.primaryKey.includes(c.name) ? { notNull: true } : {}) }]));
    t.primaryKey = f.primaryKey;
    t.keySource = "user";
    t.notes = [];
  }
  // Their foreign keys replace what detection found for new tables, keeping lines already drawn (and their
  // corners). Reused tables keep every relationship they had, and gain the foreign keys they lack.
  const reused = new Set([...reuse.values()].map((t) => t.id));
  const ids = new Set([...tables.values()].map((t) => t.id).filter((id) => !reused.has(id)));
  /** @type {{ from: import("./model.js").End, to: import("./model.js").End }[]} */
  const wanted = [];
  for (const f of found) {
    const t = tables.get(f.name);
    if (!t) continue;
    for (const fk of f.foreignKeys) {
      const target = tables.get(fk.refTable);
      if (target) wanted.push({ from: { table: t.id, columns: fk.columns }, to: { table: target.id, columns: fk.refColumns } });
    }
  }
  const keep = new Set(wanted.map(relKey));
  model.relationships = model.relationships.filter((r) => !ids.has(r.from.table) || keep.has(relKey(r)));
  const have = new Set(model.relationships.map(relKey));
  for (const w of wanted) if (!have.has(relKey(w))) model.relationships.push({ id: newId(), ...w, source: "user", corners: [] });
  model.metadataSheet = true;
  changed({ now: true });
  busy.val = "Writing the Metadata sheet…";
  await syncMetadata(true);
  await ensureData();
}

/**
 * Write each table loaded from a file to a new sheet as an Excel Table, and add them to the model.
 * @param {LoadedTable[]} found @param {string[]} problems
 */
async function loadIntoSheets(found, problems) {
  await adoptSheets(found, await writeToSheets(found, problems));
}

/**
 * Save the tables that are only in the database to new sheets: tables loaded from a file for this session,
 * and tables queries made. Tables from the workbook are already in it.
 * @returns {Promise<{ tables: number, rows: number, problems: string[] } | null>} null if there was nothing to save
 */
export async function saveDatabaseToSheets() {
  // What's really in the workbook now: tables whose Excel Table or sheet was deleted are saved again.
  await markMissing();
  await ensureData();
  const fromWorkbook = new Set(model.tables.filter((t) => t.kind !== "file" && !t.missing && loaded.has(t.id)).map((t) => loaded.get(t.id)?.name));
  const inDb = (await query("SELECT relname FROM pg_class WHERE relnamespace = 'public'::regnamespace AND relkind IN ('r', 'p') ORDER BY relname")).rows.map((r) => String(r[0]));
  if (!inDb.length) throw new Error("The database is empty, so there's nothing to save. Add tables to the data model, or import data, first.");
  const names = inDb.filter((n) => !fromWorkbook.has(n));
  if (!names.length) return null;
  busy.val = "Reading the database…";
  const found = await readSchema("public", new Set(names));
  /** @type {string[]} */
  const problems = [];
  const excelNames = await writeToSheets(found, problems);
  // Tables from the workbook whose source is gone become the new sheets' tables. On the sheets, their columns
  // have the names they have in the database, so their keys and relationships are renamed to match.
  const gone = model.tables.filter((t) => t.kind !== "file" && t.missing && loaded.has(t.id) && excelNames.has(t.name));
  for (const t of gone) {
    const rename = new Map(columnsOf(t).map((c) => [c.key, c.name]));
    /** @param {string[]} keys */
    const renamed = (keys) => keys.map((k) => rename.get(k) ?? k);
    t.primaryKey = renamed(t.primaryKey);
    for (const r of model.relationships) {
      if (r.from.table === t.id) r.from.columns = renamed(r.from.columns);
      if (r.to.table === t.id) r.to.columns = renamed(r.to.columns);
    }
    // A key the data didn't allow isn't in the database; the model's is kept.
    const f = found.find((x) => x.name === t.name);
    if (f && !f.primaryKey.length) f.primaryKey = t.primaryKey;
  }
  const reuse = new Map(model.tables.filter((t) => (t.kind === "file" || gone.includes(t)) && loaded.has(t.id) && names.includes(t.name)).map((t) => [t.name, t]));
  await adoptSheets(found, excelNames, reuse);
  return { tables: excelNames.size, rows: found.filter((f) => excelNames.has(f.name)).reduce((n, f) => n + f.rows.length, 0), problems };
}

/** @param {Document} _doc */
async function saveToSheets(_doc) {
  const fromDb = model.tables.filter((t) => t.kind === "file" && loaded.has(t.id)).map((t) => t.name);
  const ok = await confirmIn(
    modelDoc(),
    `Save the tables that are only in the database to new sheets, as Excel Tables? ${fromDb.length ? `That includes ${fromDb.join(", ")}, loaded from a file. ` : ""}Tables queries made are saved too, and tables whose sheets were deleted are saved again. Tables still in the workbook are left as they are. A Metadata sheet records every table's types, keys and references.`,
    { title: "Save the database to sheets", ok: "Save" },
  );
  if (!ok) return;
  await work("Reading the database…", async () => {
    const r = await saveDatabaseToSheets();
    if (!r) return void jolt.notify("Every table in the database is already in the workbook.", "info");
    jolt.notify(`Saved ${plural(r.tables, "table")} (${plural(r.rows, "row")}) to new sheets, and wrote the Metadata sheet.`, "success");
    if (r.problems.length) jolt.notify(r.problems.join(" · "), "info");
  });
}

/** Start keeping the model on a Metadata sheet, or write it again now. */
async function writeMetadataNow() {
  await work("Writing the Metadata sheet…", async () => {
    const first = !model.metadataSheet;
    model.metadataSheet = true;
    changed({ now: true });
    await syncMetadata(true);
    jolt.notify(
      first
        ? "Wrote the data model to a Metadata sheet. It's read when the app opens, so types, keys and relationships aren't guessed, and it's kept up to date as you change the model."
        : "Wrote the data model to the Metadata sheet again.",
      "success",
    );
  });
}

/**
 * Move the loaded tables into the database for this session, and add them to the model as "file" tables.
 * Loading the same file again reuses their places in the model (and in the diagram).
 * @param {LoadedTable[]} found @param {string} file
 */
async function loadForSession(found, file) {
  const inDb = (await query("SELECT relname FROM pg_class WHERE relnamespace = 'public'::regnamespace AND relkind IN ('r', 'p', 'v', 'm')")).rows.map((r) => String(r[0]));
  /** @type {Map<string, ModelTable>} file table → model table */
  const tables = new Map();
  for (const f of found) {
    const again = model.tables.find((t) => t.kind === "file" && t.file === file && t.table === f.name);
    if (again && loaded.has(again.id)) {
      await query(`DROP TABLE IF EXISTS ${quoteIdent(again.name)} CASCADE`);
      loaded.delete(again.id);
    }
    const others = [...model.tables.filter((t) => t !== again).map((t) => t.name), ...inDb.filter((n) => n !== again?.name)];
    const name = again && !others.some((n) => n.toLowerCase() === again.name.toLowerCase()) ? again.name : (uniqueNames([...others, sqlName(f.name, "table")]).at(-1) ?? "table");
    // Names that need quotes in SQL are changed to ones that don't, as for tables from the workbook.
    const names = uniqueNames(f.columns.map((c) => sqlName(c.name, "column")));
    for (const [i, c] of f.columns.entries()) {
      if (names[i] !== c.name) await query(`ALTER TABLE ${LOAD}.${quoteIdent(f.name)} RENAME COLUMN ${quoteIdent(c.name)} TO ${quoteIdent(names[i])}`);
    }
    if (name !== f.name) await query(`ALTER TABLE ${LOAD}.${quoteIdent(f.name)} RENAME TO ${quoteIdent(name)}`);
    await freeOwnedNames(name);
    await query(`ALTER TABLE ${LOAD}.${quoteIdent(name)} SET SCHEMA public`);
    inDb.push(name);
    /** @param {string} col */
    const renamed = (col) => names[f.columns.findIndex((c) => c.name === col)] ?? col;
    /** @type {ModelTable} */
    const t = again ?? { id: newId(), name, kind: "file", table: f.name, file, headers: true, columns: {}, primaryKey: [], keySource: "user", notes: [] };
    t.name = name;
    t.fileColumns = f.columns.map((c, i) => ({ name: names[i], type: c.type }));
    t.primaryKey = f.primaryKey.map(renamed);
    t.keySource = "user";
    if (!again) model.tables.push(t);
    frames[t.id] = {
      rows: f.rows.length,
      columns: f.columns.map((c, i) => ({ key: names[i], label: c.name, name: names[i], inferred: sqlFamily(c.type), declared: c.type, cells: f.rows.map((r) => r[i]), texts: null })),
    };
    reports[t.id] = { rows: f.rows.length, failures: [], warnings: [] };
    loaded.set(t.id, { name, fingerprint: "file" });
    tables.set(f.name, t);
  }
  // The file's foreign keys, keeping relationships already drawn for them (and their corners).
  const ids = new Set([...tables.values()].map((t) => t.id));
  /** @type {{ from: import("./model.js").End, to: import("./model.js").End }[]} */
  const wanted = [];
  /** A column's new name, from its table's and its own names in the file. @param {string} table @param {string} col */
  const renamed = (table, col) => tables.get(table)?.fileColumns?.[found.find((x) => x.name === table)?.columns.findIndex((c) => c.name === col) ?? -1]?.name ?? col;
  for (const f of found) {
    const t = tables.get(f.name);
    if (!t) continue;
    for (const fk of f.foreignKeys) {
      const target = tables.get(fk.refTable);
      if (target) wanted.push({ from: { table: t.id, columns: fk.columns.map((c) => renamed(f.name, c)) }, to: { table: target.id, columns: fk.refColumns.map((c) => renamed(fk.refTable, c)) } });
    }
  }
  const keep = new Set(wanted.map(relKey));
  model.relationships = model.relationships.filter((r) => !ids.has(r.from.table) || keep.has(relKey(r)));
  const have = new Set(model.relationships.map(relKey));
  for (const w of wanted) if (!have.has(relKey(w))) model.relationships.push({ id: newId(), ...w, source: "user", corners: [] });
  autoLayout(model, columnCount, { width: layoutWidth() });
  checked = "";
  setStatus();
  changed({ now: true });
  await ensureData();
}

/**
 * A table's indexes (its key's among them) and sequences move with it into public, where their names must
 * be free too: a table loaded a second time, under a new name, still has an index called customers_pkey.
 * Rename those whose names are taken.
 * @param {string} table a table in LOAD
 */
async function freeOwnedNames(table) {
  const reg = `'${`${LOAD}.${quoteIdent(table)}`.replace(/'/g, "''")}'::regclass`;
  const owned = await query(
    `SELECT c.relname, c.relkind::text FROM pg_class c WHERE c.relnamespace = '${LOAD}'::regnamespace AND (c.oid IN (SELECT indexrelid FROM pg_index WHERE indrelid = ${reg}) OR (c.relkind = 'S' AND c.oid IN (SELECT objid FROM pg_depend WHERE refobjid = ${reg} AND classid = 'pg_class'::regclass)))`,
  );
  if (!owned.rows.length) return;
  const taken = (await query("SELECT relname FROM pg_class WHERE relnamespace = 'public'::regnamespace")).rows.map((r) => String(r[0]));
  for (const [rel, kind] of owned.rows) {
    const old = String(rel);
    if (!taken.some((n) => n.toLowerCase() === old.toLowerCase())) continue;
    const free = uniqueNames([...taken, old]).at(-1) ?? old;
    await query(`ALTER ${kind === "S" ? "SEQUENCE" : "INDEX"} ${LOAD}.${quoteIdent(old)} RENAME TO ${quoteIdent(free)}`);
    taken.push(free);
  }
}

/** Remove every table and relationship from the model, and empty the database. The workbook isn't changed. */
async function clearModel() {
  const ok = await confirmIn(
    modelDoc(),
    "Clear the data model? Every table, key and relationship, and the diagram's layout, is removed, and the database is emptied. Your workbook's data isn't changed, and a Metadata sheet is kept but not read. Excel Tables won't be added again until you click Find tables.",
    { title: "Clear data model", ok: "Clear" },
  );
  if (!ok) return;
  await work("Clearing…", async () => {
    model = { ...emptyModel(), noDiscover: true };
    for (const store of [frames, readErrors, reports, relProblems]) for (const k of Object.keys(store)) delete store[k];
    selected.val = null;
    // Everything goes, including tables queries made.
    if (pgVersion.val || loaded.size) {
      await startDB();
      await query("DROP SCHEMA public CASCADE");
      await query("CREATE SCHEMA public");
    }
    loaded.clear();
    forgetData();
    needsFit = true;
    changed({ now: true });
    jolt.notify("Cleared the data model. Click Find tables to add the workbook's Excel Tables again, or import a file from the ☰ menu (Import data).", "success");
  });
}

// ---- The page --------------------------------------------------------------------------------------------

/** @type {ReturnType<typeof createDiagram> | null} */
let diagram = null;

/**
 * The document the Data model tab is in: the task pane's, or a window's when it's popped out. Its dialogs
 * open there (see promptIn), over the tab that asked.
 */
const modelDoc = () => diagram?.element.ownerDocument ?? document;
/** The diagram should fit its tables the next time it can be measured: when tables first appear. */
let needsFit = true;

/** Fit the diagram's width, if it's due and the diagram is on screen (a hidden tab has no size). */
function fitWhenShown() {
  if (!needsFit || !diagram || !model.tables.length || !diagram.element.clientWidth) return;
  needsFit = false;
  diagram.fit(true);
}
const zoomText = van.state("100%");
/** The diagram's height in pixels; kept for the session. */
let diagramHeight = 380;

/** The columns that are part of a foreign key, as "table id\u0001column key". */
const foreignKeyColumns = () => new Set(model.relationships.flatMap((r) => r.from.columns.map((k) => `${r.from.table}\u0001${k}`)));

/**
 * A table as a diagram draws it: its columns, keys first, at its place in the data model's diagram.
 * @param {ModelTable} t @param {Set<string>} fks from foreignKeyColumns
 * @returns {import("./diagram.js").DTable}
 */
function diagramTable(t, fks) {
  const cols = columnsOf(t);
  const key = t.primaryKey.map((k) => cols.find((c) => c.key === k)).filter((c) => c !== undefined);
  const rest = cols.filter((c) => !t.primaryKey.includes(c.key));
  return {
    id: t.id,
    name: t.name,
    x: t.x ?? 0,
    y: t.y ?? 0,
    missing: !!t.missing || (t.kind === "file" && !loaded.has(t.id)),
    columns: [...key, ...rest].map((c) => ({ key: c.key, name: c.name, type: c.column.declared ?? c.type, pk: t.primaryKey.includes(c.key), fk: fks.has(`${t.id}\u0001${c.key}`) })),
  };
}

/** Move a table in the data model's diagram. @param {string} id @param {number} x @param {number} y */
function moveTable(id, x, y) {
  const t = tableById(id);
  if (!t) return;
  // Corners of lines between this table and itself move with it.
  for (const r of model.relationships) if (r.from.table === id && r.to.table === id) r.corners = r.corners.map((c) => ({ x: c.x + x - (t.x ?? 0), y: c.y + y - (t.y ?? 0) }));
  t.x = x;
  t.y = y;
  changed();
}

/** Data for the diagram: the tables with their columns (keys first) and the relationships. */
function diagramData() {
  const fks = foreignKeyColumns();
  return { tables: model.tables.map((t) => diagramTable(t, fks)), relationships: model.relationships };
}

function Diagram() {
  diagram = createDiagram({
    data: diagramData,
    selected: () => selected.val,
    onSelect: (s) => {
      selected.val = s;
      diagram?.render();
    },
    onMoveTable: moveTable,
    onEnds: (id, stubs, sides, order) => {
      const r = model.relationships.find((x) => x.id === id);
      if (!r) return;
      r.stubs = stubs;
      r.sides = sides;
      if (order.from !== undefined || order.to !== undefined) r.order = order;
      else delete r.order;
      changed();
    },
    onCorners: (id, corners) => {
      const r = model.relationships.find((x) => x.id === id);
      if (!r) return;
      r.corners = corners;
      changed();
    },
    onConnect: (from, to) => relate(from, to),
  });
  diagram.onZoom((z) => (zoomText.val = `${Math.round(z * 100)}%`));
  const wrap = div({ class: "diagram", style: `height: ${diagramHeight}px` }, diagram.element);
  const grip = div({
    class: "diagram-grip",
    title: "Drag to make the diagram taller or shorter",
    onpointerdown: (/** @type {PointerEvent} */ e) => {
      const el = /** @type {HTMLElement} */ (e.currentTarget);
      el.setPointerCapture(e.pointerId);
      const y0 = e.clientY;
      const h0 = wrap.getBoundingClientRect().height;
      /** @param {PointerEvent} ev */
      const move = (ev) => {
        diagramHeight = Math.max(160, Math.min(1400, h0 + ev.clientY - y0));
        wrap.style.height = `${diagramHeight}px`;
      };
      const up = () => {
        el.removeEventListener("pointermove", /** @type {EventListener} */ (move));
        el.removeEventListener("pointerup", up);
      };
      el.addEventListener("pointermove", /** @type {EventListener} */ (move));
      el.addEventListener("pointerup", up);
    },
  });
  const d = diagram;
  // Draw once the svg is in the page, so fitting knows its size.
  requestAnimationFrame(() => {
    d.render();
    fitWhenShown();
  });
  return div(
    { class: "diagram-frame" },
    wrap,
    div(
      { class: "zoom-tools" },
      button({ title: "Zoom out", onclick: () => d.zoomBy(1 / 1.25) }, "−"),
      button({ class: "zoom-level", title: "Actual size", onclick: () => d.actualSize() }, zoomText),
      button({ title: "Zoom in", onclick: () => d.zoomBy(1.25) }, "+"),
      button({ title: "Fit every table in view", onclick: () => d.fit() }, "Fit"),
    ),
    () => (modelVersion.val >= 0 && !model.tables.length ? div({ class: "diagram-empty" }, p("No tables yet."), p({ class: "muted" }, model.noDiscover ? "The model was cleared, so Excel Tables aren't added by themselves. Click Find tables to add them, select a block of cells and click Add selected range, or import a file from the ☰ menu (Import data)." : "Make your data an Excel Table (select it, then Insert > Table or Ctrl+T) and click Find tables, or select a block of cells and click Add selected range.")) : span()),
    grip,
  );
}

/** Column types whose values a query writes without quotes. */
const BARE_TYPES = new Set(["integer", "bigint", "numeric", "double precision", "boolean"]);

/** A column by its key, with the name and type a query uses. @param {ModelTable} t @param {string} key */
const columnOf = (t, key) => columnsOf(t).find((c) => c.key === key);

/** A relationship by the names SQL uses, or null if one of its tables is gone. @param {Relationship} r @returns {import("./builder.js").Link | null} */
function linkOf(r) {
  const from = tableById(r.from.table);
  const to = tableById(r.to.table);
  if (!from || !to) return null;
  return {
    from: { table: from.name, columns: r.from.columns.map((k) => columnOf(from, k)?.name ?? k) },
    to: { table: to.name, columns: r.to.columns.map((k) => columnOf(to, k)?.name ?? k) },
  };
}

/** Every relationship in the data model by SQL names, for the builder to find joins along. @returns {import("./builder.js").Link[]} */
export const modelLinks = () => model.relationships.map(linkOf).filter(/** @param {import("./builder.js").Link | null} l @returns {l is import("./builder.js").Link} */ (l) => !!l);

/** A table's columns by the names SQL uses (none if there's no such table), for the builder's WHERE dialog. @param {string} table */
export const tableColumns = (table) => {
  const t = model.tables.find((x) => x.name === table);
  return t ? columnsOf(t).map((c) => c.name) : [];
};

/**
 * The model's tables the SQL names, and a line for each join between them: the columns its ON (or USING)
 * compares, from the query itself rather than the data model's relationships (see joinLinks). Any SQL,
 * not only what the builder can read back.
 * @param {string} sql
 */
function queryUses(sql) {
  const names = sqlNames(sql);
  const tables = model.tables.filter((t) => names.has(t.name.toLowerCase()));
  const byName = new Map(tables.map((t) => [t.name.toLowerCase(), t]));
  /** Each table's columns, by SQL name in lowercase: their keys. */
  const keys = new Map(tables.map((t) => [t.name.toLowerCase(), new Map(columnsOf(t).map((c) => [c.name.toLowerCase(), c.key]))]));
  const links = joinLinks(
    sql,
    tables.map((t) => {
      const cols = columnsOf(t);
      const name = (/** @type {string} */ k) => (cols.find((c) => c.key === k)?.name ?? k).toLowerCase();
      return { name: t.name.toLowerCase(), columns: cols.map((c) => c.name.toLowerCase()), key: t.primaryKey.map(name) };
    }),
  );
  /** @param {import("./data.js").JoinEnd} e */
  const end = (e) => ({ table: /** @type {ModelTable} */ (byName.get(e.table)).id, columns: e.columns.map((c) => keys.get(e.table)?.get(c) ?? c) });
  return { tables, relationships: links.map((l, i) => ({ id: `join${i}`, from: end(l.from), to: end(l.to) })) };
}

/**
 * The columns a join or relationship makes equal, as one key that's the same whichever end it's read from.
 * @param {{ from: import("./model.js").End, to: import("./model.js").End }} r
 */
const pairsKey = (r) =>
  r.from.columns
    .map((c, i) => [`${r.from.table}:${c}`, `${r.to.table}:${r.to.columns[i] ?? c}`].sort().join("="))
    .sort()
    .join("&");

/**
 * Which of the data model's tables and relationships the SQL uses, by id: the tables it names, and the
 * relationships one of its joins compares the columns of (either way round).
 * @param {string} sql
 * @returns {{ tables: Set<string>, relationships: Set<string> }}
 */
export function usedInQuery(sql) {
  const u = queryUses(sql);
  const joins = new Set(u.relationships.map(pairsKey));
  return { tables: new Set(u.tables.map((t) => t.id)), relationships: new Set(model.relationships.filter((r) => joins.has(pairsKey(r))).map((r) => r.id)) };
}

/** How long something the query just started to use pulses on the builder's diagram. styles.css's query-pulse is as long. */
const PULSE_MS = 1200;

/**
 * The whole data model as a diagram to build a hand-written query on by clicking (see builder.js): a
 * table's header, one of its columns, or a line. Tables can be moved, as on the Data model tab (they share
 * their places), but lines and relationships can't be changed here. The tables and lines the SQL uses glow,
 * and pulse when they've just been added.
 * @param {{ sql: { val: string }, onPick: (pick: import("./builder.js").Pick, ctrlKey: boolean) => void }} o
 *   sql: the query's SQL, a state
 */
export function ModelPicker(o) {
  const selection = van.state(/** @type {import("./diagram.js").Selection} */ (null));
  const zoom = van.state("100%");
  let fitDue = true;
  /** What the SQL uses: each id, with when it started to be used (0 for what it used when first drawn). */
  let used = { tables: /** @type {Map<string, number>} */ (new Map()), relationships: /** @type {Map<string, number>} */ (new Map()) };
  /** The ids `used` holds, to tell when they change. */
  let usedKey = "";
  /** @param {Map<string, number>} m @returns {Map<string, number | null>} */
  const ages = (m) => {
    const now = performance.now();
    return new Map([...m].map(([id, at]) => [id, at && now - at < PULSE_MS ? now - at : null]));
  };
  /** What a click on the diagram picked, by the names SQL uses. @param {import("./diagram.js").Clicked} c @returns {import("./builder.js").Pick | null} */
  const pickOf = (c) => {
    if (c.kind === "relationship") {
      const r = model.relationships.find((x) => x.id === c.id);
      const link = r && linkOf(r);
      return link ? { kind: "link", ...link } : null;
    }
    const t = tableById(c.id);
    if (!t) return null;
    if (c.kind === "table") return { kind: "table", table: t.name };
    const col = columnOf(t, c.column);
    return col ? { kind: "column", table: t.name, column: col.name, bare: BARE_TYPES.has(col.type) } : null;
  };
  const d = createDiagram({
    readOnly: true,
    data: diagramData,
    selected: () => selection.val,
    onSelect: (s) => {
      selection.val = s;
      d.render();
    },
    onMoveTable: moveTable,
    onEnds: () => {},
    onCorners: () => {},
    onConnect: () => {},
    onClick: (c, e) => {
      const pick = pickOf(c);
      if (pick) o.onPick(pick, e.ctrlKey);
    },
    inQuery: () => ({ tables: ages(used.tables), relationships: ages(used.relationships) }),
  });
  d.onZoom((z) => (zoom.val = `${Math.round(z * 100)}%`));
  const draw = () => {
    if (!d.element.isConnected) return;
    d.render();
    if (fitDue && d.element.clientWidth && model.tables.length) {
      fitDue = false;
      d.fit(true);
    }
  };
  // Again whenever the data model changes, here or on its tab.
  van.derive(() => {
    void modelVersion.val;
    requestAnimationFrame(draw);
  });
  // And when the SQL starts or stops using a table or line, but not on every keystroke. What's new since
  // last time pulses; what the SQL used when first drawn (a query opened again) only glows.
  van.derive(() => {
    void modelVersion.val;
    const next = usedInQuery(o.sql.val);
    const key = JSON.stringify([[...next.tables].sort(), [...next.relationships].sort()]);
    if (key === usedKey) return;
    const now = usedKey ? performance.now() : 0;
    /** @param {Set<string>} ids @param {Map<string, number>} was */
    const since = (ids, was) => new Map([...ids].map((id) => [id, was.get(id) ?? now]));
    used = { tables: since(next.tables, used.tables), relationships: since(next.relationships, used.relationships) };
    usedKey = key;
    requestAnimationFrame(draw);
  });
  const wrap = div({ class: "diagram builder-diagram" }, d.element);
  // A tab that was hidden has no size to fit to until it's shown.
  new ResizeObserver(() => fitDue && draw()).observe(wrap);
  return div(
    { class: "diagram-frame" },
    wrap,
    div(
      { class: "zoom-tools" },
      button({ title: "Zoom out", onclick: () => d.zoomBy(1 / 1.25) }, "−"),
      button({ class: "zoom-level", title: "Actual size", onclick: () => d.actualSize() }, zoom),
      button({ title: "Zoom in", onclick: () => d.zoomBy(1.25) }, "+"),
      button({ title: "Fit every table in view", onclick: () => d.fit() }, "Fit"),
    ),
    () => (modelVersion.val >= 0 && !model.tables.length ? div({ class: "diagram-empty" }, p("No tables yet."), p({ class: "muted" }, "Add tables on the Data model tab, then click them here to build a query.")) : span()),
  );
}

/**
 * @typedef {Record<string, { x: number, y: number }>} QueryLayout  where the user put each table in a query's
 *   diagram, by its name in lowercase
 */

/**
 * The part of the data model a query uses: the tables its SQL names, and a line for each of its joins (the
 * columns a JOIN's ON or USING compares, not the data model's relationships), as a diagram of their own.
 * It's laid out with as few lines crossing as can be found (see queryLayout); the user can move the tables
 * (and Arrange lays them out again), but can't change the lines, which follow the SQL.
 * Positions the user chose are kept in `layout`; a table the SQL starts to use is placed beside them.
 * @param {{ sql: { val: string }, layout: () => QueryLayout, setLayout: (l: QueryLayout) => void }} o
 *   sql: the query's SQL, a state; layout and setLayout: the positions kept with the query
 */
export function QueryModel(o) {
  const selection = van.state(/** @type {import("./diagram.js").Selection} */ (null));
  const empty = van.state(true);
  const zoom = van.state("100%");
  /** Positions laid out automatically, for tables the user hasn't placed. @type {Map<string, { x: number, y: number }>} */
  let auto = new Map();
  /** What was laid out last: the tables and relationships. A change lays them out again, and fits the view. */
  let shape = "";
  let fitDue = false;

  /** The model's tables the SQL names, and a line for each join between them (see queryUses). */
  const used = () => queryUses(o.sql.val);

  /** Lay the tables out again if they or their relationships changed. Tables the user placed stay put. */
  const update = () => {
    const u = used();
    empty.val = !u.tables.length;
    const now = JSON.stringify([u.tables.map((t) => [t.id, t.name, columnsOf(t).length]), u.relationships.map(relKey)]);
    if (now === shape) return;
    shape = now;
    const fks = foreignKeyColumns();
    const drawn = new Map(u.tables.map((t) => [t.id, diagramTable(t, fks)]));
    const row = (/** @type {string} */ id, /** @type {string} */ key) => Math.max(0, drawn.get(id)?.columns.findIndex((c) => c.key === key) ?? 0);
    const laid = queryLayout(
      u.tables.map((t) => ({ id: t.id, rows: drawn.get(t.id)?.columns.length ?? 1 })),
      u.relationships.map((r) => ({ from: r.from.table, fromRow: row(r.from.table, r.from.columns[0]), to: r.to.table, toRow: row(r.to.table, r.to.columns[0]) })),
    );
    // Beside the tables the user placed, if there are any: new tables keep their places relative to each other.
    const kept = o.layout();
    const placed = u.tables.filter((t) => kept[t.name.toLowerCase()]).map((t) => kept[t.name.toLowerCase()]);
    const fresh = u.tables.filter((t) => !kept[t.name.toLowerCase()]);
    if (placed.length && fresh.length) {
      const right = Math.max(...placed.map((p) => p.x)) + BOX.width + BOX.gapX + 30;
      const top = Math.min(...placed.map((p) => p.y));
      const freshLeft = Math.min(...fresh.map((t) => laid.get(t.id)?.x ?? 0));
      const freshTop = Math.min(...fresh.map((t) => laid.get(t.id)?.y ?? 0));
      for (const t of fresh) {
        const p = laid.get(t.id) ?? { x: 0, y: 0 };
        laid.set(t.id, { x: p.x - freshLeft + right, y: p.y - freshTop + top });
      }
    }
    auto = laid;
    fitDue = true;
  };

  /** A table's place: where the user put it, or where it was laid out. @param {ModelTable} t */
  const placeOf = (t) => o.layout()[t.name.toLowerCase()] ?? auto.get(t.id) ?? { x: 0, y: 0 };

  const d = createDiagram({
    readOnly: true,
    data: () => {
      const u = used();
      const fks = foreignKeyColumns();
      return {
        tables: u.tables.map((t) => ({ ...diagramTable(t, fks), ...placeOf(t) })),
        relationships: u.relationships.map((r) => ({ ...r, corners: [] })),
      };
    },
    selected: () => selection.val,
    onSelect: (s) => {
      selection.val = s;
      d.render();
    },
    onMoveTable: (id, x, y) => {
      const t = tableById(id);
      if (!t) return;
      // Every table is pinned once one is moved, so a table added to the SQL later doesn't shuffle the rest.
      const next = { ...o.layout() };
      for (const u of used().tables) next[u.name.toLowerCase()] ??= placeOf(u);
      next[t.name.toLowerCase()] = { x, y };
      o.setLayout(next);
      d.render();
    },
    onEnds: () => {},
    onCorners: () => {},
    onConnect: () => {},
  });
  d.onZoom((z) => (zoom.val = `${Math.round(z * 100)}%`));

  const draw = () => {
    if (!d.element.isConnected) return;
    d.render();
    if (fitDue && d.element.clientWidth) {
      fitDue = false;
      d.fit(true);
    }
  };
  // Again whenever the SQL or the data model changes.
  van.derive(() => {
    void o.sql.val;
    void modelVersion.val;
    update();
    requestAnimationFrame(draw);
  });
  const wrap = div({ class: "diagram query-diagram" }, d.element);
  // A tab that was hidden has no size to fit to until it's shown.
  new ResizeObserver(() => fitDue && draw()).observe(wrap);

  return details(
    { class: "panel query-model", open: true },
    summary(h2("Tables this query uses")),
    () =>
      empty.val
        ? p({ class: "muted" }, "The SQL doesn't name any of the data model's tables yet. Once it does, they're shown here with the relationships between them.")
        : p({ class: "muted" }, "Each line is one of the query's joins: the columns its ON (or USING) compares. Drag a table, or select it and use the arrow keys, to move it."),
    div(
      { class: "diagram-frame", hidden: () => empty.val },
      wrap,
      div(
        { class: "zoom-tools" },
        button({ title: "Zoom out", onclick: () => d.zoomBy(1 / 1.25) }, "−"),
        button({ class: "zoom-level", title: "Actual size", onclick: () => d.actualSize() }, zoom),
        button({ title: "Zoom in", onclick: () => d.zoomBy(1.25) }, "+"),
        button({ title: "Fit every table in view", onclick: () => d.fit() }, "Fit"),
        button(
          {
            title: "Lay the tables out again, with as few lines crossing as possible",
            onclick: () => {
              o.setLayout({});
              shape = "";
              update();
              draw();
            },
          },
          "Arrange",
        ),
      ),
    ),
  );
}

/** "Data loaded 10:42 · 4 tables · 1,234 rows", or what happens when it isn't. */
export const dataStatusText = () => {
  const s = dataStatus.val;
  return s.at ? `Data loaded ${s.at.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" })} · ${plural(s.tables, "table")} · ${plural(s.rows, "row")}` : "Data not loaded yet: it's imported the first time a query runs.";
};

function Toolbar() {
  return div(
    { class: "toolbar" },
    () =>
      dataStatus.val.at
        ? button({ onclick: reloadData, disabled: off, title: "Read every table from the workbook again, so edits are included" }, "Reload data")
        : button({ class: "primary", onclick: () => work("Loading…", () => ensureData()), disabled: off }, "Load data"),
    button({ onclick: () => work("Looking for tables…", async () => void notifyAdded(await discover({ force: true }))), disabled: off, title: "Add Excel Tables that aren't in the model yet" }, "Find tables"),
    button({ onclick: addSelectedRange, disabled: off, title: "Add the selected cells as a table (a range, which doesn't grow)" }, "Add selected range"),
    button({ class: "danger", onclick: clearModel, disabled: off, title: "Remove every table and relationship from the model, and empty the database" }, "Clear model"),
  );
}

/**
 * The ☰ menu at the top right of the Data model panel: files in and out, the workbook, and the diagram.
 * Each item gets the document it was clicked in, so file pickers and downloads work in a window of its own.
 */
function ModelMenu() {
  const open = van.state(false);
  /** @type {Document | null} */
  let listening = null;
  /** @param {PointerEvent | KeyboardEvent} e */
  const dismiss = (e) => {
    if (e instanceof KeyboardEvent ? e.key === "Escape" : !menu.contains(/** @type {Node} */ (e.target))) close();
  };
  const close = () => {
    open.val = false;
    listening?.removeEventListener("pointerdown", dismiss, true);
    listening?.removeEventListener("keydown", dismiss, true);
    listening = null;
  };
  /** @param {Event} e */
  const toggle = (e) => {
    if (open.val) return close();
    open.val = true;
    listening = /** @type {HTMLElement} */ (e.currentTarget).ownerDocument;
    listening.addEventListener("pointerdown", dismiss, true);
    listening.addEventListener("keydown", dismiss, true);
  };
  /**
   * @param {string | (() => string)} text
   * @param {(doc: Document) => unknown} run
   */
  const item = (text, run) =>
    button(
      {
        class: "menu-item",
        role: "menuitem",
        onclick: async (/** @type {Event} */ e) => {
          const doc = /** @type {HTMLElement} */ (e.currentTarget).ownerDocument;
          close();
          await run(doc);
        },
      },
      text,
    );
  /** @param {string} label @param {...HTMLElement} items */
  const group = (label, ...items) => div({ class: "menu-group", role: "group", "aria-label": label }, div({ class: "menu-label" }, label), ...items);
  const menu = div(
    { class: "model-menu" },
    button({ class: "menu-button", title: "More data model actions", "aria-label": "More data model actions", "aria-haspopup": "menu", "aria-expanded": () => String(open.val), disabled: off, onclick: toggle }, "☰"),
    () =>
      open.val
        ? div(
            { class: "menu", role: "menu" },
            group("Data model", item("Re-detect every key", () => redetect(null)), item("Auto-arrange the diagram", () => arrange())),
            group(
              "Export data",
              item(".sql file", downloadDatabase),
              item(".sql file, compressed (.sql.gz)", downloadDatabaseGz),
              item("Database snapshot (.tar.gz)", downloadSnapshot),
              item("CSV archive (.zip)", downloadExport),
            ),
            group(
              "Import data",
              IntoChoice(),
              item("File upload…", importFromFiles),
              item("URL…", () => importFromURL()),
              item("Jolt Data…", () => openJoltData()),
            ),
            group(
              "Workbook",
              item("Save the database to sheets…", saveToSheets),
              item(() => (modelVersion.val >= 0 && model.metadataSheet ? "Update the Metadata sheet" : "Write a Metadata sheet"), () => writeMetadataNow()),
            ),
          )
        : span(),
  );
  return menu;
}

/** @param {ModelTable[]} added */
function notifyAdded(added) {
  if (!added.length) return jolt.notify("Every Excel Table in the workbook is already in the model.", "info");
  jolt.notify(`Added ${added.map((t) => t.name).join(", ")} to the data model.`, "success");
  diagram?.reveal(added[0].id);
}

/** The selected table's or relationship's details, under the diagram. */
function Details() {
  return () => {
    void modelVersion.val;
    const s = selected.val;
    if (s?.kind === "table") {
      const t = tableById(s.id);
      if (t) return TableDetails(t);
    }
    if (s?.kind === "relationship") {
      const r = model.relationships.find((x) => x.id === s.id);
      if (r) return RelationshipDetails(r);
    }
    return TableList();
  };
}

/** With nothing selected: every table, with any problems, to click through to. */
function TableList() {
  if (!model.tables.length) return div();
  return div(
    { class: "panel details" },
    p({ class: "muted" }, "Click a table to see and change its columns, types and key. Drag a table by its name to move it (hold Shift to snap one attached line's angled part to a level, upright or 45° angle, pressing Shift again to move on to the next line; hold Ctrl to snap two), or select it and use the arrow keys (hold Shift to move further). Click a line to select it; click it again to add a corner, then drag the corner. Drag a selected line's end bars (or the squares on them) to make them longer or shorter, or across their table to move them to its other side. Drag from a column onto another table's key column (🔑) to relate them. Scroll to move around; Ctrl+scroll, pinch or the buttons zoom."),
    ul(
      { class: "table-list" },
      ...model.tables.map((t) => {
        const problems = (t.notes?.length ?? 0) + (readErrors[t.id] ? 1 : 0) + (reports[t.id]?.failures.length ?? 0) + (reports[t.id]?.warnings.length ?? 0);
        return li(
          button({ class: "link", onclick: () => pick(t) }, t.name),
          small({ class: "muted" }, ` ${t.missing ? "· missing from the workbook" : t.kind === "file" && !loaded.has(t.id) ? "· not loaded" : frames[t.id] ? `· ${plural(frames[t.id].rows, "row")}` : ""}${problems ? ` · ${plural(problems, "note")}` : ""}`),
        );
      }),
    ),
  );
  /** @param {ModelTable} t */
  function pick(t) {
    selected.val = { kind: "table", id: t.id };
    diagram?.reveal(t.id);
    diagram?.render();
  }
}

/** @param {ModelTable} t */
function TableDetails(t) {
  const frame = frames[t.id];
  const cols = columnsOf(t);
  const report = reports[t.id];
  const outgoing = model.relationships.filter((r) => r.from.table === t.id);
  const targets = model.tables.filter((x) => x.id !== t.id && x.primaryKey.length && !x.missing);
  const lost = frame ? missingColumns(t, frame) : [];
  return div(
    { class: "panel details" },
    div(
      { class: "details-head" },
      input({
        class: "sql-name table-name",
        value: t.name,
        spellcheck: false,
        readOnly: t.kind === "file",
        title: t.kind === "file" ? "A table loaded from a file keeps the name it has in the database" : "The table's name in SQL",
        onchange: (/** @type {Event} */ e) => {
          const el = /** @type {HTMLInputElement} */ (e.target);
          const others = model.tables.filter((x) => x.id !== t.id).map((x) => x.name);
          t.name = uniqueNames([...others, sqlName(el.value, "table")]).at(-1) ?? t.name;
          el.value = t.name;
          changed();
        },
      }),
      button({ class: "link", onclick: () => removeTable(t), disabled: off }, "Remove"),
      button({ class: "link", title: "Close", onclick: () => ((selected.val = null), diagram?.render()) }, "✕"),
    ),
    small(
      { class: "muted" },
      t.kind === "table" ? `Excel Table ${t.table}` : t.kind === "range" ? `${t.sheet}!${t.address}` : `From ${t.file}, for this session only`,
      frame ? ` · ${plural(frame.rows, "row")} × ${plural(frame.columns.length, "column")}` : "",
      t.kind === "range"
        ? label(
            { class: "inline" },
            " · ",
            input({
              type: "checkbox",
              checked: t.headers,
              onchange: async (/** @type {Event} */ e) => {
                t.headers = /** @type {HTMLInputElement} */ (e.target).checked;
                await work("Reading…", () => readFrame(t));
                changed();
              },
            }),
            " headers",
          )
        : "",
    ),
    t.kind === "file" && !loaded.has(t.id)
      ? p({ class: "warn" }, `Not loaded: this table came from ${t.file} for one session, and the database has been emptied since. Import the file again (☰ menu > Import data, into This session only) to use it, or remove it.`)
      : null,
    t.kind === "file" && loaded.has(t.id) ? p({ class: "muted" }, "Its data is only in the database, not the workbook, so it's gone when the panel closes. Its names and types are the file's; to change them, load the file into new sheets instead.") : null,
    t.missing
      ? p(
          { class: "warn" },
          `${t.kind === "table" ? `There's no Excel Table called ${t.table} in the workbook any more. Remove it, or rename the Excel Table back.` : "This range's sheet is gone."}${loaded.has(t.id) ? " Its data is still in the database: ☰ menu > Save the database to sheets puts it back." : ""}`,
        )
      : null,
    readErrors[t.id] && !t.missing ? p({ class: "warn" }, readErrors[t.id]) : null,
    ...(t.notes ?? []).map((n) => p({ class: "note" }, n)),
    lost.length ? p({ class: "warn" }, `Not in the data any more: ${lost.join(", ")}. Their settings are kept in case they come back.`) : null,
    report ? ImportNotes(report) : null,
    cols.length
      ? div(
          { class: "grid-wrap" },
          table(
            { class: "columns-grid" },
            colgroup(col({ class: "key" }), col({ class: "name" }), col({ class: "type" }), col({ class: "refs" })),
            thead(tr(th({ title: "Part of the primary key" }, "Key"), th("SQL name"), th("Type"), th("References"))),
            tbody(
              ...cols.map((c) => {
                const rel = outgoing.find((r) => r.from.columns.includes(c.key));
                const current = rel ? `${rel.to.table}` : "";
                return tr(
                  td(
                    input({
                      type: "checkbox",
                      checked: t.primaryKey.includes(c.key),
                      disabled: off,
                      "aria-label": `${c.name} is part of the primary key`,
                      onchange: (/** @type {Event} */ e) => {
                        const on = /** @type {HTMLInputElement} */ (e.target).checked;
                        setKey(t, on ? [...t.primaryKey, c.key] : t.primaryKey.filter((k) => k !== c.key));
                      },
                    }),
                  ),
                  td(
                    input({
                      class: "sql-name",
                      value: c.name,
                      spellcheck: false,
                      readOnly: t.kind === "file",
                      title: c.label !== c.name ? `Excel header: ${c.label}` : "The column's name in SQL",
                      onchange: (/** @type {Event} */ e) => {
                        const el = /** @type {HTMLInputElement} */ (e.target);
                        const name = sqlName(el.value, c.name);
                        const others = cols.filter((x) => x.key !== c.key).map((x) => x.name);
                        const unique = uniqueNames([...others, name]).at(-1) ?? name;
                        const setting = { ...(t.columns[c.key] ?? {}) };
                        if (unique === c.column.name) delete setting.name;
                        else setting.name = unique;
                        if (setting.name || setting.type) t.columns[c.key] = setting;
                        else delete t.columns[c.key];
                        changed();
                      },
                    }),
                    c.label !== c.name ? small({ class: "muted header-label" }, c.label) : null,
                  ),
                  td(
                    select(
                      {
                        "aria-label": `Type of ${c.name}`,
                        disabled: t.kind === "file",
                        onchange: (/** @type {Event} */ e) => {
                          const v = /** @type {HTMLSelectElement} */ (e.target).value;
                          const setting = { ...(t.columns[c.key] ?? {}) };
                          if (v === "auto") delete setting.type;
                          else setting.type = /** @type {SqlType} */ (v);
                          if (setting.name || setting.type) t.columns[c.key] = setting;
                          else delete t.columns[c.key];
                          changed();
                        },
                      },
                      option({ value: "auto", selected: c.auto }, c.column.declared ? c.column.declared : `auto (${c.inferred})`),
                      ...SQL_TYPES.map((ty) => option({ value: ty, selected: !c.auto && c.type === ty }, ty)),
                    ),
                    c.notNull ? small({ class: "muted header-label", title: "Set in the Metadata sheet or the file it came from" }, "not null") : null,
                  ),
                  td(
                    select(
                      {
                        "aria-label": `What ${c.name} refers to`,
                        onchange: (/** @type {Event} */ e) => {
                          const v = /** @type {HTMLSelectElement} */ (e.target).value;
                          if (rel) deleteRelationship(rel);
                          if (v) relate({ table: t.id, column: c.key }, { table: v });
                        },
                      },
                      option({ value: "", selected: !current }, "—"),
                      ...targets.map((x) => {
                        const keyCols = columnsOf(x).filter((k) => x.primaryKey.includes(k.key)).map((k) => k.name);
                        return option({ value: x.id, selected: current === x.id }, `${x.name} (${keyCols.join(", ")})`);
                      }),
                    ),
                  ),
                );
              }),
            ),
          ),
        )
      : null,
    div(
      { class: "toolbar" },
      t.kind === "file" ? null : button({ class: "link", onclick: () => redetect(t), disabled: off }, "Re-detect keys"),
      t.kind === "file" ? small({ class: "muted" }, "Key from the file.") : t.keySource === "user" ? small({ class: "muted" }, "Key set by you.") : t.primaryKey.length ? small({ class: "muted" }, "Key detected from the data.") : null,
    ),
  );
}

/** What happened when a table was imported. @param {ImportReport} report */
function ImportNotes(report) {
  const items = [
    ...report.failures.map((f) => `${f.column}: ${plural(f.count, "value")} couldn't be read as ${f.type}, so ${f.count === 1 ? "it's" : "they're"} NULL (for example ${f.examples.map((x) => `"${x}"`).join(", ")}).`),
    ...report.warnings,
  ];
  if (!items.length) return p({ class: "ok" }, `Imported ${plural(report.rows, "row")}.`);
  return div(p({ class: "muted" }, `Imported ${plural(report.rows, "row")}, with these problems:`), ul({ class: "notes" }, ...items.map((i) => li({ class: "warn" }, i))));
}

/** @param {Relationship} r */
function RelationshipDetails(r) {
  const from = tableById(r.from.table);
  const to = tableById(r.to.table);
  if (!from || !to) return div();
  const fc = columnsOf(from);
  const tc = columnsOf(to);
  /** @param {EffColumn[]} cols @param {string[]} keys */
  const names = (cols, keys) => keys.map((k) => cols.find((c) => c.key === k)?.name ?? k).join(", ");
  return div(
    { class: "panel details" },
    div(
      { class: "details-head" },
      h3(`${from.name}.${names(fc, r.from.columns)} → ${to.name}.${names(tc, r.to.columns)}`),
      button({ class: "link", title: "Close", onclick: () => ((selected.val = null), diagram?.render()) }, "✕"),
    ),
    p(
      { class: "muted" },
      `Each row of ${from.name} refers to one row of ${to.name} by its key. ${r.source === "auto" ? "Found from the column names and the data." : "Added by you."}`,
    ),
    relProblems[r.id] ? p({ class: "warn" }, relProblems[r.id]) : loaded.has(from.id) && loaded.has(to.id) ? p({ class: "ok" }, "Every reference has a match.") : null,
    p({ class: "muted" }, "Click the line again to add a corner. Drag a corner to move it (hold Shift to snap the segment before it to a level, upright or 45° angle; press Shift again while dragging to snap the segment after it instead; hold Ctrl to snap both); double-click it to remove it. Drag either end's bar or square to make it longer or shorter, or across its table to move it to the other side."),
    div(
      { class: "toolbar" },
      r.corners.length ? button({ onclick: () => ((r.corners = []), changed()) }, "Straighten") : null,
      button({ onclick: () => deleteRelationship(r), disabled: off }, "Delete relationship"),
    ),
  );
}

/** The Data model tab. */
export const ModelTab = () =>
  div(
    { class: "model-tab" },
    () => (joltDataOpen.val ? JoltData() : span()),
    div(
      { class: "panel model-main" },
      div({ class: "model-head" }, h2("Data model"), small({ class: "muted" }, () => `· ${dataStatusText()}`), ModelMenu()),
      p(
        { class: "muted" },
        () =>
          `The tables your queries can use, and how they relate. ${modelVersion.val >= 0 && model.noDiscover ? "The model was cleared, so Excel Tables are only added when you click Find tables." : "Every Excel Table in the workbook is included."} Keys are found from columns whose names end in _id; check them, and the type each column is imported as.`,
      ),
      Toolbar(),
      Diagram(),
    ),
    Details(),
  );

/**
 * Redraw the diagram, for when its tab is shown again. `refit` fits it to its new width, for when it moves
 * into or out of a window of its own.
 */
export function showModel(refit = false) {
  if (refit) needsFit = true;
  requestAnimationFrame(() => {
    diagram?.render();
    fitWhenShown();
  });
}
