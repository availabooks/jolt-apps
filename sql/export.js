// @ts-check
import { inferSqlType, safeFileName, sqlName, uniqueNames } from "./data.js";

/**
 * The CSV export: a CSV file for each table and a metadata.json that describes them: each table's columns,
 * PostgreSQL types, NOT NULLs and primary key, the foreign keys between them, and the diagram's layout.
 * Pure functions, with no Office or database calls. Reading a package gives the same tables and foreign
 * keys a database file does (see dump.js), so both are loaded the same way.
 *
 * In the CSVs, a value is PostgreSQL's text for it. A missing value (NULL) is an empty field, and an empty
 * text value is a pair of quotes (""), so the two stay apart.
 *
 * @typedef {import("./dump.js").DumpTable} DumpTable
 * @typedef {import("./dump.js").DumpForeignKey} DumpForeignKey
 * @typedef {import("./metadata.js").DiagramLayout} DiagramLayout
 * @typedef {import("./metadata.js").LinkLayout} LinkLayout
 * @typedef {{ tables: Record<string, { x: number, y: number }>, links: Record<string, LinkLayout> }} Layout
 *   by table name, and by foreign key name ("orders_customer_id_fkey")
 */

export const EXPORT_FORMAT = "sql-for-excel-export";

/** A foreign key's name, as the Metadata sheet writes it too. @param {{ table: string, columns: string[] }} fk */
export const fkName = (fk) => `${fk.table}_${fk.columns.join("_")}_fkey`;

/** One CSV field: quoted when it needs to be, or always for text, so an empty string differs from NULL. @param {string | null} v */
function field(v) {
  if (v === null) return "";
  return `"${v.replace(/"/g, '""')}"`;
}

/** A table as CSV: a header row of column names, then the rows, with Windows line ends for Excel. @param {DumpTable} t */
export function tableCsv(t) {
  const lines = [t.columns.map((c) => field(c.name)).join(",")];
  for (const r of t.rows) lines.push(r.map(field).join(","));
  return lines.join("\r\n") + "\r\n";
}

/**
 * Read CSV text: fields separated by commas, quoted with double quotes ("" inside quotes is one quote), and
 * rows ending in \n or \r\n. An empty field with no quotes is null; a byte order mark at the start is skipped.
 * @param {string} text
 * @returns {(string | null)[][]}
 */
export function parseCsv(text) {
  /** @type {(string | null)[][]} */
  const rows = [];
  /** @type {(string | null)[]} */
  let row = [];
  let i = text.charCodeAt(0) === 0xfeff ? 1 : 0;
  const n = text.length;
  while (i <= n) {
    let value = /** @type {string | null} */ (null);
    if (text[i] === '"') {
      let s = "";
      i++;
      while (i < n) {
        if (text[i] === '"') {
          if (text[i + 1] === '"') {
            s += '"';
            i += 2;
          } else {
            i++;
            break;
          }
        } else s += text[i++];
      }
      value = s;
      // Anything between the closing quote and the separator is kept, as spreadsheets do.
      while (i < n && text[i] !== "," && text[i] !== "\n" && text[i] !== "\r") value += text[i++];
    } else {
      let j = i;
      while (j < n && text[j] !== "," && text[j] !== "\n" && text[j] !== "\r") j++;
      value = j > i ? text.slice(i, j) : null;
      i = j;
    }
    row.push(value);
    if (text[i] === ",") {
      i++;
      continue;
    }
    // End of a row (or of the text).
    if (text[i] === "\r") i++;
    if (text[i] === "\n") i++;
    if (!(row.length === 1 && row[0] === null && i >= n)) rows.push(row);
    row = [];
    if (i >= n) break;
  }
  return rows;
}

/**
 * The files of an export: a CSV for each table, and metadata.json.
 * @param {{ version: string, made: Date, tables: DumpTable[], foreignKeys: DumpForeignKey[], layout: Layout }} e
 * @returns {{ name: string, text: string }[]}
 */
export function buildExport({ version, made, tables, foreignKeys, layout }) {
  const files = uniqueNames(tables.map((t) => safeFileName(t.name))).map((n) => `${n}.csv`);
  const meta = {
    format: EXPORT_FORMAT,
    version: 1,
    made: made.toISOString(),
    postgresql: version,
    note: "A CSV file for each table, with PostgreSQL's text for each value; an empty field is NULL. Load it in SQL for Excel: Data model > ☰ menu > Import data (choose the .zip, or the CSV files and metadata.json).",
    tables: tables.map((t, i) => ({
      name: t.name,
      file: files[i],
      rows: t.rows.length,
      columns: t.columns.map((c) => ({ name: c.name, type: c.type, notNull: c.notNull })),
      primaryKey: t.primaryKey,
      ...(layout.tables[t.name] ?? {}),
    })),
    foreignKeys: foreignKeys.map((f) => {
      const name = fkName(f);
      const l = layout.links[name];
      return {
        name,
        table: f.table,
        columns: f.columns,
        references: f.refTable,
        referencedColumns: f.refColumns,
        valid: f.valid,
        corners: l?.corners ?? [],
        startSide: l?.sides.from === 1 ? "right" : l?.sides.from === -1 ? "left" : null,
        startLength: l?.stubs.from ?? null,
        endSide: l?.sides.to === 1 ? "right" : l?.sides.to === -1 ? "left" : null,
        endLength: l?.stubs.to ?? null,
        startOrder: l?.order.from ?? null,
        endOrder: l?.order.to ?? null,
      };
    }),
  };
  return [...tables.map((t, i) => ({ name: files[i], text: tableCsv(t) })), { name: "metadata.json", text: JSON.stringify(meta, null, 2) + "\n" }];
}

/** The file name without folders, lowercase. @param {string} name */
const base = (name) => name.replace(/^.*[\\/]/, "").toLowerCase();

/**
 * Read an export back: the tables (with their rows as text), the foreign keys and the layout. Without a
 * metadata.json, each CSV is a table named after its file, with the types its values suggest. Throws an
 * Error with a message for the user when there's nothing to load.
 * @param {{ name: string, text: string }[]} files the CSVs and metadata.json, from a .zip or chosen together
 * @returns {{ tables: DumpTable[], foreignKeys: DumpForeignKey[], layout: DiagramLayout, problems: string[] }}
 */
export function parseExport(files) {
  const metaFile = files.find((f) => base(f.name) === "metadata.json");
  const csvs = new Map(files.filter((f) => /\.csv$/i.test(f.name)).map((f) => [base(f.name), f]));
  if (!csvs.size) throw new Error("There are no .csv files to load. Choose the .zip from Export, or its CSV files and metadata.json together.");
  /** @type {string[]} */
  const problems = [];
  /** @type {DiagramLayout} */
  const layout = { tables: new Map(), links: new Map() };
  if (!metaFile) {
    // Just CSVs: each is a table, with the types its values suggest.
    /** @type {DumpTable[]} */
    const tables = [];
    const names = uniqueNames([...csvs.keys()].map((n) => sqlName(n.replace(/\.csv$/i, ""), "table")));
    [...csvs.values()].forEach((f, i) => {
      const [header = [], ...rows] = parseCsv(f.text);
      const cols = uniqueNames(header.map((h, c) => sqlName(h ?? "", `column_${c + 1}`)));
      tables.push({
        name: names[i],
        columns: cols.map((name, c) => ({ name, type: inferSqlType(rows.map((r) => r[c] ?? null), []), notNull: false })),
        rows: rows.map((r) => cols.map((_, c) => r[c] ?? null)),
        primaryKey: [],
      });
    });
    problems.push("There was no metadata.json, so the column types were guessed from the values, and there are no keys or relationships.");
    return { tables, foreignKeys: [], layout, problems };
  }
  /** @type {any} */
  let meta;
  try {
    meta = JSON.parse(metaFile.text);
  } catch {
    throw new Error("metadata.json isn't valid JSON.");
  }
  if (meta?.format !== EXPORT_FORMAT) throw new Error("That metadata.json isn't from an SQL for Excel export.");
  if (meta.version !== 1) throw new Error(`This export is version ${meta.version}. This version of SQL for Excel reads version 1.`);
  /** @type {DumpTable[]} */
  const tables = [];
  for (const t of Array.isArray(meta.tables) ? meta.tables : []) {
    if (!t?.name || !Array.isArray(t.columns)) continue;
    const f = csvs.get(base(String(t.file ?? `${t.name}.csv`)));
    if (!f) {
      problems.push(`${t.name}: its file ${t.file} is missing, so it wasn't loaded`);
      continue;
    }
    const columns = t.columns.filter((c) => c?.name).map((c) => ({ name: String(c.name), type: String(c.type || "text"), notNull: c.notNull === true }));
    const [header = [], ...rows] = parseCsv(f.text);
    // Columns are matched by name, so a CSV whose columns were moved still loads.
    const at = columns.map((c) => header.findIndex((h) => (h ?? "").trim().toLowerCase() === c.name.toLowerCase()));
    const lost = columns.filter((_, i) => at[i] < 0).map((c) => c.name);
    if (lost.length) problems.push(`${t.name}: ${lost.join(", ")} ${lost.length === 1 ? "isn't" : "aren't"} in ${f.name}, so ${lost.length === 1 ? "it's" : "they're"} empty`);
    tables.push({
      name: String(t.name),
      columns,
      rows: rows.map((r) => at.map((i) => (i < 0 ? null : (r[i] ?? null)))),
      primaryKey: Array.isArray(t.primaryKey) ? t.primaryKey.map(String) : [],
    });
    if (typeof t.x === "number" && typeof t.y === "number") layout.tables.set(String(t.name).toLowerCase(), { x: t.x, y: t.y });
  }
  const names = new Set(tables.map((t) => t.name));
  /** @type {DumpForeignKey[]} */
  const foreignKeys = [];
  for (const f of Array.isArray(meta.foreignKeys) ? meta.foreignKeys : []) {
    if (!names.has(f?.table) || !names.has(f?.references) || !Array.isArray(f.columns) || !Array.isArray(f.referencedColumns)) continue;
    const fk = { table: String(f.table), columns: f.columns.map(String), refTable: String(f.references), refColumns: f.referencedColumns.map(String), valid: f.valid !== false };
    foreignKeys.push(fk);
    /** @param {unknown} s @returns {1 | -1 | undefined} */
    const side = (s) => (s === "right" ? 1 : s === "left" ? -1 : undefined);
    /** @type {LinkLayout} */
    const l = {
      corners: (Array.isArray(f.corners) ? f.corners : []).filter((p) => typeof p?.x === "number" && typeof p?.y === "number").map((p) => ({ x: p.x, y: p.y })),
      stubs: {},
      sides: {},
      order: {},
    };
    if (typeof f.startOrder === "number") l.order.from = f.startOrder;
    if (typeof f.endOrder === "number") l.order.to = f.endOrder;
    if (typeof f.startLength === "number") l.stubs.from = f.startLength;
    if (typeof f.endLength === "number") l.stubs.to = f.endLength;
    const sf = side(f.startSide);
    const st = side(f.endSide);
    if (sf) l.sides.from = sf;
    if (st) l.sides.to = st;
    layout.links.set(String(f.name || fkName(fk)).toLowerCase(), l);
  }
  return { tables, foreignKeys, layout, problems };
}

// ---- Jolt Data: datasets to practise with ----------------------------------------------------------------

/**
 * Where the list of Jolt Data's datasets is: datasets/index.json in the availabooks/data repo, read through
 * jsDelivr (as the Datasets app reads it). Each dataset is a .zip that Export data makes, so it imports like one.
 */
export const DATASETS_URL = "https://cdn.jsdelivr.net/gh/availabooks/data@main/datasets/index.json";
export const DATASETS_FORMAT = "jolt-datasets";

/**
 * @typedef {{ id: string, name: string, description: string, url: string, tables: number | null, rows: number | null }} Dataset
 *   url: the .zip's full address
 */

/**
 * The datasets in index.json, with each file's address made absolute (a file is relative to the index).
 * Entries without a name or a file are skipped. Throws an Error with a message for the user if it isn't a
 * list of datasets this version can read. (As the Datasets app's datasets.js.)
 * @param {string} text index.json's text @param {string} indexUrl where it came from
 * @returns {Dataset[]}
 */
export function parseDatasets(text, indexUrl) {
  /** @type {any} */
  let index;
  try {
    index = JSON.parse(text);
  } catch {
    throw new Error("The list of datasets isn't valid JSON.");
  }
  if (index?.format !== DATASETS_FORMAT) throw new Error("The list of datasets isn't in the format this app reads.");
  if (index.version !== 1) throw new Error(`The list of datasets is version ${index.version}. This version of SQL for Excel reads version 1.`);
  /** @param {unknown} n */
  const count = (n) => (typeof n === "number" && Number.isFinite(n) ? n : null);
  return (Array.isArray(index.datasets) ? index.datasets : [])
    .filter((/** @type {any} */ d) => d?.name && d?.file)
    .map((/** @type {any} */ d) => ({
      id: String(d.id ?? d.file),
      name: String(d.name),
      description: String(d.description ?? ""),
      url: new URL(String(d.file), indexUrl).href,
      tables: count(d.tables),
      rows: count(d.rows),
    }));
}

/** "3 tables · 1,250 rows", from what the index says, or "". @param {Dataset} d */
export function datasetSize(d) {
  /** @param {number} n @param {string} w */
  const count = (n, w) => `${n.toLocaleString()} ${w}${n === 1 ? "" : "s"}`;
  return [d.tables === null ? "" : count(d.tables, "table"), d.rows === null ? "" : count(d.rows, "row")].filter(Boolean).join(" · ");
}
