// @ts-check
import { SQL_TYPES, uniqueNames } from "./data.js";
import { newId, relKey } from "./model.js";

/**
 * The Metadata sheet: the data model written into the workbook, one row per column, so the model can be
 * read from the workbook instead of guessed from the data. It holds each table's SQL name and where its data
 * is, and for each column its SQL name, Excel header, type, place in the primary key, NOT NULL, and what it
 * refers to. A column in more than one foreign key lists each reference, separated by "; ", with the
 * foreign keys' names in the same order.
 *
 * Beside it, a second Table holds the diagram's layout: where each table is, and for each link (named by
 * its foreign key) its corners and which side and how far each end comes out of its field.
 *
 * Pure functions, with no Office calls: the rows from a model, the model from the rows.
 *
 * @typedef {import("./model.js").Model} Model
 * @typedef {import("./model.js").ModelTable} ModelTable
 * @typedef {import("./model.js").EffColumn} EffColumn
 * @typedef {import("./data.js").SqlType} SqlType
 * @typedef {{ name: string, header: string, type: SqlType | null, key: number | null, notNull: boolean, references: string[], foreignKeys: string[] }} MetaColumn
 *   references: "table.column" for each foreign key the column is part of; foreignKeys: their names, in the same order
 * @typedef {{ name: string, source: string, columns: MetaColumn[] }} MetaTable  source: an Excel Table's name, or Sheet!A1:D20
 * @typedef {{ table: string, columns: string[], refTable: string, refColumns: string[] }} MetaForeignKey
 *   table and refTable are SQL table names; columns are Excel headers, refColumns SQL column names
 * @typedef {{ tables: MetaTable[], foreignKeys: MetaForeignKey[] }} Metadata
 * @typedef {{ x: number, y: number }} Point
 * @typedef {{ corners: Point[], stubs: { from?: number, to?: number }, sides: { from?: 1 | -1, to?: 1 | -1 }, order: { from?: number, to?: number } }} LinkLayout
 * @typedef {{ tables: Map<string, Point>, links: Map<string, LinkLayout> }} DiagramLayout  keys lowercase: table names, foreign key names
 */

/** The sheet and the Excel Table that hold the metadata. The Table is how it's found, so the sheet can be renamed. */
export const METADATA_SHEET = "Metadata";
export const METADATA_TABLE = "SqlMetadata";

export const METADATA_HEADER = ["Table", "Source", "Column", "Excel header", "Type", "Key", "Not null", "References", "Foreign key"];

/** The Table beside it with the diagram's layout. */
export const DIAGRAM_TABLE = "SqlDiagram";
export const DIAGRAM_HEADER = ["Item", "Name", "X", "Y", "Corners", "Start side", "Start length", "End side", "End length", "Start order", "End order"];

/**
 * A relationship's foreign key name, as the metadata writes it: "orders_customer_id_fkey".
 * @param {ModelTable} t the table it's from @param {import("./model.js").Relationship} rel @param {EffColumn[]} cols t's columns
 */
export const foreignKeyName = (t, rel, cols) => `${t.name}_${rel.from.columns.map((k) => cols.find((x) => x.key === k)?.name ?? k).join("_")}_fkey`;

/** Where a model table's data is, as the Source column writes it, or null for one that isn't in the workbook. @param {ModelTable} t */
export const sourceOf = (t) => (t.kind === "table" ? (t.table ?? null) : t.kind === "range" ? `${t.sheet}!${t.address}` : null);

/**
 * The metadata rows for a model: every table whose data is in the workbook, one row per column.
 * @param {Model} model @param {(t: ModelTable) => EffColumn[]} columnsOf
 * @returns {(string | number | boolean)[][]}
 */
export function buildMetadata(model, columnsOf) {
  /** @type {(string | number | boolean)[][]} */
  const rows = [];
  const byId = new Map(model.tables.map((t) => [t.id, t]));
  for (const t of model.tables) {
    const source = sourceOf(t);
    if (!source) continue;
    const cols = columnsOf(t);
    for (const c of cols) {
      const rels = model.relationships.filter((r) => r.from.table === t.id && r.from.columns.includes(c.key));
      const references = rels.map((rel) => {
        const to = byId.get(rel.to.table);
        const target = rel.to.columns[rel.from.columns.indexOf(c.key)];
        return `${to?.name ?? "?"}.${(to ? columnsOf(to) : []).find((x) => x.key === target)?.name ?? target}`;
      });
      const foreignKeys = rels.map((rel) => foreignKeyName(t, rel, cols));
      const key = t.primaryKey.indexOf(c.key);
      rows.push([t.name, source, c.name, c.key, c.type, key >= 0 ? key + 1 : "", !!c.notNull, references.join("; "), foreignKeys.join("; ")]);
    }
  }
  return rows;
}

/** @param {unknown} v */
const text = (v) => (v === null || v === undefined ? "" : String(v).trim());
/** "a; b" → ["a", "b"]. @param {unknown} v */
const list = (v) => text(v).split(";").map((s) => s.trim()).filter(Boolean);
/** @param {unknown} v */
const yes = (v) => v === true || /^(true|yes|y|1|x)$/i.test(text(v));

/**
 * Read the metadata from its cells (the header row first). Columns are found by their headers, so they can be
 * moved; rows without a table or a column are skipped.
 * @param {unknown[][]} values
 * @returns {Metadata | null} null if it doesn't look like metadata
 */
export function parseMetadata(values) {
  const header = (values[0] ?? []).map((h) => text(h).toLowerCase());
  /** @param {string} name */
  const at = (name) => header.indexOf(name.toLowerCase());
  const col = { table: at("Table"), source: at("Source"), column: at("Column"), header: at("Excel header"), type: at("Type"), key: at("Key"), notNull: at("Not null"), references: at("References"), fk: at("Foreign key") };
  if (col.table < 0 || col.source < 0 || (col.column < 0 && col.header < 0)) return null;
  /** @type {Map<string, MetaTable>} */
  const tables = new Map();
  for (const row of values.slice(1)) {
    const name = text(row[col.table]);
    const source = text(row[col.source]);
    const header = text(row[col.header >= 0 ? col.header : col.column]);
    if (!name || !source || !header) continue;
    const type = text(row[col.type]).toLowerCase();
    const key = Number(text(row[col.key]));
    let t = tables.get(name.toLowerCase());
    if (!t) tables.set(name.toLowerCase(), (t = { name, source, columns: [] }));
    t.columns.push({
      name: text(row[col.column]) || header,
      header,
      type: SQL_TYPES.includes(/** @type {SqlType} */ (type)) ? /** @type {SqlType} */ (type) : null,
      key: Number.isInteger(key) && key > 0 ? key : null,
      notNull: col.notNull >= 0 && yes(row[col.notNull]),
      references: col.references >= 0 ? list(row[col.references]) : [],
      foreignKeys: col.fk >= 0 ? list(row[col.fk]) : [],
    });
  }
  /** @type {Map<string, MetaForeignKey>} */
  const fks = new Map();
  for (const t of tables.values()) {
    for (const c of t.columns) {
      c.references.forEach((ref, i) => {
        const dot = ref.lastIndexOf(".");
        if (dot <= 0) return;
        const refTable = ref.slice(0, dot);
        // Columns of one foreign key share its name; without one, columns that refer to the same table belong together.
        const id = `${t.name}\u0001${c.foreignKeys[i] || refTable}`.toLowerCase();
        let fk = fks.get(id);
        if (!fk) fks.set(id, (fk = { table: t.name, columns: [], refTable, refColumns: [] }));
        fk.columns.push(c.header);
        fk.refColumns.push(ref.slice(dot + 1));
      });
    }
  }
  return { tables: [...tables.values()], foreignKeys: [...fks.values()] };
}

/**
 * Apply metadata to the model: each table it lists that's in the model (matched by Source) takes the
 * metadata's SQL name, column names, types, NOT NULLs and primary key, and the foreign keys between them
 * become its relationships. Relationships that are already there keep their corners. Changes the model in
 * place, and returns the ids of the tables the metadata covered, which then need no key detection.
 * @param {Model} model @param {Metadata} meta
 * @returns {Set<string>}
 */
export function applyMetadata(model, meta) {
  /** @type {Map<string, { t: ModelTable, mt: MetaTable }>} by SQL name, lowercase */
  const covered = new Map();
  for (const mt of meta.tables) {
    const t = model.tables.find((x) => sourceOf(x)?.toLowerCase() === mt.source.toLowerCase());
    if (!t) continue;
    covered.set(mt.name.toLowerCase(), { t, mt });
  }
  const ids = new Set([...covered.values()].map((c) => c.t.id));
  // The metadata's names, made unique against the tables it doesn't cover.
  const others = model.tables.filter((t) => !ids.has(t.id)).map((t) => t.name);
  for (const { t, mt } of covered.values()) {
    t.name = uniqueNames([...others, mt.name]).at(-1) ?? mt.name;
    others.push(t.name);
    t.columns = {};
    for (const c of mt.columns) t.columns[c.header] = { name: c.name, ...(c.type ? { type: c.type } : {}), ...(c.notNull ? { notNull: true } : {}) };
    t.primaryKey = mt.columns.filter((c) => c.key !== null).sort((a, b) => /** @type {number} */ (a.key) - /** @type {number} */ (b.key)).map((c) => c.header);
    t.keySource = "user";
    t.notes = [];
  }
  /** @type {{ from: import("./model.js").End, to: import("./model.js").End }[]} */
  const wanted = [];
  for (const fk of meta.foreignKeys) {
    const from = covered.get(fk.table.toLowerCase());
    const to = covered.get(fk.refTable.toLowerCase());
    if (!from || !to) continue;
    const toColumns = fk.refColumns.map((name) => to.mt.columns.find((c) => c.name.toLowerCase() === name.toLowerCase())?.header ?? name);
    wanted.push({ from: { table: from.t.id, columns: fk.columns }, to: { table: to.t.id, columns: toColumns } });
  }
  const keep = new Set(wanted.map(relKey));
  model.relationships = model.relationships.filter((r) => !ids.has(r.from.table) || keep.has(relKey(r)));
  const have = new Set(model.relationships.map(relKey));
  for (const w of wanted) if (!have.has(relKey(w))) model.relationships.push({ id: newId(), ...w, source: "user", corners: [] });
  return ids;
}

// ---- The diagram's layout --------------------------------------------------------------------------------

/** A number rounded for the sheet. @param {number} n */
const round = (n) => Math.round(n * 100) / 100;
/** @param {1 | -1 | undefined} side */
const sideText = (side) => (side === 1 ? "right" : side === -1 ? "left" : "");

/**
 * The layout rows: a "table" row with each table's position, then a "link" row for each relationship with
 * its corners ("x,y; x,y") and each end's side, stub length and order among the other lines on that side
 * of its field (blank: chosen automatically).
 * @param {Model} model @param {(t: ModelTable) => EffColumn[]} columnsOf
 * @returns {(string | number)[][]}
 */
export function buildDiagram(model, columnsOf) {
  /** @type {(string | number)[][]} */
  const rows = [];
  const shown = model.tables.filter((t) => sourceOf(t));
  for (const t of shown) rows.push(["table", t.name, round(t.x ?? 0), round(t.y ?? 0), "", "", "", "", "", "", ""]);
  const ids = new Set(shown.map((t) => t.id));
  for (const r of model.relationships) {
    const from = model.tables.find((t) => t.id === r.from.table);
    if (!from || !ids.has(from.id) || !ids.has(r.to.table)) continue;
    rows.push([
      "link",
      foreignKeyName(from, r, columnsOf(from)),
      "",
      "",
      r.corners.map((c) => `${round(c.x)},${round(c.y)}`).join("; "),
      sideText(r.sides?.from),
      r.stubs?.from ?? "",
      sideText(r.sides?.to),
      r.stubs?.to ?? "",
      r.order?.from ?? "",
      r.order?.to ?? "",
    ]);
  }
  return rows;
}

/** @param {unknown} v */
const num = (v) => {
  const n = typeof v === "number" ? v : Number(text(v));
  return text(v) !== "" && Number.isFinite(n) ? n : undefined;
};
/** @param {unknown} v @returns {1 | -1 | undefined} */
const side = (v) => (/^r/i.test(text(v)) ? 1 : /^l/i.test(text(v)) ? -1 : undefined);

/**
 * Read the layout from its cells (the header row first). Columns are found by their headers.
 * @param {unknown[][]} values
 * @returns {DiagramLayout | null}
 */
export function parseDiagram(values) {
  const header = (values[0] ?? []).map((h) => text(h).toLowerCase());
  /** @param {string} name */
  const at = (name) => header.indexOf(name.toLowerCase());
  const col = Object.fromEntries(DIAGRAM_HEADER.map((h) => [h, at(h)]));
  if (col.Item < 0 || col.Name < 0) return null;
  /** @type {DiagramLayout} */
  const out = { tables: new Map(), links: new Map() };
  for (const row of values.slice(1)) {
    const item = text(row[col.Item]).toLowerCase();
    const name = text(row[col.Name]).toLowerCase();
    if (!name) continue;
    if (item === "table") {
      const x = num(row[col.X]);
      const y = num(row[col.Y]);
      if (x !== undefined && y !== undefined) out.tables.set(name, { x, y });
    } else if (item === "link") {
      const corners = list(row[col.Corners])
        .map((p) => p.split(",").map((s) => Number(s.trim())))
        .filter((p) => p.length === 2 && p.every(Number.isFinite))
        .map(([x, y]) => ({ x, y }));
      /** @type {LinkLayout} */
      const layout = { corners, stubs: {}, sides: {}, order: {} };
      const of = num(row[col["Start order"]]);
      const ot = num(row[col["End order"]]);
      if (of !== undefined) layout.order.from = of;
      if (ot !== undefined) layout.order.to = ot;
      const sf = num(row[col["Start length"]]);
      const st = num(row[col["End length"]]);
      if (sf !== undefined) layout.stubs.from = sf;
      if (st !== undefined) layout.stubs.to = st;
      const df = side(row[col["Start side"]]);
      const dt = side(row[col["End side"]]);
      if (df) layout.sides.from = df;
      if (dt) layout.sides.to = dt;
      out.links.set(name, layout);
    }
  }
  return out;
}

/**
 * Apply a layout: tables move to their positions, and links take their corners, sides, stub lengths and order.
 * Tables and links it doesn't mention keep theirs. Changes the model in place.
 * @param {Model} model @param {DiagramLayout} layout @param {(t: ModelTable) => EffColumn[]} columnsOf
 */
export function applyDiagram(model, layout, columnsOf) {
  for (const t of model.tables) {
    const p = layout.tables.get(t.name.toLowerCase());
    if (p) {
      t.x = p.x;
      t.y = p.y;
    }
  }
  for (const r of model.relationships) {
    const from = model.tables.find((t) => t.id === r.from.table);
    if (!from) continue;
    const l = layout.links.get(foreignKeyName(from, r, columnsOf(from)).toLowerCase());
    if (!l) continue;
    r.corners = l.corners;
    if (Object.keys(l.stubs).length) r.stubs = l.stubs;
    else delete r.stubs;
    if (Object.keys(l.sides).length) r.sides = l.sides;
    else delete r.sides;
    if (Object.keys(l.order).length) r.order = l.order;
    else delete r.order;
  }
}
