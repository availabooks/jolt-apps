// @ts-check
import { convertColumn, sqlName, uniqueNames, SQL_TYPES } from "./data.js";

/**
 * The workbook's data model, as pure functions: which tables there are, the SQL name and type of each
 * column, primary keys, and the relationships (foreign keys) between tables. Also: detecting keys from the
 * data, laying tables out in the diagram, the SQL that creates and checks the tables, and model files.
 *
 * Columns are referred to by their key: the Excel header (or V3 for a blank one), so the model survives
 * columns being added or moved in the workbook. Everything the user hasn't set is inferred from the data
 * each time it's read.
 *
 * @typedef {import("./data.js").SqlType} SqlType
 * @typedef {import("./data.js").Frame} Frame
 * @typedef {import("./data.js").Column} Column
 * @typedef {{ name?: string, type?: SqlType, notNull?: boolean }} ColumnSetting  notNull: PostgreSQL rejects blanks in the column
 * @typedef {{
 *   id: string, name: string, kind: "table" | "range" | "file", table?: string, sheet?: string, address?: string, headers: boolean,
 *   missing?: boolean, columns: Record<string, ColumnSetting>, primaryKey: string[], keySource: "auto" | "user",
 *   x?: number, y?: number, notes?: string[], file?: string, fileColumns?: { name: string, type: string }[]
 * }} ModelTable
 *   kind "table" is an Excel Table, found by name. kind "file" was loaded from a database file for one
 *   session: its data is only in PostgreSQL, so after the panel closes the model remembers it (file names
 *   the file, fileColumns its columns and their declared types) but it's empty until the file is loaded
 *   again. primaryKey lists column keys in order ([] = none). x/y place the table in the diagram. notes are
 *   what key detection found.
 * @typedef {{ table: string, columns: string[] }} End  a table id and column keys
 * @typedef {{ id: string, from: End, to: End, source: "auto" | "user", corners: { x: number, y: number }[], stubs?: { from?: number, to?: number }, sides?: { from?: 1 | -1, to?: 1 | -1 }, order?: { from?: number, to?: number } }} Relationship
 *   from's columns refer to to's primary key, column by column.
 *   stubs: how far each end comes straight out of its field in the diagram, sides: which side of the field
 *   it leaves from (1 right, −1 left), and order: where it sits among the other lines on that side of the
 *   field (a sort key, lower is higher up), when the user changed them.
 * @typedef {{ tables: ModelTable[], relationships: Relationship[], dismissed: string[], noDiscover?: boolean, metadataSheet?: boolean }} Model
 *   dismissed: relationships the user deleted, so detection doesn't add them again (see relKey).
 *   noDiscover: the user cleared the model, so Excel Tables aren't added when the app opens, only when asked.
 *   metadataSheet: the workbook has a Metadata sheet (see metadata.js), which is kept up to date with the model.
 * @typedef {{ key: string, label: string, name: string, type: SqlType, auto: boolean, inferred: SqlType, notNull?: boolean, column: Column }} EffColumn
 *   A column with the model's settings applied. auto: the type is the inferred one.
 */

/** @returns {Model} */
export const emptyModel = () => ({ tables: [], relationships: [], dismissed: [] });

/** Names that end in _id (any case) mark keys. @param {string} name */
export const isIdName = (name) => /_id$/i.test(name);

/**
 * A table's columns with the model's settings applied: the user's names and types, or the inferred ones.
 * Names are kept unique.
 * @param {ModelTable} t @param {Frame} frame
 * @returns {EffColumn[]}
 */
export function effectiveColumns(t, frame) {
  const cols = frame.columns.map((c) => {
    const s = t.columns[c.key] ?? {};
    const type = s.type && SQL_TYPES.includes(s.type) ? s.type : c.inferred;
    return { key: c.key, label: c.label, name: s.name || c.name, type, auto: !s.type, inferred: c.inferred, notNull: !!s.notNull, column: c };
  });
  const names = uniqueNames(cols.map((c) => c.name));
  cols.forEach((c, i) => (c.name = names[i]));
  return cols;
}

/** Settings and keys that name columns no longer in the data. @param {ModelTable} t @param {Frame} frame */
export function missingColumns(t, frame) {
  const have = new Set(frame.columns.map((c) => c.key));
  return [...new Set([...Object.keys(t.columns), ...t.primaryKey])].filter((k) => !have.has(k));
}

/** A column's converted values, for checking keys. @typedef {(t: ModelTable, key: string) => (string | null)[] | null} ValuesOf */

/**
 * Makes a ValuesOf from frames, converting each column once.
 * @param {Model} model @param {Record<string, Frame>} frames by table id
 * @returns {ValuesOf}
 */
export function valuesFrom(model, frames) {
  /** @type {Map<string, (string | null)[]>} */
  const cache = new Map();
  return (t, key) => {
    const frame = frames[t.id];
    if (!frame) return null;
    const id = `${t.id}\u0001${key}`;
    if (!cache.has(id)) {
      const col = effectiveColumns(t, frame).find((c) => c.key === key);
      if (!col) return null;
      cache.set(id, convertColumn(col.column, col.type).values);
    }
    return cache.get(id) ?? null;
  };
}

/** Rows as one text per row, from several columns' values; null if any part is NULL. @param {(string | null)[][]} cols */
function tuples(cols) {
  const n = Math.max(0, ...cols.map((c) => c.length));
  return Array.from({ length: n }, (_, r) => (cols.some((c) => c[r] == null) ? null : cols.map((c) => c[r]).join("\u0001")));
}

/**
 * The primary key the data suggests. If the first column's name ends in _id it's the candidate; while
 * two rows share the same candidate values, the next column joins it if its name also ends in _id. A
 * column with blank cells can't be part of a key.
 * @param {ModelTable} t @param {EffColumn[]} cols @param {ValuesOf} valuesOf
 * @returns {{ key: string[], note: string | null }}
 */
export function detectPrimaryKey(t, cols, valuesOf) {
  if (!cols.length || !isIdName(cols[0].name)) return { key: [], note: null };
  /** @type {(string | null)[][]} */
  const parts = [];
  for (let i = 0; i < cols.length && isIdName(cols[i].name); i++) {
    const values = valuesOf(t, cols[i].key) ?? [];
    if (values.some((v) => v == null)) {
      return { key: [], note: `${cols[i].name} has blank cells, so it can't be part of a primary key.` };
    }
    parts.push(values);
    const rows = tuples(parts);
    if (new Set(rows).size === rows.length) return { key: cols.slice(0, i + 1).map((c) => c.key), note: null };
  }
  const tried = cols.slice(0, parts.length).map((c) => c.name).join(", ");
  return { key: [], note: `No unique key found among the leading _id columns (${tried}): some rows repeat the same values.` };
}

/** Identifies a relationship by its tables and columns. @param {Relationship | { from: End, to: End }} r */
export const relKey = (r) => `${r.from.table}:${r.from.columns.join(",")}>${r.to.table}:${r.to.columns.join(",")}`;

/** How well a column name points at a table: customer_id → customers. @param {string} column @param {string} table */
function nameScore(column, table) {
  const stem = column.replace(/_id$/i, "").toLowerCase();
  const t = table.toLowerCase();
  if (!stem) return 0;
  if ([stem, `${stem}s`, `${stem}es`, stem.replace(/y$/, "ies")].includes(t)) return 2;
  return t.includes(stem) || stem.includes(t.replace(/s$/, "")) ? 1 : 0;
}

/**
 * Foreign keys the data supports. For each table, columns whose names end in _id are matched by name to
 * other tables' primary keys (all of a composite key's columns must be present). A match is added only if
 * every non-blank value (or combination) appears in the other table's key. When a column matches the keys
 * of several tables, the table whose name fits the column best wins (customer_id → customers).
 * @param {Model} model @param {Record<string, Frame>} frames by table id
 * @param {ValuesOf} valuesOf
 * @param {(t: ModelTable) => boolean} [involve] only look at pairs where this is true of either table
 * @returns {{ found: { from: End, to: End }[], notes: Map<string, string[]> }} notes by table id
 */
export function detectForeignKeys(model, frames, valuesOf, involve = () => true) {
  /** @type {Map<string, string[]>} */
  const notes = new Map();
  /** @param {string} id @param {string} text */
  const note = (id, text) => notes.set(id, [...(notes.get(id) ?? []), text]);
  const present = model.tables.filter((t) => frames[t.id] && !t.missing);
  const cols = new Map(present.map((t) => [t.id, effectiveColumns(t, frames[t.id])]));
  const existing = new Set([...model.relationships.map(relKey), ...model.dismissed]);
  /** @type {{ from: End, to: End, score: number, names: string }[]} */
  const candidates = [];
  for (const target of present) {
    const pkCols = target.primaryKey.map((k) => cols.get(target.id)?.find((c) => c.key === k));
    if (!pkCols.length || pkCols.some((c) => !c || !isIdName(c.name))) continue;
    const pk = /** @type {EffColumn[]} */ (pkCols);
    for (const source of present) {
      if (source === target || !(involve(source) || involve(target))) continue;
      const mine = cols.get(source.id) ?? [];
      const match = pk.map((p) => mine.find((c) => c.name.toLowerCase() === p.name.toLowerCase()));
      if (match.some((m) => !m)) continue;
      const fk = /** @type {EffColumn[]} */ (match);
      // The same columns as this table's own whole key, pointing at a table with the same key: a 1-to-1
      // pair, which would be found both ways. Keep only the way the names suggest.
      const ownKey = source.primaryKey.length === fk.length && fk.every((c) => source.primaryKey.includes(c.key));
      candidates.push({
        from: { table: source.id, columns: fk.map((c) => c.key) },
        to: { table: target.id, columns: pk.map((c) => c.key) },
        score: nameScore(fk[fk.length - 1].name, target.name) - (ownKey ? 0.5 : 0),
        names: fk.map((c) => c.name).join(", "),
      });
    }
  }
  /** @type {{ from: End, to: End, score: number }[]} */
  const found = [];
  // Group the candidates by their source columns, so a column refers to at most one table.
  /** @type {Map<string, typeof candidates>} */
  const bySource = new Map();
  for (const c of candidates) {
    const k = `${c.from.table}:${c.from.columns.join(",")}`;
    bySource.set(k, [...(bySource.get(k) ?? []), c]);
  }
  /** @param {string} id */
  const tableName = (id) => model.tables.find((t) => t.id === id)?.name ?? "?";
  for (const group of bySource.values()) {
    const valid = [];
    for (const c of group) {
      const source = /** @type {ModelTable} */ (model.tables.find((t) => t.id === c.from.table));
      const target = /** @type {ModelTable} */ (model.tables.find((t) => t.id === c.to.table));
      const keys = new Set(tuples(c.to.columns.map((k) => valuesOf(target, k) ?? [])));
      const refs = tuples(c.from.columns.map((k) => valuesOf(source, k) ?? []));
      const bad = refs.filter((r) => r !== null && !keys.has(r));
      if (bad.length) {
        const n = new Set(bad).size;
        note(source.id, `${c.names} looks like a reference to ${target.name}, but ${n} value${n === 1 ? " has" : "s have"} no match there (for example ${bad[0].split("\u0001").join(", ")}), so no relationship was added.`);
      } else valid.push(c);
    }
    if (!valid.length) continue;
    const best = Math.max(...valid.map((c) => c.score));
    const top = valid.filter((c) => c.score === best);
    if (top.length > 1) {
      note(top[0].from.table, `${top[0].names} matches the keys of ${top.map((c) => tableName(c.to.table)).join(" and ")}, so no relationship was added. Choose one under References.`);
      continue;
    }
    const pick = top[0];
    if (!existing.has(relKey(pick))) found.push({ from: pick.from, to: pick.to, score: pick.score });
  }
  // A 1-to-1 pair found both ways: keep the way the names favour, or the first if they don't.
  const kept = found.filter(
    (f, i) => !found.some((g, j) => g.from.table === f.to.table && g.to.table === f.from.table && (g.score > f.score || (g.score === f.score && j < i))),
  );
  return { found: kept.map(({ from, to }) => ({ from, to })), notes };
}

/**
 * Detect keys for some tables (all when `ids` is omitted), and the relationships to and from them. Tables
 * whose key the user set keep it. Changes the model in place.
 * @param {Model} model @param {Record<string, Frame>} frames @param {Set<string>} [ids]
 * @param {{ redo?: boolean }} [options] redo: forget the user's keys and deleted relationships for these tables, as "Re-detect keys" does
 */
export function detectKeys(model, frames, ids, { redo = false } = {}) {
  const pick = (/** @type {ModelTable} */ t) => !ids || ids.has(t.id);
  if (redo) {
    model.relationships = model.relationships.filter((r) => r.source === "user" || !(pick(byId(model, r.from.table)) || pick(byId(model, r.to.table))));
    model.dismissed = model.dismissed.filter((k) => !model.tables.some((t) => pick(t) && k.includes(`${t.id}:`)));
  }
  const valuesOf = valuesFrom(model, frames);
  for (const t of model.tables) {
    if (!pick(t) || !frames[t.id]) continue;
    t.notes = [];
    if (redo) t.keySource = "auto";
    if (t.keySource === "user") continue;
    const { key, note } = detectPrimaryKey(t, effectiveColumns(t, frames[t.id]), valuesOf);
    t.primaryKey = key;
    if (note) t.notes.push(note);
  }
  const { found, notes } = detectForeignKeys(model, frames, valuesOf, pick);
  for (const f of found) model.relationships.push({ id: newId(), ...f, source: "auto", corners: [] });
  for (const [id, list] of notes) {
    const t = model.tables.find((x) => x.id === id);
    if (t && pick(t)) t.notes = [...(t.notes ?? []), ...list];
  }
}

/** @param {Model} model @param {string} id */
const byId = (model, id) => /** @type {ModelTable} */ (model.tables.find((t) => t.id === id) ?? { id });

export const newId = () => (globalThis.crypto?.randomUUID?.() ?? Math.random().toString(36).slice(2) + Date.now().toString(36));

// ---- Diagram layout --------------------------------------------------------------------------------------

/** Sizes of a table box in the diagram, in diagram units. diagram.js draws with the same numbers. */
export const BOX = { width: 200, head: 26, row: 19, pad: 4, gapX: 70, gapY: 30 };

/** @param {number} columns */
export const boxHeight = (columns) => BOX.head + BOX.pad * 2 + Math.max(1, columns) * BOX.row;

/**
 * Give tables positions in the diagram, in layers: tables that other tables refer to first, then the
 * tables that refer to them, and so on. If the layers fit side by side in `width`, they're columns from
 * left to right; otherwise (a narrow task pane) they're rows from top to bottom, each wrapping to fit.
 * With `all`, every table is placed again; otherwise only tables without a position are, beside or below
 * the others. Changes the tables in place.
 * @param {Model} model @param {(t: ModelTable) => number} columnCount
 * @param {{ all?: boolean, width?: number }} [options] width: the space for the diagram, in diagram units
 */
export function autoLayout(model, columnCount, { all = false, width = Infinity } = {}) {
  const todo = model.tables.filter((t) => all || t.x === undefined || t.y === undefined);
  if (!todo.length) return;
  const ids = new Set(todo.map((t) => t.id));
  /** @type {Map<string, number>} */
  const depth = new Map();
  /** @param {string} id @param {Set<string>} seen @returns {number} */
  const depthOf = (id, seen) => {
    if (depth.has(id)) return /** @type {number} */ (depth.get(id));
    if (seen.has(id)) return 0;
    seen.add(id);
    const targets = model.relationships.filter((r) => r.from.table === id && r.to.table !== id && ids.has(r.to.table)).map((r) => r.to.table);
    const d = targets.length ? 1 + Math.max(...targets.map((t) => depthOf(t, seen))) : 0;
    depth.set(id, d);
    return d;
  };
  for (const t of todo) depthOf(t.id, new Set());
  const layers = Math.max(...todo.map((t) => depth.get(t.id) ?? 0)) + 1;
  const placed = model.tables.filter((t) => !ids.has(t.id));
  const across = layers * BOX.width + (layers - 1) * BOX.gapX;
  if (across <= width) {
    // Columns, left to right, after any tables already placed.
    const left = placed.length ? Math.max(...placed.map((t) => (t.x ?? 0) + BOX.width)) + BOX.gapX : 0;
    const top = placed.length ? Math.min(...placed.map((t) => t.y ?? 0)) : 0;
    /** @type {Map<number, number>} */
    const nextY = new Map();
    for (const t of todo) {
      const d = depth.get(t.id) ?? 0;
      const y = nextY.get(d) ?? top;
      t.x = left + d * (BOX.width + BOX.gapX);
      t.y = y;
      nextY.set(d, y + boxHeight(columnCount(t)) + BOX.gapY);
    }
    return;
  }
  // Rows, top to bottom, below any tables already placed. Each row wraps to fit the width.
  const perRow = Math.max(1, Math.floor((width + BOX.gapX) / (BOX.width + BOX.gapX)));
  let y = placed.length ? Math.max(...placed.map((t) => (t.y ?? 0) + boxHeight(columnCount(t)))) + BOX.gapY * 2 : 0;
  const left = placed.length ? Math.min(...placed.map((t) => t.x ?? 0)) : 0;
  for (let d = 0; d < layers; d++) {
    const layer = todo.filter((t) => (depth.get(t.id) ?? 0) === d);
    for (let i = 0; i < layer.length; i += perRow) {
      const row = layer.slice(i, i + perRow);
      row.forEach((t, j) => {
        t.x = left + j * (BOX.width + BOX.gapX);
        t.y = y;
      });
      y += Math.max(...row.map((t) => boxHeight(columnCount(t)))) + BOX.gapY * 2;
    }
  }
}

/**
 * Positions for a small diagram (the tables one query uses), with as few lines crossing as it can find.
 * Tables go in columns as autoLayout's do (tables others refer to on the left). The order within each
 * column is improved a few times over: each table moves toward the fields its lines go to, and then
 * neighbours swap where that uncrosses lines; the order with the fewest crossings wins. Finally each table
 * slides up or down toward its lines' other ends, where that doesn't cross more of them.
 * @param {{ id: string, rows: number }[]} tables rows: how many columns its box lists
 * @param {{ from: string, fromRow: number, to: string, toRow: number }[]} links fromRow, toRow: the field's row in its box
 * @returns {Map<string, { x: number, y: number }>}
 */
export function queryLayout(tables, links) {
  const ids = new Set(tables.map((t) => t.id));
  const lines = links.filter((l) => l.from !== l.to && ids.has(l.from) && ids.has(l.to));
  /** @type {Map<string, number>} */
  const depth = new Map();
  /** @param {string} id @param {Set<string>} seen @returns {number} */
  const depthOf = (id, seen) => {
    if (depth.has(id)) return /** @type {number} */ (depth.get(id));
    if (seen.has(id)) return 0;
    seen.add(id);
    const targets = lines.filter((l) => l.from === id).map((l) => l.to);
    const d = targets.reduce((m, t) => Math.max(m, 1 + depthOf(t, seen)), 0);
    depth.set(id, d);
    return d;
  };
  for (const t of tables) depthOf(t.id, new Set());
  const count = tables.reduce((m, t) => Math.max(m, (depth.get(t.id) ?? 0) + 1), 0);
  /** @type {string[][]} each column's tables, top to bottom */
  let layers = Array.from({ length: count }, (_, d) => tables.filter((t) => (depth.get(t.id) ?? 0) === d).map((t) => t.id));
  const height = new Map(tables.map((t) => [t.id, boxHeight(t.rows)]));
  const fieldY = (/** @type {number} */ row) => BOX.head + BOX.pad + row * BOX.row + BOX.row / 2;
  const gapX = BOX.gapX + 30;

  /** Each table's position for an order: columns side by side, each stacked and centred on the tallest. @param {string[][]} ls */
  const stack = (ls) => {
    /** @type {Map<string, { x: number, y: number }>} */
    const pos = new Map();
    const tall = ls.map((l) => l.reduce((s, id) => s + (height.get(id) ?? 0), 0) + Math.max(0, l.length - 1) * BOX.gapY);
    const most = Math.max(0, ...tall);
    ls.forEach((l, d) => {
      let y = (most - tall[d]) / 2;
      for (const id of l) {
        pos.set(id, { x: d * (BOX.width + gapX), y });
        y += (height.get(id) ?? 0) + BOX.gapY;
      }
    });
    return pos;
  };

  /** Each line as a segment between the box edges that face each other. @param {Map<string, { x: number, y: number }>} pos */
  const segments = (pos) =>
    lines.map((l) => {
      const a = /** @type {{ x: number, y: number }} */ (pos.get(l.from));
      const b = /** @type {{ x: number, y: number }} */ (pos.get(l.to));
      const right = b.x >= a.x;
      return { x1: right ? a.x + BOX.width : a.x, y1: a.y + fieldY(l.fromRow), x2: right ? b.x : b.x + BOX.width, y2: b.y + fieldY(l.toRow), ends: [l.from, l.to] };
    });

  /** How many pairs of lines cross. Lines sharing a table aren't counted: they meet there anyway. @param {Map<string, { x: number, y: number }>} pos */
  const crossings = (pos) => {
    const s = segments(pos);
    const side = (/** @type {number} */ ax, /** @type {number} */ ay, /** @type {number} */ bx, /** @type {number} */ by, /** @type {number} */ cx, /** @type {number} */ cy) =>
      Math.sign((bx - ax) * (cy - ay) - (by - ay) * (cx - ax));
    let n = 0;
    for (let i = 0; i < s.length; i++) {
      for (let j = i + 1; j < s.length; j++) {
        const p = s[i];
        const q = s[j];
        if (p.ends.some((e) => q.ends.includes(e))) continue;
        if (side(p.x1, p.y1, p.x2, p.y2, q.x1, q.y1) * side(p.x1, p.y1, p.x2, p.y2, q.x2, q.y2) < 0 && side(q.x1, q.y1, q.x2, q.y2, p.x1, p.y1) * side(q.x1, q.y1, q.x2, q.y2, p.x2, p.y2) < 0) n++;
      }
    }
    return n;
  };

  /** How far lines run up or down, as a tie-break between orders that cross as often. @param {Map<string, { x: number, y: number }>} pos */
  const slant = (pos) => segments(pos).reduce((s, g) => s + Math.abs(g.y2 - g.y1), 0);

  /** Where a table's top would put it level with its lines' other ends, or null if it has none. @param {string} id @param {Map<string, { x: number, y: number }>} pos */
  const target = (id, pos) => {
    const ys = lines.flatMap((l) => {
      if (l.from === id) return [(pos.get(l.to)?.y ?? 0) + fieldY(l.toRow) - fieldY(l.fromRow)];
      if (l.to === id) return [(pos.get(l.from)?.y ?? 0) + fieldY(l.fromRow) - fieldY(l.toRow)];
      return [];
    });
    return ys.length ? ys.reduce((a, b) => a + b, 0) / ys.length : null;
  };

  const score = (/** @type {string[][]} */ ls) => {
    const pos = stack(ls);
    return { ls: ls.map((l) => [...l]), cross: crossings(pos), slant: slant(pos) };
  };
  let best = score(layers);
  const better = (/** @type {{ cross: number, slant: number }} */ s) => s.cross < best.cross || (s.cross === best.cross && s.slant < best.slant - 0.5);
  for (let pass = 0; pass < 12 && best.cross > 0; pass++) {
    // Toward the lines' other ends, a column at a time, left to right and then back.
    const order = pass % 2 ? [...layers.keys()].reverse() : [...layers.keys()];
    for (const d of order) {
      const pos = stack(layers);
      layers[d] = [...layers[d]].sort((a, b) => (target(a, pos) ?? /** @type {{ y: number }} */ (pos.get(a)).y) - (target(b, pos) ?? /** @type {{ y: number }} */ (pos.get(b)).y));
    }
    const s = score(layers);
    if (better(s)) best = s;
    // Then swap neighbours where that uncrosses lines.
    for (let improved = true; improved; ) {
      improved = false;
      for (let d = 0; d < layers.length; d++) {
        for (let i = 0; i + 1 < layers[d].length; i++) {
          const trial = layers.map((l) => [...l]);
          [trial[d][i], trial[d][i + 1]] = [trial[d][i + 1], trial[d][i]];
          const t = score(trial);
          if (t.cross < crossings(stack(layers))) {
            layers = trial;
            improved = true;
            if (better(t)) best = t;
          }
        }
      }
    }
  }
  layers = best.ls;

  // Slide each table toward its lines' other ends, keeping each column's order and gaps, where that
  // doesn't cross more lines.
  let pos = stack(layers);
  for (let round = 0; round < 4; round++) {
    const next = new Map(pos);
    for (const l of layers) {
      let floor = -Infinity;
      for (const id of l) {
        const p = /** @type {{ x: number, y: number }} */ (next.get(id));
        const y = Math.max(floor, target(id, next) ?? p.y);
        next.set(id, { x: p.x, y });
        floor = y + (height.get(id) ?? 0) + BOX.gapY;
      }
    }
    if (crossings(next) > crossings(pos)) break;
    pos = next;
  }
  // From the top left.
  const top = Math.min(...[...pos.values()].map((p) => p.y));
  for (const [id, p] of pos) pos.set(id, { x: Math.round(p.x), y: Math.round(p.y - top) });
  return pos;
}

// ---- SQL -------------------------------------------------------------------------------------------------

/** A name in double quotes. Model names never need them, but names typed by the user might. @param {string} name */
export const quoteIdent = (name) => `"${name.replace(/"/g, '""')}"`;

/**
 * A relationship as a foreign key, named as the .sql download and Metadata sheet name it. NOT VALID when
 * `valid` is false: rows already there aren't checked.
 * @param {string} from @param {string[]} fromCols @param {string} to @param {string[]} toCols @param {boolean} valid
 */
export const foreignKeySQL = (from, fromCols, to, toCols, valid) =>
  `ALTER TABLE ${quoteIdent(from)} ADD CONSTRAINT ${quoteIdent(`${from}_${fromCols.join("_")}_fkey`.slice(0, 63))} FOREIGN KEY (${fromCols.map(quoteIdent).join(", ")}) REFERENCES ${quoteIdent(to)} (${toCols.map(quoteIdent).join(", ")})${valid ? "" : " NOT VALID"}`;

/** @param {string} table @param {string} column */
export const notNullSQL = (table, column) => `ALTER TABLE ${quoteIdent(table)} ALTER COLUMN ${quoteIdent(column)} SET NOT NULL`;

/** @param {string} name @param {EffColumn[]} cols */
export const createTableSQL = (name, cols) =>
  `CREATE TABLE ${quoteIdent(name)} (\n${cols.map((c) => `  ${quoteIdent(c.name)} ${c.type}`).join(",\n")}\n)`;

/** @param {string} table @param {string[]} columns */
export const primaryKeySQL = (table, columns) => `ALTER TABLE ${quoteIdent(table)} ADD PRIMARY KEY (${columns.map(quoteIdent).join(", ")})`;

/** How many key values repeat, or are NULL. @param {string} table @param {string[]} columns */
export const keyProblemsSQL = (table, columns) => {
  const cols = columns.map(quoteIdent).join(", ");
  const anyNull = columns.map((c) => `${quoteIdent(c)} IS NULL`).join(" OR ");
  return `SELECT (SELECT count(*) FROM (SELECT ${cols} FROM ${quoteIdent(table)} GROUP BY ${cols} HAVING count(*) > 1) d) AS repeated, (SELECT count(*) FROM ${quoteIdent(table)} WHERE ${anyNull}) AS blank`;
};

/** @param {string} table @param {string[]} columns */
export const indexSQL = (table, columns) => {
  const name = `${table}_${columns.join("_")}_idx`.slice(0, 63);
  return `CREATE INDEX IF NOT EXISTS ${quoteIdent(name)} ON ${quoteIdent(table)} (${columns.map(quoteIdent).join(", ")})`;
};

/**
 * Rows whose reference has no match in the other table.
 * @param {string} from @param {string[]} fromCols @param {string} to @param {string[]} toCols
 */
export function orphanCheckSQL(from, fromCols, to, toCols) {
  const notNull = fromCols.map((c) => `f.${quoteIdent(c)} IS NOT NULL`).join(" AND ");
  const match = fromCols.map((c, i) => `t.${quoteIdent(toCols[i])} = f.${quoteIdent(c)}`).join(" AND ");
  return `SELECT count(*) AS orphans FROM ${quoteIdent(from)} f WHERE ${notNull} AND NOT EXISTS (SELECT 1 FROM ${quoteIdent(to)} t WHERE ${match})`;
}

// ---- Files -----------------------------------------------------------------------------------------------

const MODEL_FORMAT = "sql-for-excel-model";
const QUERY_FORMAT = "sql-for-excel-query";

/** The model as pretty-printed JSON, for downloading or copying. Positions and corners are kept. @param {Model} m */
export function serializeModel(m) {
  const tables = m.tables.map(({ id, name, kind, table, sheet, address, headers, columns, primaryKey, keySource, x, y, file, fileColumns }) => ({
    id,
    name,
    kind,
    ...(kind === "table" ? { table } : kind === "range" ? { sheet, address } : { table, file, fileColumns }),
    headers,
    columns,
    primaryKey,
    keySource,
    x,
    y,
  }));
  return JSON.stringify({ format: MODEL_FORMAT, version: 1, tables, relationships: m.relationships, dismissed: m.dismissed }, null, 2);
}

/** @param {unknown} v */
const str = (v) => (typeof v === "string" ? v : "");
/** @param {unknown} v */
const num = (v) => (typeof v === "number" && Number.isFinite(v) ? v : undefined);
/** @param {unknown} v */
const strings = (v) => (Array.isArray(v) ? v.filter((x) => typeof x === "string") : []);

/**
 * Read a model file, checking every field. Throws an Error with a message for the user if it isn't one.
 * Also used for the model saved in the workbook.
 * @param {string | object} input
 * @returns {Model}
 */
export function parseModel(input) {
  /** @type {any} */
  let raw = input;
  if (typeof input === "string") {
    try {
      raw = JSON.parse(input);
    } catch {
      throw new Error("That isn't a data model file: it isn't valid JSON.");
    }
  }
  if (!raw || typeof raw !== "object" || (raw.format !== undefined && raw.format !== MODEL_FORMAT)) throw new Error("That isn't an SQL for Excel data model file.");
  if (raw.version !== undefined && raw.version !== 1) throw new Error(`This data model file is version ${raw.version}. This version of SQL for Excel reads version 1.`);
  /** @type {ModelTable[]} */
  const tables = [];
  for (const t of Array.isArray(raw.tables) ? raw.tables : []) {
    if (!t || typeof t !== "object") continue;
    const kind = t.kind === "range" ? "range" : t.kind === "file" ? "file" : "table";
    if (kind === "table" && !str(t.table)) continue;
    if (kind === "range" && !(str(t.sheet) && str(t.address))) continue;
    if (kind === "file" && !Array.isArray(t.fileColumns)) continue;
    /** @type {Record<string, ColumnSetting>} */
    const columns = {};
    for (const [k, s] of Object.entries(t.columns && typeof t.columns === "object" ? t.columns : {})) {
      if (!s || typeof s !== "object") continue;
      /** @type {ColumnSetting} */
      const setting = {};
      if (str(s.name)) setting.name = sqlName(s.name, "column");
      if (SQL_TYPES.includes(s.type)) setting.type = s.type;
      if (s.notNull === true) setting.notNull = true;
      if (setting.name || setting.type || setting.notNull) columns[k] = setting;
    }
    tables.push({
      id: str(t.id) || newId(),
      name: sqlName(str(t.name) || str(t.table) || str(t.sheet), "table"),
      kind,
      ...(kind === "table" ? { table: str(t.table) } : kind === "range" ? { sheet: str(t.sheet), address: str(t.address) } : {}),
      ...(kind === "file"
        ? { table: str(t.table), file: str(t.file), fileColumns: t.fileColumns.filter((c) => c && str(c.name)).map((c) => ({ name: str(c.name), type: str(c.type) || "text" })) }
        : {}),
      headers: kind === "range" ? t.headers !== false : true,
      columns,
      primaryKey: strings(t.primaryKey),
      keySource: t.keySource === "user" ? "user" : "auto",
      x: num(t.x),
      y: num(t.y),
      notes: strings(t.notes),
      missing: t.missing === true,
    });
  }
  const names = uniqueNames(tables.map((t) => t.name));
  tables.forEach((t, i) => (t.name = names[i]));
  const ids = new Set(tables.map((t) => t.id));
  /** @param {any} e @returns {End | null} */
  const end = (e) => (e && ids.has(e.table) && strings(e.columns).length ? { table: e.table, columns: strings(e.columns) } : null);
  /** @type {Relationship[]} */
  const relationships = [];
  for (const r of Array.isArray(raw.relationships) ? raw.relationships : []) {
    const from = end(r?.from);
    const to = end(r?.to);
    if (!from || !to || from.columns.length !== to.columns.length) continue;
    const corners = (Array.isArray(r.corners) ? r.corners : []).filter((p) => num(p?.x) !== undefined && num(p?.y) !== undefined).map((p) => ({ x: p.x, y: p.y }));
    const stubs = r.stubs && typeof r.stubs === "object" ? { from: num(r.stubs.from), to: num(r.stubs.to) } : {};
    const rel = /** @type {Relationship} */ ({ id: str(r.id) || newId(), from, to, source: r.source === "user" ? "user" : "auto", corners });
    if (stubs.from !== undefined || stubs.to !== undefined) rel.stubs = stubs;
    /** @param {unknown} s */
    const side = (s) => (s === 1 || s === -1 ? s : undefined);
    const sides = r.sides && typeof r.sides === "object" ? { from: side(r.sides.from), to: side(r.sides.to) } : {};
    if (sides.from !== undefined || sides.to !== undefined) rel.sides = sides;
    const order = r.order && typeof r.order === "object" ? { from: num(r.order.from), to: num(r.order.to) } : {};
    if (order.from !== undefined || order.to !== undefined) rel.order = order;
    relationships.push(rel);
  }
  return { tables, relationships, dismissed: strings(raw.dismissed), ...(raw.noDiscover === true ? { noDiscover: true } : {}), ...(raw.metadataSheet === true ? { metadataSheet: true } : {}) };
}

/**
 * @typedef {{ name: string, description: string, question: string, includeSample: boolean, sql: string, explanation: string, outputSheet: string, layout?: Record<string, { x: number, y: number }>, mode?: "ai" | "hand", html?: Record<string, boolean> }} SavedQuery
 *   layout: where the user put the tables in the query's diagram, by table name in lowercase; mode: whether
 *   its SQL is written with an AI's help or by hand; html: the result columns the user chose to show as
 *   HTML (true) or as text (false), by name
 */

/** A query tab as pretty-printed JSON, for downloading or copying. @param {SavedQuery} q */
export function serializeQuery(q) {
  const { name, description, question, includeSample, sql, explanation, outputSheet, layout, mode, html } = q;
  return JSON.stringify(
    {
      format: QUERY_FORMAT,
      version: 1,
      name,
      description,
      question,
      includeSample,
      sql,
      explanation,
      outputSheet,
      ...(mode === "hand" ? { mode } : {}),
      ...(layout && Object.keys(layout).length ? { layout } : {}),
      ...(html && Object.keys(html).length ? { html } : {}),
    },
    null,
    2,
  );
}

/** Starts the comment that carries a query inside an HTML report. */
const COMMENT_START = `<!-- ${QUERY_FORMAT}`;

/** A query file as an HTML comment, so a downloaded report can be imported. @param {string} json from serializeQuery */
export const queryComment = (json) => `${COMMENT_START}\n${json.replace(/--/g, "-\\u002d")}\n-->`;

/**
 * Read a query file, or the query inside an HTML report. Throws an Error with a message for the user if it isn't one.
 * @param {string} text
 * @returns {SavedQuery}
 */
export function parseQuery(text) {
  const start = text.indexOf(COMMENT_START);
  const stop = start < 0 ? -1 : text.indexOf("-->", start);
  if (stop > 0) text = text.slice(start + COMMENT_START.length, stop);
  else if (/^\s*</.test(text)) throw new Error("That HTML file isn't an SQL for Excel report.");
  /** @type {any} */
  let raw;
  try {
    raw = JSON.parse(text);
  } catch {
    throw new Error("That isn't a query file: it isn't valid JSON.");
  }
  if (raw?.format === MODEL_FORMAT) throw new Error("That's a data model file. Import it from the Data model tab.");
  if (!raw || typeof raw !== "object" || raw.format !== QUERY_FORMAT) throw new Error("That isn't an SQL for Excel query file.");
  if (raw.version !== 1) throw new Error(`This query file is version ${raw.version}. This version of SQL for Excel reads version 1.`);
  /** @type {Record<string, { x: number, y: number }>} */
  const layout = {};
  for (const [k, p] of Object.entries(raw.layout && typeof raw.layout === "object" ? raw.layout : {})) {
    const x = num(/** @type {any} */ (p)?.x);
    const y = num(/** @type {any} */ (p)?.y);
    if (x !== undefined && y !== undefined) layout[k.toLowerCase()] = { x, y };
  }
  /** @type {Record<string, boolean>} */
  const html = {};
  for (const [k, on] of Object.entries(raw.html && typeof raw.html === "object" ? raw.html : {})) if (typeof on === "boolean") html[k] = on;
  return {
    name: str(raw.name).trim() || "Imported query",
    description: str(raw.description),
    question: str(raw.question),
    includeSample: raw.includeSample !== false,
    sql: str(raw.sql),
    explanation: str(raw.explanation),
    outputSheet: str(raw.outputSheet),
    mode: raw.mode === "hand" ? "hand" : "ai",
    ...(Object.keys(layout).length ? { layout } : {}),
    ...(Object.keys(html).length ? { html } : {}),
  };
}
