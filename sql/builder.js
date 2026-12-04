// @ts-check
import { quoteIdent } from "./model.js";

/**
 * Click to build: a hand-written query's SELECT statement, grown a click at a time on the data model's
 * diagram (as websql.org's ERD "Write SQL" mode does). The first click on a table starts
 * SELECT table.* FROM table; a click on a column adds it to the clause being built (the select list, WHERE
 * or ORDER BY); a click on a line joins the table at its other end. Pure functions, with no Office calls.
 *
 * The caller keeps a Build and the SQL it last wrote. While the SQL box holds a statement clicks could have
 * made (that, or an edit of it that readBuild can read back, such as new spacing or a column typed in),
 * clicks grow the statement; once it holds anything else, clicks type the clicked name at the cursor
 * instead (see clickText), so the builder never overwrites what someone is writing.
 *
 * @typedef {{ table: string, column: string }} Ref  a column (or "*") of a table, by their SQL names
 * @typedef {"=" | "<>" | "<" | "<=" | ">" | ">=" | "between" | "in" | "contains" | "starts" | "ends" | "like" | "null"} Op
 *   how a WHERE condition compares its column: contains, starts and ends match text whatever its case
 *   (ILIKE); like takes a pattern as it's typed; null is IS NULL
 * @typedef {{ text: string, bare: boolean }} Value  a value as typed, written unquoted when `bare` (numbers, TRUE and FALSE)
 * @typedef {{ ref: Ref, op: Op, values: Value[], column: Ref | null, not: boolean }} Where
 *   a WHERE condition: its column, compared by `op` with `values` (none for null, two for between, a list
 *   for in, else one) or, for the six comparisons, with another `column` instead; not: the opposite
 * @typedef {{ op: Op, values: string[], column: Ref | null, not: boolean }} Condition  a condition as the user chose it
 * @typedef {{ select: Ref[], from: string[], tables: string[], where: Where[], orderBy: Ref[] }} Build
 *   from: the FROM clause's lines (the first table, then each JOIN … ON …); tables: the tables in it;
 *   where: the conditions, joined by AND
 * @typedef {{ table: string, columns: string[] }} LinkEnd
 * @typedef {{ from: LinkEnd, to: LinkEnd }} Link  a relationship (a line on the diagram), by SQL names
 * @typedef {{ kind: "table", table: string }
 *   | { kind: "column", table: string, column: string, bare: boolean }
 *   | ({ kind: "link" } & Link)} Pick
 *   what was clicked; bare: the column's values are written without quotes (numbers, TRUE and FALSE)
 */

/** @returns {Build} */
export const emptyBuild = () => ({ select: [], from: [], tables: [], where: [], orderBy: [] });

/** A name as SQL: as it is when it needn't be quoted, otherwise in double quotes. @param {string} name */
export const sqlIdent = (name) => (/^[a-z_][a-z0-9_]*$/.test(name) ? name : quoteIdent(name));

/** A column as the statement writes it: without its table while the query has just one. @param {Build} b @param {Ref} r */
const refText = (b, r) => {
  const col = r.column === "*" ? "*" : sqlIdent(r.column);
  return b.tables.length === 1 ? col : `${sqlIdent(r.table)}.${col}`;
};

/** The six comparisons, which can compare with another column, and which NOT goes in front of. */
export const COMPARISONS = new Set(["=", "<>", "<", "<=", ">", ">="]);
/** The ways to match text, written with ILIKE and the % around the text. */
const MATCHES = new Set(["contains", "starts", "ends"]);

/** @param {string} text */
const quoted = (text) => `'${text.replace(/'/g, "''")}'`;
/** @param {Value} v */
const valueText = (v) => (v.bare ? v.text : quoted(v.text));

/**
 * A WHERE condition as SQL. NOT goes where SQL puts it in each form (IS NOT NULL, NOT IN, NOT BETWEEN, NOT
 * LIKE), and in front of a comparison in brackets, so the statement reads back as the same condition.
 * @param {Build} b @param {Where} w
 */
function whereText(b, w) {
  const col = refText(b, w.ref);
  const not = w.not ? "NOT " : "";
  const [v1, v2] = w.values;
  if (w.op === "null") return `${col} IS ${not}NULL`;
  if (w.op === "between") return `${col} ${not}BETWEEN ${valueText(v1)} AND ${valueText(v2)}`;
  if (w.op === "in") return `${col} ${not}IN (${w.values.map(valueText).join(", ")})`;
  if (w.op === "like") return `${col} ${not}LIKE ${quoted(v1.text)}`;
  if (MATCHES.has(w.op)) {
    // The text's own %, _ and \ match only themselves.
    const text = v1.text.replace(/[\\%_]/g, "\\$&");
    return `${col} ${not}ILIKE ${quoted(`${w.op === "starts" ? "" : "%"}${text}${w.op === "ends" ? "" : "%"}`)}`;
  }
  const cmp = `${col} ${w.op} ${w.column ? refText(b, w.column) : valueText(v1)}`;
  return w.not ? `NOT (${cmp})` : cmp;
}

/** The statement a Build stands for, laid out a clause to a line; "" for an empty one. @param {Build} b */
export function buildSql(b) {
  if (!b.select.length && !b.from.length) return "";
  let sql = `SELECT  ${b.select.map((r) => refText(b, r)).join("\n        ,")}`;
  b.from.forEach((line, i) => (sql += `\n${i ? "" : "FROM    "}${line}`));
  if (b.where.length) sql += `\nWHERE   ${b.where.map((w) => whereText(b, w)).join("\n  AND   ")}`;
  if (b.orderBy.length) sql += `\nORDER BY ${b.orderBy.map((r) => refText(b, r)).join(", ")}`;
  return sql;
}

/** @param {Ref} a @param {Ref} b */
const same = (a, b) => a.table === b.table && a.column === b.column;

/** A FROM line joining a table on pairs of columns that must be equal. @param {string} table @param {[Ref, Ref][]} on */
const joinLine = (table, on) =>
  `  JOIN  ${sqlIdent(table)}\n    ON  ${on.map(([a, z]) => `${sqlIdent(a.table)}.${sqlIdent(a.column)} = ${sqlIdent(z.table)}.${sqlIdent(z.column)}`).join("\n    AND ")}`;

/**
 * Add a table's column to the select list, or the whole table (column "*") to start a query. Returns a
 * message for the user if the click can't be used, and changes the Build in place.
 * @param {Build} b @param {string} table @param {string} column
 * @returns {string | undefined}
 */
export function addColumn(b, table, column) {
  const ref = { table, column };
  if (b.select.some((r) => same(r, ref))) return;
  if (!b.tables.length) {
    b.select.push(ref);
    b.tables.push(table);
    b.from.push(sqlIdent(table));
    return;
  }
  if (!b.tables.includes(table)) return `${table} isn't in the query yet. Click a line from a table in the query to join it.`;
  if (column === "*") return `${table} is already in the query. Click its columns to choose them.`;
  // The first column chosen replaces table.*.
  if (b.select.length === 1 && b.select[0].column === "*") b.select.shift();
  b.select.push(ref);
}

/** Add a column to ORDER BY. @param {Build} b @param {string} table @param {string} column @returns {string | undefined} */
export function addOrderBy(b, table, column) {
  if (!b.tables.includes(table)) return `Add ${table} to the query before ordering by one of its columns.`;
  const ref = { table, column };
  if (!b.orderBy.some((r) => same(r, ref))) b.orderBy.push(ref);
}

/** A WHERE condition, its keys always in the same order, so Builds compare as JSON. @param {Ref} ref @param {Op} op @param {Value[]} values @param {Ref | null} column @param {boolean} not @returns {Where} */
const where = (ref, op, values, column, not) => ({ ref, op, values, column, not });

/**
 * A condition the user chose, for a column, as the builder keeps it. A value for a column whose values are
 * written bare (see Pick) is, if it looks like a number, TRUE or FALSE; any other is quoted.
 * @param {Ref} ref @param {Condition} c @param {boolean} bare
 */
function whereOf(ref, c, bare) {
  const plain = bare && !MATCHES.has(c.op) && c.op !== "like";
  /** @type {Value[]} */
  const values = c.values.map((text) => (plain && /^\s*(-?\d+(\.\d+)?([eE][-+]?\d+)?|true|false)\s*$/i.test(text) ? { text: text.trim(), bare: true } : { text, bare: false }));
  return where(ref, c.op, values, c.column, c.not);
}

/**
 * The condition as SQL, as the statement would write it with these tables in the query: for the user to see
 * before adding it.
 * @param {string[]} tables @param {Ref} ref @param {Condition} c @param {boolean} bare
 */
export const conditionSql = (tables, ref, c, bare) => whereText({ ...emptyBuild(), tables }, whereOf(ref, c, bare));

/**
 * Add a condition to WHERE (see Condition).
 * @param {Build} b @param {string} table @param {string} column @param {Condition} c @param {boolean} bare see Pick
 * @returns {string | undefined}
 */
export function addWhere(b, table, column, c, bare) {
  if (!b.tables.includes(table)) return `Add ${table} to the query before filtering on one of its columns.`;
  if (c.column && !b.tables.includes(c.column.table)) return `${c.column.table} isn't in the query, so ${table}.${column} can't be compared with its column.`;
  b.where.push(whereOf({ table, column }, c, bare));
}

/**
 * Join the table at one end of a line to the query, on the line's columns. With an empty query, the line
 * starts it: both tables, the first as table.*. One of its tables has to be in the query already, and the
 * other not.
 * @param {Build} b @param {LinkEnd} from @param {LinkEnd} to
 * @returns {string | undefined}
 */
export function addJoin(b, from, to) {
  /** @type {[Ref, Ref][]} */
  const on = from.columns.map((c, i) => [
    { table: from.table, column: c },
    { table: to.table, column: to.columns[i] ?? c },
  ]);
  if (!b.tables.length) {
    addColumn(b, from.table, "*");
    b.from.push(joinLine(to.table, on));
    b.tables.push(to.table);
    return;
  }
  const hasFrom = b.tables.includes(from.table);
  const hasTo = b.tables.includes(to.table);
  if (hasFrom && hasTo) return `${from.table} and ${to.table} are both in the query already, so the line can't add either.`;
  if (!hasFrom && !hasTo) return `Neither ${from.table} nor ${to.table} is in the query yet, so the line can't be joined to it.`;
  const adding = hasFrom ? to.table : from.table;
  b.from.push(joinLine(adding, on));
  b.tables.push(adding);
}

// ---- Reading SQL back ------------------------------------------------------------------------------------

/** Words that end a clause, so they can't be names unless they're quoted. */
const KEYWORDS = new Set(["SELECT", "FROM", "INNER", "JOIN", "ON", "WHERE", "AND", "ORDER", "BY", "NOT", "IS", "NULL", "BETWEEN", "IN", "LIKE", "ILIKE"]);

/**
 * SQL as tokens, or null if it holds something the builder never writes (a comment, an operator such as
 * ||, …), which a rebuild would lose.
 * @param {string} sql
 * @returns {{ k: "word" | "id" | "str" | "num" | "p", v: string }[] | null}
 */
function tokens(sql) {
  const re = /\s+|'((?:[^']|'')*)'|"((?:[^"]|"")+)"|(-?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?)(?![\w$])|([A-Za-z_][\w$]*)|(<=|>=|<>|!=|[,.*=;<>()])/y;
  /** @type {{ k: "word" | "id" | "str" | "num" | "p", v: string }[]} */
  const out = [];
  re.lastIndex = 0;
  while (re.lastIndex < sql.length) {
    const m = re.exec(sql);
    if (!m) return null;
    if (m[1] !== undefined) out.push({ k: "str", v: m[1].replace(/''/g, "'") });
    else if (m[2] !== undefined) out.push({ k: "id", v: m[2].replace(/""/g, '"') });
    else if (m[3] !== undefined) out.push({ k: "num", v: m[3] });
    else if (m[4] !== undefined) out.push({ k: "word", v: m[4] });
    else if (m[5] !== undefined) out.push({ k: "p", v: m[5] });
  }
  return out;
}

/**
 * Read SQL back as a Build: the Build whose statement it is, whatever its spacing, keyword case or quoting,
 * so clicks can carry on from an edit that only changed those or typed in what a click could have added.
 * Null if it isn't a statement clicks could have made. Names read as SQL reads them: unquoted, in lower case.
 * @param {string} sql
 * @returns {Build | null}
 */
export function readBuild(sql) {
  const tk = tokens(sql);
  if (!tk) return null;
  if (!tk.length) return emptyBuild();
  let i = 0;
  const kw = (/** @type {string} */ w) => (tk[i]?.k === "word" && tk[i].v.toUpperCase() === w ? (i++, true) : false);
  const punct = (/** @type {string} */ p) => (tk[i]?.k === "p" && tk[i].v === p ? (i++, true) : false);
  const name = () => {
    const t = tk[i];
    if (t?.k === "id" || (t?.k === "word" && !KEYWORDS.has(t.v.toUpperCase()))) {
      i++;
      return t.k === "id" ? t.v : t.v.toLowerCase();
    }
    return null;
  };
  /** A column, maybe with its table ("" until the tables are known); `star` allows * and table.*. @param {boolean} star @returns {Ref | null} */
  const ref = (star) => {
    if (star && punct("*")) return { table: "", column: "*" };
    const a = name();
    if (a === null) return null;
    if (!punct(".")) return { table: "", column: a };
    if (star && punct("*")) return { table: a, column: "*" };
    const c = name();
    return c === null ? null : { table: a, column: c };
  };

  if (!kw("SELECT")) return null;
  /** @type {Ref[]} */
  const select = [];
  do {
    const r = ref(true);
    if (!r) return null;
    select.push(r);
  } while (punct(","));

  if (!kw("FROM")) return null;
  const first = name();
  if (first === null) return null;
  const tables = [first];
  const from = [sqlIdent(first)];
  for (;;) {
    const inner = kw("INNER");
    if (!kw("JOIN")) {
      if (inner) return null;
      break;
    }
    const table = name();
    if (table === null || tables.includes(table) || !kw("ON")) return null;
    /** @type {[Ref, Ref][]} */
    const on = [];
    do {
      const a = ref(false);
      if (!a?.table || !punct("=")) return null;
      const z = ref(false);
      if (!z?.table) return null;
      if (![a.table, z.table].every((t) => t === table || tables.includes(t))) return null;
      on.push([a, z]);
    } while (kw("AND"));
    tables.push(table);
    from.push(joinLine(table, on));
  }

  // A column without its table belongs to the only table; with more than one, it has to say which.
  /** @param {Ref | null} r @returns {Ref | null} */
  const resolve = (r) => {
    if (!r) return null;
    if (!r.table) return tables.length === 1 ? { table: tables[0], column: r.column } : null;
    return tables.includes(r.table) ? r : null;
  };
  /** A value as the builder writes one: quoted text, or a bare number, TRUE or FALSE. @returns {Value | null} */
  const value = () => {
    const t = tk[i];
    if (t?.k === "str") return (i++, { text: t.v, bare: false });
    if (t?.k === "num" || (t?.k === "word" && /^(true|false)$/i.test(t.v))) return (i++, { text: t.v, bare: true });
    return null;
  };
  /** column op value, or column op column, for one of the six comparisons. @returns {Where | null} */
  const comparison = () => {
    const r = resolve(ref(false));
    const t = tk[i];
    if (!r || t?.k !== "p" || !(COMPARISONS.has(t.v) || t.v === "!=")) return null;
    i++;
    const op = /** @type {Op} */ (t.v === "!=" ? "<>" : t.v);
    const v = value();
    if (v) return where(r, op, [v], null, false);
    const other = resolve(ref(false));
    return other ? where(r, op, [], other, false) : null;
  };
  /** One WHERE condition, in any form whereText writes. @returns {Where | null} */
  const condition = () => {
    if (kw("NOT")) {
      if (!punct("(")) return null;
      const w = comparison();
      return w && punct(")") ? { ...w, not: true } : null;
    }
    const start = i;
    const r = resolve(ref(false));
    if (!r) return null;
    if (kw("IS")) {
      const not = kw("NOT");
      return kw("NULL") ? where(r, "null", [], null, not) : null;
    }
    const not = kw("NOT");
    if (kw("BETWEEN")) {
      const a = value();
      if (!a || !kw("AND")) return null;
      const z = value();
      return z ? where(r, "between", [a, z], null, not) : null;
    }
    if (kw("IN")) {
      if (!punct("(")) return null;
      /** @type {Value[]} */
      const values = [];
      do {
        const v = value();
        if (!v) return null;
        values.push(v);
      } while (punct(","));
      return punct(")") ? where(r, "in", values, null, not) : null;
    }
    if (kw("LIKE")) {
      const t = tk[i++];
      return t?.k === "str" ? where(r, "like", [{ text: t.v, bare: false }], null, not) : null;
    }
    if (kw("ILIKE")) {
      const t = tk[i++];
      const m = t?.k === "str" ? matchOf(t.v) : null;
      return m ? where(r, m.op, [{ text: m.text, bare: false }], null, not) : null;
    }
    if (not) return null;
    i = start;
    return comparison();
  };

  /** @type {Where[]} */
  const wheres = [];
  if (kw("WHERE")) {
    do {
      const w = condition();
      if (!w) return null;
      wheres.push(w);
    } while (kw("AND"));
  }

  /** @type {Ref[]} */
  const orderBy = [];
  if (kw("ORDER")) {
    if (!kw("BY")) return null;
    do {
      const r = resolve(ref(false));
      if (!r) return null;
      orderBy.push(r);
    } while (punct(","));
  }
  punct(";");
  if (i < tk.length) return null;

  const cols = select.map(resolve);
  if (cols.some((r) => !r)) return null;
  return { select: /** @type {Ref[]} */ (cols), from, tables, where: wheres, orderBy };
}

/**
 * An ILIKE pattern as the text match whereText writes it as: %text% contains, text% starts, %text ends, where
 * the text has no wildcards of its own (only \%, \_ and \\). Null for any other pattern.
 * @param {string} pattern
 * @returns {{ op: "contains" | "starts" | "ends", text: string } | null}
 */
function matchOf(pattern) {
  const lead = pattern.startsWith("%");
  const body = lead ? pattern.slice(1) : pattern;
  // A trailing % that isn't escaped: an odd number of backslashes before it escapes it.
  const trail = /(^|[^\\])(\\\\)*%$/.test(body);
  const inner = trail ? body.slice(0, -1) : body;
  if (!lead && !trail) return null;
  let text = "";
  for (let k = 0; k < inner.length; k++) {
    const ch = inner[k];
    if (ch === "%" || ch === "_") return null;
    if (ch === "\\") {
      if (k === inner.length - 1) return null;
      text += inner[++k];
    } else text += ch;
  }
  if (!text) return null;
  return { op: lead && trail ? "contains" : lead ? "ends" : "starts", text };
}

/** Does the SQL read as this Build (see readBuild)? @param {string} sql @param {Build} b */
export const readsAs = (sql, b) => JSON.stringify(readBuild(sql)) === JSON.stringify(b);

/**
 * The fewest lines that join `table` to the query: a chain from one of the query's tables, each line
 * joining one more table, in the order to join them. Empty if the table is in the query already; null if
 * no chain of lines reaches it. Of chains as short, the one through the earlier relationships wins.
 * @param {Build} b @param {string} table @param {Link[]} links
 * @returns {Link[] | null}
 */
export function joinPath(b, table, links) {
  // Breadth first from every table in the query at once, so the first time the table is reached is by the
  // shortest chain, and that chain's tables in between aren't in the query yet.
  /** @type {Map<string, { from: string, link: Link } | null>} */
  const came = new Map(b.tables.map((t) => [t, null]));
  const queue = [...b.tables];
  for (let i = 0; i < queue.length; i++) {
    const at = queue[i];
    if (at === table) {
      /** @type {Link[]} */
      const path = [];
      for (let step = came.get(table); step; step = came.get(step.from)) path.unshift(step.link);
      return path;
    }
    for (const l of links) {
      const next = l.from.table === at ? l.to.table : l.to.table === at ? l.from.table : null;
      if (next === null || came.has(next)) continue;
      came.set(next, { from: at, link: l });
      queue.push(next);
    }
  }
  return null;
}

/**
 * Apply a click to a Build: a table starts the query, a column goes into `clause`, a line joins its other
 * table. A table that isn't in the query yet is joined to it first, by the fewest lines (see joinPath).
 * `ask` gets a WHERE condition for the clicked column (null to cancel), given the tables the query will
 * have, to compare it with their columns. Returns a message for the user if the click can't be used;
 * changes the Build in place.
 * @param {Build} b @param {Pick} pick @param {"select" | "where" | "orderby"} clause
 * @param {(column: Ref & { bare: boolean }, tables: string[]) => Promise<Condition | null>} ask
 * @param {Link[]} links the data model's relationships
 * @returns {Promise<string | undefined>}
 */
export async function applyPick(b, pick, clause, ask, links) {
  if (pick.kind === "link") return addJoin(b, pick.from, pick.to);
  const path = b.tables.length ? joinPath(b, pick.table, links) : [];
  if (!path) return `${pick.table} isn't related to the tables in the query, even through other tables, so it can't be joined. Relate it on the Data model tab first.`;
  const join = () => path.forEach((l) => addJoin(b, l.from, l.to));
  if (pick.kind === "table") {
    if (!path.length) return addColumn(b, pick.table, "*");
    return join();
  }
  if (clause === "where") {
    if (!b.tables.length) return `Add ${pick.table} to the query before filtering on one of its columns.`;
    // Asked before joining, so cancelling leaves the query as it was.
    const tables = [...new Set([...b.tables, ...path.flatMap((l) => [l.from.table, l.to.table])])];
    const c = await ask({ table: pick.table, column: pick.column, bare: pick.bare }, tables);
    if (!c) return;
    join();
    return addWhere(b, pick.table, pick.column, c, pick.bare);
  }
  join();
  if (clause === "orderby") return addOrderBy(b, pick.table, pick.column);
  return addColumn(b, pick.table, pick.column);
}

// ---- Undo ------------------------------------------------------------------------------------------------

/**
 * @typedef {{ steps: string[], at: number }} BuildHistory  each Build the clicks made (as JSON), oldest first,
 *   starting with the empty one; at: the one in the SQL box now
 */

/** @returns {BuildHistory} */
export const newHistory = () => ({ steps: [JSON.stringify(emptyBuild())], at: 0 });

/** Remember a Build a click just made. Steps that were undone are dropped. @param {BuildHistory} h @param {Build} b */
export function remember(h, b) {
  const s = JSON.stringify(b);
  if (s === h.steps[h.at]) return;
  h.steps.splice(h.at + 1);
  h.steps.push(s);
  h.at = h.steps.length - 1;
}

/** The Build before the one shown, or null at the start. @param {BuildHistory} h @returns {Build | null} */
export function undoBuild(h) {
  if (h.at <= 0) return null;
  h.at--;
  return JSON.parse(h.steps[h.at]);
}

/** The Build after the one shown (one that was undone), or null if there's none. @param {BuildHistory} h @returns {Build | null} */
export function redoBuild(h) {
  if (h.at >= h.steps.length - 1) return null;
  h.at++;
  return JSON.parse(h.steps[h.at]);
}

/**
 * What a click types at the cursor once the SQL isn't one clicks could have made: a table as ", table" (to add to a
 * FROM list), a column as table.column (with Ctrl, ", table.column", to add to a list), a line as its join.
 * @param {Pick} pick @param {boolean} ctrl
 */
export function clickText(pick, ctrl) {
  if (pick.kind === "table") return `, ${sqlIdent(pick.table)}`;
  if (pick.kind === "column") return `${ctrl ? ", " : ""}${sqlIdent(pick.table)}.${sqlIdent(pick.column)}`;
  const on = pick.from.columns.map((c, i) => `${sqlIdent(pick.from.table)}.${sqlIdent(c)} = ${sqlIdent(pick.to.table)}.${sqlIdent(pick.to.columns[i] ?? c)}`).join(" AND ");
  return `${sqlIdent(pick.from.table)} JOIN ${sqlIdent(pick.to.table)} ON ${on}`;
}
