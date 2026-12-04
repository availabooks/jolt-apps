// @ts-check
import { cellValue, dropZone, isoToSerial, splitStatements, uniqueNames } from "./data.js";
import { quoteIdent } from "./model.js";

/**
 * Database files: plain-text SQL dumps in pg_dump's format, which any PostgreSQL can restore with
 * `psql -f file.sql`. Pure functions, with no Office or database calls: writing a dump from tables already
 * read, splitting a dump into the statements and COPY blocks to run, and turning its values into cells.
 *
 * @typedef {import("./data.js").SqlType} SqlType
 * @typedef {{ name: string, type: string, notNull: boolean }} DumpColumn  type as PostgreSQL writes it, e.g. "character varying(20)"
 * @typedef {{ name: string, columns: DumpColumn[], rows: (string | null)[][], primaryKey: string[] }} DumpTable
 *   rows: each value as PostgreSQL's text for it, or null
 * @typedef {{ table: string, columns: string[], refTable: string, refColumns: string[], valid: boolean }} DumpForeignKey
 *   valid false: some rows have no match, so the constraint is added NOT VALID (checked for new rows only)
 * @typedef {{ kind: "sql", text: string } | { kind: "copy", head: string, data: string }} DumpItem
 *   head: "COPY public.t (a, b) FROM stdin"; data: the rows in COPY's text format, each ending in a newline
 */

/** One value in COPY's text format: \N for NULL, and backslash, tab and line breaks escaped. @param {string | null} v */
export const copyValue = (v) => (v === null ? "\\N" : v.replace(/\\/g, "\\\\").replace(/\t/g, "\\t").replace(/\n/g, "\\n").replace(/\r/g, "\\r"));

/** A constraint or index name PostgreSQL accepts (63 characters at most). @param {string} name */
const constraintName = (name) => name.slice(0, 63);

/**
 * A dump of the tables: CREATE TABLE for each, their rows as COPY blocks, then the primary keys and the
 * foreign keys, in the order pg_dump uses so a restore never adds a key before its data.
 * @param {{ version: string, made: Date, tables: DumpTable[], foreignKeys: DumpForeignKey[] }} d
 */
export function buildDump({ version, made, tables, foreignKeys }) {
  const q = (/** @type {string} */ name) => `public.${quoteIdent(name)}`;
  const out = [
    "--",
    "-- PostgreSQL database dump, made by SQL for Excel",
    `-- ${made.toISOString().slice(0, 19).replace("T", " ")} UTC · PostgreSQL ${version || "18"} (PGlite)`,
    "--",
    '-- Restore it into any PostgreSQL database with:  psql -d your_database -f "this file.sql"',
    "-- or load it in SQL for Excel: Data model > ☰ menu > Import data.",
    "--",
    "",
    "SET client_encoding = 'UTF8';",
    "SET standard_conforming_strings = on;",
    "",
  ];
  for (const t of tables) {
    out.push(`--`, `-- Table: ${t.name}`, `--`, "", `CREATE TABLE ${q(t.name)} (`);
    out.push(t.columns.map((c) => `    ${quoteIdent(c.name)} ${c.type}${c.notNull ? " NOT NULL" : ""}`).join(",\n"));
    out.push(");", "");
  }
  for (const t of tables) {
    out.push(`--`, `-- Data for ${t.name}: ${t.rows.length.toLocaleString("en-US")} rows`, `--`, "");
    out.push(`COPY ${q(t.name)} (${t.columns.map((c) => quoteIdent(c.name)).join(", ")}) FROM stdin;`);
    for (const r of t.rows) out.push(r.map(copyValue).join("\t"));
    out.push("\\.", "");
  }
  const keyed = tables.filter((t) => t.primaryKey.length);
  if (keyed.length) out.push("--", "-- Primary keys", "--", "");
  for (const t of keyed) {
    out.push(`ALTER TABLE ONLY ${q(t.name)}`, `    ADD CONSTRAINT ${quoteIdent(constraintName(`${t.name}_pkey`))} PRIMARY KEY (${t.primaryKey.map(quoteIdent).join(", ")});`, "");
  }
  if (foreignKeys.length) out.push("--", "-- Foreign keys. NOT VALID ones have rows with no match; PostgreSQL checks only new rows against them.", "--", "");
  for (const f of foreignKeys) {
    const name = constraintName(`${f.table}_${f.columns.join("_")}_fkey`);
    out.push(
      `ALTER TABLE ONLY ${q(f.table)}`,
      `    ADD CONSTRAINT ${quoteIdent(name)} FOREIGN KEY (${f.columns.map(quoteIdent).join(", ")}) REFERENCES ${q(f.refTable)}(${f.refColumns.map(quoteIdent).join(", ")})${f.valid ? "" : " NOT VALID"};`,
      "",
    );
  }
  out.push("--", "-- End of dump", "--", "");
  return out.join("\n");
}

/**
 * Split a dump into what to run: SQL statements, and COPY … FROM stdin blocks with their data. psql
 * commands (lines starting with a backslash, like \connect) are left out.
 * @param {string} text
 * @returns {DumpItem[]}
 */
export function parseDump(text) {
  /** @type {DumpItem[]} */
  const items = [];
  const lines = text.replace(/^﻿/, "").split(/\r?\n/);
  /** @type {string[]} */
  let buffer = [];
  const flush = () => {
    for (const s of splitStatements(buffer.join("\n"))) items.push({ kind: "sql", text: s.text });
    buffer = [];
  };
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const copy = /^\s*(COPY\s+.+?\s+FROM\s+stdin\b[^;]*?)\s*;\s*$/i.exec(line);
    if (copy) {
      flush();
      const data = [];
      for (i++; i < lines.length && lines[i] !== "\\."; i++) data.push(lines[i]);
      items.push({ kind: "copy", head: copy[1], data: data.length ? data.join("\n") + "\n" : "" });
      continue;
    }
    if (/^\s*\\/.test(line)) continue;
    buffer.push(line);
  }
  flush();
  return items;
}

/**
 * Statements a dump may hold that don't belong in this database: settings (one of pg_dump's empties the
 * search path), owners, permissions, extensions, schemas and databases.
 * @param {string} sql
 */
export const skipStatement = (sql) =>
  /^(SET|RESET)\s|^SELECT\s+pg_catalog\.set_config\s*\(|^ALTER\s+\w+(\s+\w+)?\s+.*\sOWNER\s+TO\s|^(GRANT|REVOKE)\s|^COMMENT\s+ON\s+(EXTENSION|SCHEMA|DATABASE)\s|^(CREATE|ALTER|DROP)\s+(EXTENSION|SCHEMA|DATABASE)\s/is.test(
    sql.replace(/^(\s*--[^\n]*\n)*\s*/, ""),
  );

/**
 * Point names qualified with the public schema at another schema instead: `public.t` → `load.t`. Text in
 * quotes is left alone.
 * @param {string} sql @param {string} schema
 */
export function requalify(sql, schema) {
  return sql
    .split(/('(?:[^']|'')*')/)
    .map((part, i) => (i % 2 ? part : part.replace(/(^|[^\w."$])(?:"public"|public)\s*\.\s*/gi, `$1${schema}.`)))
    .join("");
}

/**
 * The SQL that lists a schema's primary and foreign keys, one row each: table, "p" or "f", its columns, and
 * for a foreign key the table and columns it refers to and that table's schema, then the constraint's name and
 * whether it's validated (false for NOT VALID). Columns are joined by character 31.
 * @param {string} schema
 */
export const constraintsSQL = (schema) => `SELECT c.relname, con.contype::text,
  (SELECT string_agg(a.attname, chr(31) ORDER BY k.n) FROM unnest(con.conkey) WITH ORDINALITY k(attnum, n) JOIN pg_attribute a ON a.attrelid = con.conrelid AND a.attnum = k.attnum),
  rc.relname,
  (SELECT string_agg(a.attname, chr(31) ORDER BY k.n) FROM unnest(con.confkey) WITH ORDINALITY k(attnum, n) JOIN pg_attribute a ON a.attrelid = con.confrelid AND a.attnum = k.attnum),
  rn.nspname,
  con.conname,
  con.convalidated
FROM pg_constraint con
JOIN pg_class c ON c.oid = con.conrelid
LEFT JOIN pg_class rc ON rc.oid = con.confrelid
LEFT JOIN pg_namespace rn ON rn.oid = rc.relnamespace
WHERE c.relnamespace = ${quoteLiteral(schema)}::regnamespace AND con.contype IN ('p', 'f')
ORDER BY c.relname, con.contype DESC, con.conname`;

/** The SQL that lists a schema's tables and their columns, in order: table, column, type, NOT NULL. @param {string} schema */
export const columnsSQL = (schema) => `SELECT c.relname, a.attname, format_type(a.atttypid, a.atttypmod), a.attnotnull
FROM pg_attribute a JOIN pg_class c ON c.oid = a.attrelid
WHERE c.relnamespace = ${quoteLiteral(schema)}::regnamespace AND c.relkind IN ('r', 'p') AND a.attnum > 0 AND NOT a.attisdropped
ORDER BY c.relname, a.attnum`;

/** @param {string} s */
const quoteLiteral = (s) => `'${s.replace(/'/g, "''")}'`;

/**
 * Which of this app's types a PostgreSQL type is closest to: varchar and uuid are text, smallint is
 * integer, real is double precision, timestamptz is timestamp, and so on.
 * @param {string} declared as format_type writes it
 * @returns {SqlType}
 */
export function sqlFamily(declared) {
  const t = declared.toLowerCase().trim();
  if (/^(smallint|integer|int|int2|int4|smallserial|serial)\b/.test(t)) return "integer";
  if (/^(bigint|int8|bigserial)\b/.test(t)) return "bigint";
  if (/^(numeric|decimal|money)\b/.test(t)) return "numeric";
  if (/^(real|double precision|float)/.test(t)) return "double precision";
  if (/^bool/.test(t)) return "boolean";
  if (/^date\b/.test(t)) return "date";
  if (/^timestamp/.test(t)) return "timestamp";
  if (/^time\b/.test(t)) return "time";
  return "text";
}

/** Excel number formats for each type's column, when written to a sheet. Text is "@" so "01234" stays text. */
export const EXCEL_FORMATS = /** @type {Record<SqlType, string>} */ ({
  text: "@",
  integer: "General",
  bigint: "General",
  numeric: "General",
  "double precision": "General",
  boolean: "General",
  date: "yyyy-mm-dd",
  timestamp: "yyyy-mm-dd hh:mm:ss",
  time: "hh:mm:ss",
});

/**
 * A value from PostgreSQL (as text) as an Excel cell value: numbers as numbers, true/false as TRUE/FALSE,
 * dates and times as serial numbers, and anything that doesn't fit as text.
 * @param {string | null} v @param {SqlType} type
 * @returns {string | number | boolean}
 */
export function excelCell(v, type) {
  if (v === null) return "";
  switch (type) {
    case "integer":
    case "bigint":
    case "numeric":
    case "double precision": {
      const n = Number(v);
      return Number.isFinite(n) ? n : v;
    }
    case "boolean":
      return v === "t" || v === "true";
    case "date":
    case "timestamp": {
      const serial = isoToSerial(dropZone(v));
      return serial ?? v;
    }
    case "time": {
      const m = /^(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?/.exec(v);
      return m ? (+m[1] * 3600 + +m[2] * 60 + Number(m[3] ?? 0)) / 86400 : v;
    }
  }
  return cellValue(v);
}

/**
 * A name Excel accepts for a Table, unique among `taken`: letters, digits, _ and ., starting with a letter
 * or _, and not something Excel would read as a cell address (like A1 or R1C1).
 * @param {string} name @param {string[]} taken
 */
export function excelTableName(name, taken) {
  let n = name.replace(/[^A-Za-z0-9_.]+/g, "_").replace(/^_+(?=.)/, "").slice(0, 200);
  if (!/^[A-Za-z_]/.test(n) || /^[A-Za-z]{1,3}\d+$/.test(n) || /^[RrCc]$/.test(n) || /^[Rr]\d*[Cc]\d*$/.test(n)) n = `T_${n}`;
  return uniqueNames([...taken, n]).at(-1) ?? n;
}
