// @ts-check

/**
 * Pure functions for moving data between Excel and PostgreSQL, with no Office or database calls, so
 * they're easy to test.
 *
 * Excel → SQL: a block of cell values (with their number formats and displayed text) becomes columns with a
 * suggested SQL type. Once the type is settled (see model.js), convertColumn turns each cell into the text
 * PostgreSQL reads for that type, and toCSV packs the columns for COPY.
 * SQL → Excel: a result set becomes a grid of cell values plus the styling to apply.
 */

/**
 * @typedef {"text" | "integer" | "bigint" | "numeric" | "double precision" | "boolean" | "date" | "timestamp" | "time"} SqlType
 * @typedef {{ key: string, label: string, name: string, inferred: SqlType, cells: unknown[], texts: string[] | null, declared?: string }} Column
 *   One column as read from Excel. key is the Excel header (or V3 for a blank one), made unique; it's how
 *   the data model refers to the column. name is the suggested SQL name. cells are the raw values, and
 *   texts the displayed text (only read for some columns; see excel.js). declared: the PostgreSQL type, for
 *   a table loaded from a database file, such as "character varying(20)".
 * @typedef {{ rows: number, columns: Column[] }} Frame
 * @typedef {{ row: number, col: number, rows: number, cols: number,
 *   kind: "title" | "header" | "end" | "text" | "format" | "table", format?: string }} Mark
 *   A rectangle of the grid that gets some styling. row/col are 0-based within the grid.
 *   "table" covers a whole table (header and values), for autofitting or making an Excel Table.
 * @typedef {{ values: (string | number | boolean)[][], width: number, marks: Mark[] }} Grid
 * @typedef {{ name: string, dataTypeID: number }} Field
 */

/** Every type a column can be imported as, in the order the Type list shows them. */
export const SQL_TYPES = /** @type {SqlType[]} */ (["text", "integer", "bigint", "numeric", "double precision", "boolean", "date", "timestamp", "time"]);

/** Excel error values arrive as text, like "#N/A". They become NULL. */
const ERROR_VALUE = /^#(N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/;

/** PostgreSQL's reserved words, which can't be used as names without quotes. */
const RESERVED = new Set(
  ("all analyse analyze and any array as asc asymmetric authorization binary both case cast check collate collation column " +
    "concurrently constraint create cross current_catalog current_date current_role current_schema current_time " +
    "current_timestamp current_user default deferrable desc distinct do else end except false fetch for foreign freeze " +
    "from full grant group having ilike in initially inner intersect into is isnull join lateral leading left like limit " +
    "localtime localtimestamp natural not notnull null offset on only or order outer overlaps placing primary references " +
    "returning right select session_user similar some symmetric system_user table tablesample then to trailing true union " +
    "unique user using variadic verbose when where window with").split(" "),
);

/** Text that means "no value" in a column of numbers or dates. */
const NO_VALUE = /^(n\/?a|none|null|nil|-+|—|–|\?|\.)$/i;

/** @param {unknown} v */
export const isMissing = (v) => v === null || v === undefined || (typeof v === "string" && (v.trim() === "" || ERROR_VALUE.test(v.trim())));

/**
 * Text that is really a number: "1,234", "$5.00", "(12)", "45%". Returns the number, or null.
 * @param {string} s
 */
export function parseNumber(s) {
  let t = s.trim().replace(/[$€£¥,\s]/g, "");
  let negative = false;
  if (/^\(.*\)$/.test(t)) {
    negative = true;
    t = t.slice(1, -1);
  }
  const percent = t.endsWith("%");
  if (percent) t = t.slice(0, -1);
  if (!/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) return null;
  const n = Number(t) * (percent ? 0.01 : 1);
  return negative ? -n : n;
}

/**
 * Is this an Excel date or time number format? Quoted text and [colour]/[$-409] sections are ignored.
 * @param {string} format
 * @returns {"date" | "datetime" | "time" | null}
 */
export function dateKind(format) {
  if (!format || format === "General") return null;
  const f = format.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "").replace(/\\./g, "");
  const date = /[dy]/i.test(f) || /m{3,}/i.test(f);
  const time = /[hs]/i.test(f);
  if (date) return time ? "datetime" : "date";
  return time ? "time" : null;
}

/**
 * Make a valid SQL name that never needs quotes: lowercase words joined by _. "Order ID" → "order_id",
 * "SalesData" → "sales_data", "2024 Sales" → "x2024_sales", "order" → "order_".
 * @param {string} text @param {string} fallback
 */
export function sqlName(text, fallback) {
  let n = String(text ?? "")
    .normalize("NFKD")
    .replace(/[̀-ͯ]/g, "")
    // Split camelCase and PascalCase: "SalesData" → "Sales_Data", "OrderID" → "Order_ID", "XMLFile" → "XML_File".
    .replace(/([a-z0-9])([A-Z])/g, "$1_$2")
    .replace(/([A-Z]+)([A-Z][a-z])/g, "$1_$2")
    .replace(/[^A-Za-z0-9_]+/g, "_")
    .replace(/_+/g, "_")
    .replace(/^_+|_+$/g, "")
    .toLowerCase();
  if (!n) n = fallback;
  if (/^[0-9]/.test(n)) n = "x" + n;
  n = n.slice(0, 60);
  if (RESERVED.has(n)) n += "_";
  return n;
}

/** Make names unique, ignoring case, by adding _2, _3… @param {string[]} names */
export function uniqueNames(names) {
  const seen = new Set();
  return names.map((n) => {
    let name = n;
    for (let i = 2; seen.has(name.toLowerCase()); i++) name = `${n}_${i}`;
    seen.add(name.toLowerCase());
    return name;
  });
}

/** The first row is probably headers if it's all text and some row below has a number in it. @param {unknown[][]} values */
export function looksLikeHeaders(values) {
  if (values.length < 2) return false;
  const first = values[0].every((v) => typeof v === "string" && v.trim() !== "");
  return first && values.slice(1).some((row) => row.some((v) => typeof v === "number"));
}

/**
 * Turn a block of Excel values into columns, each with a suggested SQL type.
 * @param {unknown[][]} values
 * @param {{ formats?: string[][] | null, texts?: string[][] | null, headers: boolean }} options same shape as values
 * @returns {Frame}
 */
export function toFrame(values, { formats = null, texts = null, headers }) {
  // Not Math.max(...rows): a big table has more rows than a function can take arguments.
  const width = values.reduce((w, r) => Math.max(w, r.length), 0);
  const skip = headers ? 1 : 0;
  const body = values.slice(skip);
  const labels = Array.from({ length: width }, (_, c) => (headers ? String(values[0]?.[c] ?? "").trim() : ""));
  const keys = uniqueNames(labels.map((l, c) => l || `V${c + 1}`));
  const names = uniqueNames(labels.map((l, c) => sqlName(l, `column_${c + 1}`)));
  const columns = keys.map((key, c) => {
    const cells = body.map((row) => row[c]);
    const cellFormats = formats?.slice(skip).map((row) => row?.[c] ?? "General") ?? [];
    return {
      key,
      label: labels[c] || key,
      name: names[c],
      inferred: inferSqlType(cells, cellFormats),
      cells,
      texts: texts ? texts.slice(skip).map((row) => String(row?.[c] ?? "")) : null,
    };
  });
  return { rows: body.length, columns };
}

/**
 * The SQL type a column of cells suggests: TRUE/FALSE → boolean; whole numbers → integer (bigint when
 * they're too big); other numbers → numeric; numbers mostly formatted as dates → date, timestamp or time;
 * anything else → text. Number-like text ("1,234", "$5") counts as numbers.
 * @param {unknown[]} cells @param {string[]} formats
 * @returns {SqlType}
 */
export function inferSqlType(cells, formats) {
  // "n/a" or "-" among numbers means no value: they don't make the column text (they're reported when imported).
  const present = cells.filter((v) => !isMissing(v) && !(typeof v === "string" && NO_VALUE.test(v.trim())));
  if (!present.length) return "text";
  if (present.every((v) => typeof v === "boolean")) return "boolean";
  const numbers = present.map((v) => (typeof v === "number" ? v : typeof v === "string" ? parseNumber(v) : null));
  if (numbers.some((n) => n === null)) return "text";
  const nums = /** @type {number[]} */ (numbers);
  const numberCount = cells.filter((v) => typeof v === "number").length;
  // Numbers formatted as text, or with leading zeros ("00000"), are codes like zip codes: keep them as text.
  const coded = cells.filter((v, i) => typeof v === "number" && /^(@|0{2,})$/.test(formats[i] ?? "")).length;
  if (numberCount && coded * 2 >= numberCount) return "text";
  const kinds = cells.map((v, i) => (typeof v === "number" ? dateKind(formats[i] ?? "") : null)).filter(Boolean);
  if (numberCount && kinds.length * 2 >= numberCount) {
    if (kinds.every((k) => k === "time") && nums.every((n) => n >= 0 && n < 1)) return "time";
    return kinds.includes("datetime") || kinds.includes("time") || nums.some((n) => n % 1 !== 0) ? "timestamp" : "date";
  }
  if (nums.every((n) => Number.isInteger(n))) return nums.every((n) => Math.abs(n) < 2 ** 31) ? "integer" : "bigint";
  return "numeric";
}

/** Excel's day 0 is 1899-12-30 (allowing for its 1900 leap-year bug). @param {number} serial */
export function serialToISO(serial, withTime = false) {
  const ms = Math.round((serial - 25569) * 86400000);
  const iso = new Date(ms).toISOString();
  return withTime ? iso.slice(0, 19).replace("T", " ") : iso.slice(0, 10);
}

/** "2024-01-02" or "2024-01-02 10:30:00" → an Excel serial number, or null. @param {string} iso */
export function isoToSerial(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?)?$/.exec(iso.trim());
  if (!m) return null;
  const ms = Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0), Number(`0.${m[7] ?? 0}`) * 1000);
  return ms / 86400000 + 25569;
}

/** Drop a time zone after a time: "2024-01-02 10:00:00+00" → "2024-01-02 10:00:00". Excel has no time zones. @param {string} s */
export const dropZone = (s) => s.replace(/(\d{2}:\d{2}(?::\d{2})?(?:\.\d+)?)\s*(?:Z|[+-]\d{2}(?::?\d{2})?)$/, "$1");

/** "10:30", "10:30:15", "2:05 PM" → "HH:MM:SS", or null. @param {string} s */
function parseTime(s) {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?\s*([AaPp][Mm])?$/.exec(s.trim());
  if (!m) return null;
  let h = +m[1];
  if (m[4]) {
    if (h < 1 || h > 12) return null;
    h = (h % 12) + (/p/i.test(m[4]) ? 12 : 0);
  }
  if (h > 23 || +m[2] > 59 || +(m[3] ?? 0) > 59) return null;
  return `${String(h).padStart(2, "0")}:${m[2]}:${(m[3] ?? "00").padStart(2, "0")}`;
}

/** A fraction of a day as "HH:MM:SS". @param {number} n */
function dayFractionToTime(n) {
  const secs = Math.round((n - Math.floor(n)) * 86400) % 86400;
  const pad = (/** @type {number} */ x) => String(x).padStart(2, "0");
  return `${pad(Math.floor(secs / 3600))}:${pad(Math.floor(secs / 60) % 60)}:${pad(secs % 60)}`;
}

/**
 * A date (and maybe a time) typed as text: "2024-01-31", "1/31/2024" (month first, as in US Excel),
 * "31 Jan 2024", "2024-01-31 10:30". Returns an Excel serial number, or null.
 * @param {string} s
 */
function parseDateText(s) {
  const t = s.trim();
  const iso = isoToSerial(dropZone(t));
  if (iso !== null) return iso;
  const us = /^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})(?:\s+(.+))?$/.exec(t);
  if (us) {
    const year = us[3].length === 2 ? 2000 + +us[3] - (+us[3] >= 30 ? 100 : 0) : +us[3];
    const month = +us[1];
    const day = +us[2];
    if (month < 1 || month > 12 || day < 1 || day > 31) return null;
    const time = us[4] ? parseTime(us[4]) : "00:00:00";
    if (!time) return null;
    const [h, mi, se] = time.split(":").map(Number);
    return Date.UTC(year, month - 1, day, h, mi, se) / 86400000 + 25569;
  }
  // "31 Jan 2024", "January 31, 2024": only when it names a month, so plain numbers aren't read as dates.
  if (/[A-Za-z]{3}/.test(t)) {
    const ms = Date.parse(t + (/\d{1,2}:\d{2}/.test(t) ? " UTC" : " 00:00 UTC"));
    if (!Number.isNaN(ms)) return ms / 86400000 + 25569;
  }
  return null;
}

const TRUE_WORDS = new Set(["true", "t", "yes", "y", "1"]);
const FALSE_WORDS = new Set(["false", "f", "no", "n", "0"]);

/**
 * One cell as the text PostgreSQL reads for `type`, or null for NULL. Returns undefined when the cell
 * can't be read as that type (it's then NULL, and counted as a failure).
 * @param {unknown} v the raw value @param {string | undefined} text the displayed text, if read @param {SqlType} type
 * @returns {string | null | undefined}
 */
export function convertValue(v, text, type) {
  if (isMissing(v)) return null;
  switch (type) {
    case "text":
      // The displayed text keeps leading zeros (zip codes) and shows dates as dates.
      if (typeof v === "number") return text?.trim() && !/^#+$/.test(text.trim()) ? text.trim() : String(v);
      if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
      return String(v).trim();
    case "integer":
    case "bigint": {
      const n = typeof v === "number" ? v : typeof v === "string" ? parseNumber(v) : null;
      if (n === null || !Number.isInteger(n)) return undefined;
      if (type === "integer" ? Math.abs(n) >= 2 ** 31 : !Number.isSafeInteger(n)) return undefined;
      return String(n);
    }
    case "numeric":
    case "double precision": {
      const n = typeof v === "number" ? v : typeof v === "string" ? parseNumber(v) : null;
      return n === null || !Number.isFinite(n) ? undefined : String(n);
    }
    case "boolean": {
      if (typeof v === "boolean") return v ? "true" : "false";
      const w = String(v).trim().toLowerCase();
      return TRUE_WORDS.has(w) ? "true" : FALSE_WORDS.has(w) ? "false" : undefined;
    }
    case "date":
    case "timestamp": {
      const serial = typeof v === "number" ? v : typeof v === "string" ? parseDateText(v) : null;
      if (serial === null || serial < 1 || serial > 2958466) return undefined;
      return type === "date" ? serialToISO(Math.floor(serial)) : serialToISO(serial, true);
    }
    case "time":
      if (typeof v === "number") return v >= 0 ? dayFractionToTime(v) : undefined;
      return typeof v === "string" ? (parseTime(v) ?? undefined) : undefined;
  }
  return undefined;
}

/**
 * Convert a column for import. Cells that can't be read as the type become NULL and are counted, with a
 * few examples to show the user.
 * @param {Column} c @param {SqlType} type
 * @returns {{ values: (string | null)[], failures: number, examples: string[] }}
 */
export function convertColumn(c, type) {
  let failures = 0;
  /** @type {Set<string>} */
  const examples = new Set();
  const values = c.cells.map((v, i) => {
    const out = convertValue(v, c.texts?.[i], type);
    if (out !== undefined) return out;
    failures++;
    if (examples.size < 3) examples.add(String(v));
    return null;
  });
  return { values, failures, examples: [...examples] };
}

/**
 * Columns of converted values as CSV for COPY … (FORMAT csv). Every value is quoted, so an empty string
 * stays an empty string; NULL is an empty, unquoted field.
 * @param {(string | null)[][]} columns
 */
export function toCSV(columns) {
  const n = Math.max(0, ...columns.map((c) => c.length));
  const lines = [];
  for (let r = 0; r < n; r++) lines.push(columns.map((c) => (c[r] == null ? "" : `"${c[r].replace(/"/g, '""')}"`)).join(","));
  return lines.join("\n") + (n ? "\n" : "");
}

// ---- SQL → Excel -----------------------------------------------------------------------------------------

/** PostgreSQL type ids that come back as text but are dates or times in Excel. */
const DATE_TYPES = { 1082: "yyyy-mm-dd", 1114: "yyyy-mm-dd hh:mm:ss", 1184: "yyyy-mm-dd hh:mm:ss", 1083: "hh:mm:ss" };

/**
 * One result value as an Excel cell value. Dates and times become serial numbers (formatted by the grid).
 * @param {unknown} v @param {number} typeId
 * @returns {string | number | boolean}
 */
export function excelValue(v, typeId) {
  if (v === null || v === undefined) return "";
  if (typeId in DATE_TYPES && typeof v === "string") {
    if (typeId === 1083) {
      const t = parseTime(v);
      if (t) {
        const [h, m, s] = t.split(":").map(Number);
        return (h * 3600 + m * 60 + s) / 86400;
      }
    }
    const serial = isoToSerial(dropZone(v));
    if (serial !== null) return serial;
  }
  return cellValue(v);
}

/**
 * A result set as a grid: an optional title, the column names as a header, then the rows. Date and time
 * columns get number formats.
 * @param {{ title?: string, fields: Field[], rows: unknown[][] }} result
 * @returns {Grid}
 */
export function resultToGrid({ title, fields, rows }) {
  /** @type {(string | number | boolean)[][]} */
  const values = [];
  /** @type {Mark[]} */
  const marks = [];
  const width = Math.max(1, fields.length);
  if (title) {
    marks.push({ row: 0, col: 0, rows: 1, cols: 1, kind: "title" });
    values.push([title]);
  }
  const start = values.length;
  if (fields.length) {
    marks.push({ row: start, col: 0, rows: 1, cols: width, kind: "header" });
    values.push(fields.map((f) => cellValue(f.name)));
  }
  for (const r of rows) values.push(fields.map((f, i) => excelValue(r[i], f.dataTypeID)));
  const n = rows.length;
  if (fields.length) {
    if (n) marks.push({ row: start + n, col: 0, rows: 1, cols: width, kind: "end" });
    marks.push({ row: start, col: 0, rows: n + 1, cols: width, kind: "table" });
    fields.forEach((f, c) => {
      const format = /** @type {Record<number, string>} */ (DATE_TYPES)[f.dataTypeID];
      if (format && n) marks.push({ row: start + 1, col: c, rows: n, cols: 1, kind: "format", format });
    });
  }
  return { values: values.map((r) => [...r, ...Array(width - r.length).fill("")].slice(0, width)), width, marks };
}

/** Lines of text as a grid in one column, in a monospaced font. @param {string} title @param {string[]} lines @returns {Grid} */
export function textGrid(title, lines) {
  return {
    values: [[title], ...lines.map((l) => [cellValue(l)])],
    width: 1,
    marks: [
      { row: 0, col: 0, rows: 1, cols: 1, kind: "title" },
      { row: 1, col: 0, rows: lines.length, cols: 1, kind: "text" },
    ],
  };
}

/**
 * A value Excel will store as-is. Text that starts with "=" would become a formula, so it gets a leading apostrophe.
 * @param {unknown} v
 * @returns {string | number | boolean}
 */
export function cellValue(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "number") return Number.isFinite(v) ? v : String(v);
  if (typeof v === "boolean") return v;
  if (typeof v === "object") return JSON.stringify(v);
  const s = String(v);
  return /^[=+\-@]/.test(s) && !/^[-+]?\d/.test(s) ? "'" + s : s;
}

/** "Sheet1!A1:D20" → ["Sheet1", "A1:D20"], unquoting names like 'My Sheet'. @param {string} address */
export function splitAddress(address) {
  const i = address.lastIndexOf("!");
  return [address.slice(0, i).replace(/^'|'$/g, "").replace(/''/g, "'"), address.slice(i + 1)];
}

/** A sheet name Excel accepts: no []:*?/\ and at most 31 characters. @param {string} name */
export function sheetName(name) {
  const n = name.replace(/[[\]:*?/\\]/g, " ").replace(/^'+|'+$/g, "").trim().slice(0, 31);
  return n || "SQL Output";
}

/** "SQL Output", then "SQL Output 2"… whichever isn't taken. @param {string} base @param {string[]} taken */
export function freeSheetName(base, taken) {
  const used = new Set(taken.map((t) => t.toLowerCase()));
  const b = sheetName(base);
  if (!used.has(b.toLowerCase())) return b;
  for (let i = 2; ; i++) {
    const suffix = ` ${i}`;
    const n = b.slice(0, 31 - suffix.length) + suffix;
    if (!used.has(n.toLowerCase())) return n;
  }
}

/**
 * One name for a new sheet and the Excel Table on it, so it suits both: a Table name's letters, digits, _
 * and . (anything else, such as spaces, becomes _), starting with a letter or _, not like a cell address
 * (A1, R1C1), and no longer than a sheet name's 31 characters. "_2", "_3"… is added if it's taken.
 * @param {string} name @param {string[]} taken sheet, Table and defined names in the workbook
 */
export function tableSheetName(name, taken) {
  let n = /[\p{L}\p{N}]/u.test(name) ? name.trim().replace(/[^\p{L}\p{N}_.]+/gu, "_").replace(/^_+(?=.)/, "").replace(/(?<=.)_+$/, "") : "Result";
  if (!/^[\p{L}_]/u.test(n) || /^[A-Za-z]{1,3}\d+$/.test(n) || /^[RrCc]$/.test(n) || /^[Rr]\d*[Cc]\d*$/.test(n)) n = `T_${n}`;
  n = n.slice(0, 31);
  const used = new Set(taken.map((t) => t.toLowerCase()));
  if (!used.has(n.toLowerCase())) return n;
  for (let i = 2; ; i++) {
    const suffix = `_${i}`;
    const c = n.slice(0, 31 - suffix.length) + suffix;
    if (!used.has(c.toLowerCase())) return c;
  }
}

/** A name that's safe in a file name on any system: "Sales / 2024?" → "Sales 2024". @param {string} name */
export function safeFileName(name) {
  return name.replace(/[<>:"/\\|?*\u0000-\u001f]+/g, " ").replace(/\s+/g, " ").trim().slice(0, 80) || "query";
}

// ---- SQL text --------------------------------------------------------------------------------------------

/**
 * Split SQL into statements at the semicolons that end them, skipping semicolons inside strings, quoted
 * names, dollar-quoted bodies and comments. Statements that are only comments or blank are dropped.
 * @param {string} sql
 * @returns {{ text: string, start: number }[]} start is where the statement's text begins in `sql`
 */
export function splitStatements(sql) {
  /** @type {{ text: string, start: number }[]} */
  const out = [];
  let begin = 0;
  let hasCode = false;
  const push = (/** @type {number} */ end) => {
    const raw = sql.slice(begin, end);
    const lead = raw.length - raw.trimStart().length;
    if (hasCode) out.push({ text: raw.trim(), start: begin + lead });
    hasCode = false;
  };
  let i = 0;
  while (i < sql.length) {
    const ch = sql[i];
    const next = sql[i + 1];
    if (ch === "-" && next === "-") {
      const nl = sql.indexOf("\n", i);
      i = nl < 0 ? sql.length : nl + 1;
    } else if (ch === "/" && next === "*") {
      let depth = 1;
      i += 2;
      while (i < sql.length && depth) {
        if (sql[i] === "/" && sql[i + 1] === "*") (depth++, (i += 2));
        else if (sql[i] === "*" && sql[i + 1] === "/") (depth--, (i += 2));
        else i++;
      }
    } else if (ch === "'" || ch === '"') {
      hasCode = true;
      const escapes = ch === "'" && /[eE]/.test(sql[i - 1] ?? "") && !/[A-Za-z0-9_]/.test(sql[i - 2] ?? "");
      i++;
      while (i < sql.length) {
        if (escapes && sql[i] === "\\") i += 2;
        else if (sql[i] === ch && sql[i + 1] === ch) i += 2;
        else if (sql[i] === ch) {
          i++;
          break;
        } else i++;
      }
    } else if (ch === "$" && !/[A-Za-z0-9_]/.test(sql[i - 1] ?? "")) {
      const tag = /^\$([A-Za-z_][A-Za-z0-9_]*)?\$/.exec(sql.slice(i));
      hasCode = true;
      if (tag) {
        const close = sql.indexOf(tag[0], i + tag[0].length);
        i = close < 0 ? sql.length : close + tag[0].length;
      } else i++;
    } else if (ch === ";") {
      push(i);
      begin = i + 1;
      i++;
    } else {
      if (!/\s/.test(ch)) hasCode = true;
      i++;
    }
  }
  push(sql.length);
  return out;
}

/**
 * @typedef {{ kind: "word" | "name" | "num" | "str" | "op", text: string }} SqlToken
 *   word: an unquoted name or keyword, lowercase; name: a quoted name, unquoted and lowercase; num: a number;
 *   str: a string or dollar-quoted body (its text isn't kept); op: any other character
 */

/**
 * The SQL as tokens, skipping comments: enough to read which tables a query uses and how it joins them.
 * @param {string} sql
 * @returns {SqlToken[]}
 */
export function sqlTokens(sql) {
  /** @type {SqlToken[]} */
  const out = [];
  let i = 0;
  while (i < sql.length) {
    const ch = sql[i];
    const next = sql[i + 1];
    if (ch === "-" && next === "-") {
      const nl = sql.indexOf("\n", i);
      i = nl < 0 ? sql.length : nl + 1;
    } else if (ch === "/" && next === "*") {
      let depth = 1;
      i += 2;
      while (i < sql.length && depth) {
        if (sql[i] === "/" && sql[i + 1] === "*") (depth++, (i += 2));
        else if (sql[i] === "*" && sql[i + 1] === "/") (depth--, (i += 2));
        else i++;
      }
    } else if (ch === "'") {
      const escapes = /[eE]/.test(sql[i - 1] ?? "") && !/[A-Za-z0-9_]/.test(sql[i - 2] ?? "");
      i++;
      while (i < sql.length) {
        if (escapes && sql[i] === "\\") i += 2;
        else if (sql[i] === "'" && sql[i + 1] === "'") i += 2;
        else if (sql[i] === "'") {
          i++;
          break;
        } else i++;
      }
      // E'…' was read as the word e, then the string.
      if (escapes && out.at(-1)?.kind === "word" && out.at(-1)?.text === "e") out.pop();
      out.push({ kind: "str", text: "" });
    } else if (ch === '"') {
      let name = "";
      i++;
      while (i < sql.length) {
        if (sql[i] === '"' && sql[i + 1] === '"') (name += '"', (i += 2));
        else if (sql[i] === '"') {
          i++;
          break;
        } else name += sql[i++];
      }
      out.push({ kind: "name", text: name.toLowerCase() });
    } else if (ch === "$" && /^\$([A-Za-z_][A-Za-z0-9_]*)?\$/.test(sql.slice(i, i + 80)) && !/[A-Za-z0-9_]/.test(sql[i - 1] ?? "")) {
      const tag = /** @type {RegExpExecArray} */ (/^\$([A-Za-z_][A-Za-z0-9_]*)?\$/.exec(sql.slice(i)));
      const close = sql.indexOf(tag[0], i + tag[0].length);
      i = close < 0 ? sql.length : close + tag[0].length;
      out.push({ kind: "str", text: "" });
    } else if (/[\p{L}_]/u.test(ch)) {
      const word = /^[\p{L}_][\p{L}\p{N}_$]*/u.exec(sql.slice(i, i + 200))?.[0] ?? ch;
      out.push({ kind: "word", text: word.toLowerCase() });
      i += word.length;
    } else if (/[0-9]/.test(ch)) {
      const n = /^[0-9][0-9._eE]*/.exec(sql.slice(i, i + 100))?.[0] ?? ch;
      out.push({ kind: "num", text: n });
      i += n.length;
    } else {
      if (!/\s/.test(ch)) out.push({ kind: "op", text: ch });
      i++;
    }
  }
  return out;
}

/**
 * Every name the SQL mentions (keywords too), lowercase, skipping comments, strings and dollar-quoted
 * bodies: enough to tell which of the model's tables a query uses. A quoted name ("Order Lines") is
 * unquoted. Names written as public.orders count as orders.
 * @param {string} sql
 * @returns {Set<string>}
 */
export function sqlNames(sql) {
  return new Set(sqlTokens(sql).filter((t) => t.kind === "word" || t.kind === "name").map((t) => t.text));
}

/** Words that end a table reference or a join condition, and can't be an alias. */
const CLAUSE_WORDS = new Set(
  (
    "select from where join inner left right full outer cross natural on using group order having limit offset fetch " +
    "union intersect except window returning lateral as with and or not set values into for tablesample"
  ).split(" "),
);

/**
 * @typedef {{ table: string, columns: string[] }} JoinEnd  a table's name and some of its columns, as SQL names (lowercase)
 * @typedef {{ from: JoinEnd, to: JoinEnd }} JoinLink
 *   to is the end whose columns are its table's primary key, when one is (as a foreign key refers to it)
 */

/**
 * How a query joins the tables it uses: one link for each pair of tables a JOIN's ON compares columns of
 * with =, with every column it compares between them (so ON a.x = b.x AND a.y = b.y is one link on two
 * columns), and for JOIN … USING (…). Aliases are followed, and a column with no table named is matched
 * to the one table in the query that has it. Comparisons in WHERE aren't joins here. Only `tables` are
 * linked; a link from a table to itself (a self-join) is kept.
 * @param {string} sql
 * @param {{ name: string, columns: string[], key: string[] }[]} tables the tables to look for: names, column
 *   names and primary key, lowercase
 * @returns {JoinLink[]}
 */
export function joinLinks(sql, tables) {
  const tokens = sqlTokens(sql);
  const known = new Map(tables.map((t) => [t.name.toLowerCase(), t]));
  /** A name token's text, or null. @param {SqlToken | undefined} t */
  const ident = (t) => (t && (t.kind === "name" || (t.kind === "word" && !CLAUSE_WORDS.has(t.text))) ? t.text : null);

  /** Every table reference, in order: its table and the name it goes by (its alias, or its own name). @type {{ table: string, as: string, at: number }[]} */
  const refs = [];
  /** Read a table reference at token i (after FROM, JOIN or a comma in FROM); returns where it ends. @param {number} i */
  const readRef = (i) => {
    let name = ident(tokens[i]);
    if (!name) return i;
    let j = i + 1;
    // schema.table
    while (tokens[j]?.text === "." && ident(tokens[j + 1])) {
      name = /** @type {string} */ (ident(tokens[j + 1]));
      j += 2;
    }
    if (tokens[j]?.kind === "word" && tokens[j].text === "as") j++;
    const alias = ident(tokens[j]);
    if (alias && tokens[j + 1]?.text !== ".") {
      refs.push({ table: name, as: alias, at: i });
      return j + 1;
    }
    refs.push({ table: name, as: name, at: i });
    return j;
  };
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.kind !== "word" || (t.text !== "from" && t.text !== "join")) continue;
    let j = readRef(i + 1);
    // FROM a, b, c
    if (t.text === "from") while (tokens[j]?.text === ",") j = readRef(j + 1);
  }

  /** The table a name in the query stands for: an alias, or a table's own name. @param {string} q */
  const tableOf = (q) => refs.find((r) => r.as === q)?.table ?? (known.has(q) ? q : null);
  /** The one table in the query with a column, or null if none or several have it. @param {string} col @param {string | null} [not] a table it isn't */
  const ownerOf = (col, not = null) => {
    const owners = [...new Set(refs.map((r) => r.table))].filter((n) => n !== not && known.get(n)?.columns.includes(col));
    return owners.length === 1 ? owners[0] : null;
  };

  /** @type {Map<string, { a: { as: string, table: string, columns: string[] }, b: { as: string, table: string, columns: string[] } }>} */
  const pairs = new Map();
  /** Note that column ca of a (going by alias aa) equals column cb of b, within condition number `group`. */
  const pair = (/** @type {number} */ group, /** @type {string} */ aa, /** @type {string} */ ta, /** @type {string} */ ca, /** @type {string} */ ab, /** @type {string} */ tb, /** @type {string} */ cb) => {
    if (aa === ab || !known.has(ta) || !known.has(tb)) return;
    const flip = aa > ab;
    const k = `${group}\u0001${flip ? ab : aa}\u0001${flip ? aa : ab}`;
    const p = pairs.get(k) ?? { a: { as: flip ? ab : aa, table: flip ? tb : ta, columns: [] }, b: { as: flip ? aa : ab, table: flip ? ta : tb, columns: [] } };
    p.a.columns.push(flip ? cb : ca);
    p.b.columns.push(flip ? ca : cb);
    pairs.set(k, p);
  };

  /** A column reference at token i: q.col, s.q.col or col; with where it ends. @param {number} i */
  const readColumn = (i) => {
    const parts = [];
    let j = i;
    for (;;) {
      const n = ident(tokens[j]) ?? (tokens[j]?.kind === "word" ? tokens[j].text : null);
      if (!n) break;
      parts.push(n);
      j++;
      if (tokens[j]?.text !== ".") break;
      j++;
    }
    if (!parts.length) return null;
    return { col: /** @type {string} */ (parts.at(-1)), q: parts.length > 1 ? /** @type {string} */ (parts.at(-2)) : null, end: j };
  };

  let group = 0;
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.kind !== "word") continue;
    if (t.text === "on") {
      group++;
      // The condition runs to the next clause at its own depth of parentheses.
      let depth = 0;
      for (let j = i + 1; j < tokens.length; j++) {
        const u = tokens[j];
        if (u.text === "(") depth++;
        else if (u.text === ")") {
          if (!depth) break;
          depth--;
        } else if (u.text === ";" || (!depth && u.kind === "word" && CLAUSE_WORDS.has(u.text) && !["and", "or", "not", "as"].includes(u.text))) break;
        const left = readColumn(j);
        if (!left || tokens[left.end]?.text !== "=" || tokens[left.end + 1]?.text === "=") continue;
        const right = readColumn(left.end + 1);
        if (!right) continue;
        // Not part of a longer expression, like a.x = b.y + 1.
        const after = tokens[right.end];
        if (after && after.kind === "op" && !["(", ")", ",", ";"].includes(after.text)) continue;
        // A side with no table named is the other table with that column, once the named side is known.
        let ta = left.q ? tableOf(left.q) : null;
        const tb = right.q ? tableOf(right.q) : ownerOf(right.col, ta);
        if (!left.q) ta = ownerOf(left.col, tb);
        if (ta && tb) pair(group, left.q ?? ta, ta, left.col, right.q ?? tb, tb, right.col);
        j = right.end - 1;
      }
    } else if (t.text === "using" && tokens[i + 1]?.text === "(") {
      group++;
      // JOIN b USING (x, y): b is the reference just before, and each column comes from the nearest table before b that has it.
      const mine = [...refs].reverse().find((r) => r.at < i);
      if (!mine) continue;
      const before = refs.filter((r) => r.at < mine.at).reverse();
      for (let j = i + 2; j < tokens.length && tokens[j].text !== ")"; j++) {
        const col = ident(tokens[j]);
        if (!col) continue;
        const other = before.find((r) => known.get(r.table)?.columns.includes(col));
        if (other) pair(group, other.as, other.table, col, mine.as, mine.table, col);
      }
    }
  }

  /** @type {JoinLink[]} */
  const out = [];
  const seen = new Set();
  for (const { a, b } of pairs.values()) {
    /** Do these columns make up the table's primary key? @param {{ table: string, columns: string[] }} e */
    const isKey = (e) => {
      const key = known.get(e.table)?.key ?? [];
      return key.length > 0 && key.length === e.columns.length && key.every((k) => e.columns.includes(k));
    };
    // Toward the primary key, as a foreign key points; otherwise from the table joined later to the earlier one.
    const order = (/** @type {string} */ as) => refs.findIndex((r) => r.as === as);
    const toB = isKey(b) && !isKey(a) ? true : isKey(a) && !isKey(b) ? false : order(a.as) > order(b.as);
    const [from, to] = toB ? [a, b] : [b, a];
    const link = { from: { table: from.table, columns: from.columns }, to: { table: to.table, columns: to.columns } };
    const k = JSON.stringify(link);
    if (seen.has(k)) continue;
    seen.add(k);
    out.push(link);
  }
  return out;
}

/** 1-based line and column of a character position in text. @param {string} text @param {number} pos 0-based */
export function lineAndColumn(text, pos) {
  const before = text.slice(0, pos);
  const line = before.split("\n").length;
  return { line, column: pos - before.lastIndexOf("\n") };
}
