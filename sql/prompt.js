// @ts-check

/**
 * Prompts for the user's own AI assistant. They describe the whole data model (tables, columns, types,
 * keys and relationships, a summary of each column, and a few rows if the user allows it) and the rules of
 * this PostgreSQL, so the SQL that comes back runs here without changes.
 *
 * @typedef {import("./data.js").SqlType} SqlType
 * @typedef {{ name: string, label: string, type: string, key: boolean, refs: string, summary: string }} PromptColumn
 *   type: the column's SQL type; for a table loaded from a database file, as the file declares it
 *   refs: "customers.customer_id" when the column refers to another table
 * @typedef {{ name: string, where: string, rows: number, columns: PromptColumn[], sample: string[][] | null, notes: string[] }} PromptTable
 *   sample: the first rows as text (NULL shown as NULL)
 * @typedef {{ tables: PromptTable[], relationships: string[] }} PromptModel
 */

const SAMPLE_ROWS = 5;
const MAX_LEVELS = 12;
/** The two headings the AI is asked to reply under, so its reply can be split into SQL and explanation. */
const SQL_HEADING = "1. SQL query";
const HOW_HEADING = "2. How this query works";

/**
 * The prompt for a new query.
 * @param {{ model: PromptModel, question: string, pgVersion?: string }} p
 */
export function buildPrompt({ model, question, pgVersion }) {
  return [
    'Write a PostgreSQL query for the request below. It will run in "SQL for Excel", an Excel add-in that runs PostgreSQL in the browser on tables imported from the workbook, and the results go back into Excel.',
    "",
    "## What I want to find out",
    question.trim() || "(Describe what you want to find out here.)",
    "",
    describeModel(model),
    rules(pgVersion),
    replyFormat(),
  ].join("\n");
}

/**
 * The prompt for fixing SQL that failed.
 * @param {{ model: PromptModel, sql: string, error: string, failed: string, pgVersion?: string }} p
 *   error: the message with any detail and hint; failed: the statement that failed
 */
export function buildFixPrompt({ model, sql, error, failed, pgVersion }) {
  return [
    'This SQL failed in "SQL for Excel", an Excel add-in that runs PostgreSQL in the browser. Please fix it and send back the complete corrected SQL.',
    "",
    "## The SQL",
    fence(sql.trim(), "sql"),
    "",
    "## The error",
    fence(error.trim()),
    ...(failed.trim() && failed.trim() !== sql.trim() ? ["", "It happened in this statement:", fence(failed.trim(), "sql")] : []),
    "",
    describeModel(model),
    rules(pgVersion),
    replyFormat(),
  ].join("\n");
}

/** Most rows of each result in an interpretation prompt. */
const MAX_RESULT_ROWS = 60;

/**
 * The prompt that asks the AI to interpret a run's results. It's meant for the same conversation that wrote
 * the SQL, so it doesn't repeat the data model or the SQL, only the question and the results.
 * @param {{ question: string, results: { title: string, header: string[], rows: string[][], total: number }[], error: string | null }} p
 */
export function buildInterpretPrompt({ question, results, error }) {
  const lines = [
    "Here are the results of running the SQL you wrote above. Please write a plain-English interpretation of them, focused on answering my original question:",
    "",
    `> ${question.trim().replace(/\n/g, "\n> ") || "(the question from earlier in this conversation)"}`,
    "",
    "In your interpretation:",
    "- Start with a direct answer to the question, then point to the numbers in the results that support it.",
    "- Include warnings about how the results should and shouldn't be read. For example: rows the query left out (NULLs, inner joins that drop unmatched rows), rows counted twice by joins, small groups, ties, and whether the data can show cause and effect.",
    "- Write for a business student, in Markdown, without repeating the SQL.",
    "",
  ];
  if (error) lines.push("Note: the SQL stopped with this error, so some results may be missing:", fence(error.trim()), "");
  if (!results.length) lines.push("(No statement returned rows.)", "");
  for (const r of results) {
    lines.push(`## ${r.title}`, "");
    const shown = r.rows.slice(0, MAX_RESULT_ROWS);
    lines.push(mdRow(r.header), mdRow(r.header.map(() => "---")), ...shown.map(mdRow));
    if (r.total > shown.length) lines.push("", `(The first ${shown.length} of ${r.total.toLocaleString("en-US")} rows.)`);
    lines.push("");
  }
  return lines.join("\n").trimEnd() + "\n";
}

/** A Markdown table row, with | escaped and line breaks flattened. @param {string[]} cells */
export const mdRow = (cells) => `| ${cells.map((c) => c.replace(/\|/g, "\\|").replace(/\s*\n\s*/g, " ")).join(" | ")} |`;

/** A fenced code block, with a longer fence if the text has ``` in it. @param {string} text @param {string} [lang] */
export function fence(text, lang = "") {
  const ticks = text.includes("```") ? "````" : "```";
  return `${ticks}${lang}\n${text}\n${ticks}`;
}

/** @param {PromptModel} model */
export function describeModel(model) {
  if (!model.tables.length) {
    return "## The data\nNo tables have been imported from the workbook yet. Write the query with a small VALUES list or generate_series() as stand-in data, so it runs as it is.\n";
  }
  const lines = ["## The data model", "These tables already exist in PostgreSQL, imported from the Excel workbook. Use them directly.", ""];
  for (const t of model.tables) {
    lines.push(`### \`${t.name}\`: ${t.rows.toLocaleString("en-US")} rows (from ${t.where})`);
    const key = t.columns.filter((c) => c.key).map((c) => c.name);
    lines.push(key.length ? `Primary key: (${key.join(", ")})` : "No primary key: rows may repeat.", "");
    lines.push("| Column | Type | Key / reference | Summary |", "| --- | --- | --- | --- |");
    for (const c of t.columns) {
      const name = c.label && c.label !== c.name ? `\`${c.name}\` (Excel header "${c.label}")` : `\`${c.name}\``;
      const role = [c.key ? "primary key" : "", c.refs ? `→ ${c.refs}` : ""].filter(Boolean).join(", ");
      lines.push(mdRow([name, c.type, role, c.summary]));
    }
    if (t.sample?.length) {
      const n = Math.min(SAMPLE_ROWS, t.sample.length);
      lines.push("", `First ${n} rows:`, "```", sampleText(t.columns.map((c) => c.name), t.sample.slice(0, n)), "```");
    }
    if (t.notes.length) lines.push("", ...t.notes.map((n) => `Note: ${n}`));
    lines.push("");
  }
  if (model.relationships.length) {
    lines.push("### Relationships (foreign key → primary key)");
    lines.push(...model.relationships.map((r) => `- ${r}`), "");
  } else lines.push("No relationships between the tables have been set.", "");
  return lines.join("\n");
}

/** @param {string} [pgVersion] */
function rules(pgVersion) {
  return [
    "## The SQL environment",
    `- PostgreSQL ${pgVersion ?? "18"} (PGlite), running in the browser. Built-in functions only: no extensions, no COPY, no files and no network access.`,
    "- The tables above are reloaded from Excel, so don't create, alter, drop or change them. Every name is lowercase and needs no quotes.",
    "- Prefer one read-only query, using WITH (common table expressions) for intermediate steps. If several statements are really needed, the last one must be the SELECT whose result the user wants. Every statement that returns rows is shown.",
    "- Blank cells are NULL. Dividing two integers is integer division in PostgreSQL, so cast to numeric where a fraction is wanted.",
    "",
    "## How results get back to Excel",
    "- Each result is written to a sheet with its column names as headers, so name output columns clearly with AS (snake_case).",
    "- Round money and percentages with round(x::numeric, 2), and use ORDER BY so the result reads well. Dates and timestamps become Excel dates.",
  ].join("\n");
}

function replyFormat() {
  return [
    "",
    "## What to send back",
    "Reply in exactly two parts, under these two headings, written exactly like this:",
    "",
    `### ${SQL_HEADING}`,
    "One complete ```sql code block, with short comments that explain each part for a business student. Put nothing else in this part.",
    "",
    `### ${HOW_HEADING}`,
    "In Markdown (not inside a code block), for a business student:",
    "- **How it executes:** walk through the query in the order PostgreSQL logically evaluates it: FROM and each JOIN (naming the key columns from the data model it joins on, and why), WHERE, GROUP BY, HAVING, window functions, SELECT, then ORDER BY and LIMIT. Describe what the rows look like after each step.",
    "- **Why it answers the request:** how the result satisfies what I asked for.",
    "- **Assumptions and pitfalls:** NULLs, rows multiplied or dropped by joins, ties, integer division, and any data notes above.",
    "- **The result:** what each output column means.",
  ].join("\n");
}

/** Padded columns of text, for sample rows. @param {string[]} header @param {string[][]} rows */
function sampleText(header, rows) {
  const widths = header.map((h, i) => Math.min(24, Math.max(h.length, ...rows.map((r) => (r[i] ?? "").length))));
  /** @param {string[]} cells */
  const line = (cells) => cells.map((s, i) => ((s ?? "").length > widths[i] ? s.slice(0, widths[i] - 1) + "…" : (s ?? "").padEnd(widths[i]))).join("  ").trimEnd();
  return [line(header), ...rows.map(line)].join("\n");
}

/**
 * One line about a column's converted values: range and mean for numbers, range for dates, counts for
 * booleans, values for text with few of them, and the number of NULLs.
 * @param {(string | null)[]} values @param {SqlType} type
 */
export function summarize(values, type) {
  const present = /** @type {string[]} */ (values.filter((v) => v !== null));
  const na = values.length - present.length;
  const missing = na ? `; ${na.toLocaleString("en-US")} NULL` : "";
  if (!present.length) return "all NULL";
  if (["integer", "bigint", "numeric", "double precision"].includes(type)) {
    const nums = present.map(Number);
    let min = Infinity;
    let max = -Infinity;
    let sum = 0;
    for (const n of nums) {
      if (n < min) min = n;
      if (n > max) max = n;
      sum += n;
    }
    const distinct = new Set(nums).size;
    const few = distinct <= 6 ? `; ${distinct} distinct values` : distinct === nums.length ? "; all different" : "";
    return `min ${fmt(min)}, mean ${fmt(sum / nums.length)}, max ${fmt(max)}${few}${missing}`;
  }
  if (type === "date" || type === "timestamp" || type === "time") {
    const sorted = [...present].sort();
    return `${sorted[0]} to ${sorted[sorted.length - 1]}${missing}`;
  }
  if (type === "boolean") {
    const t = present.filter((v) => v === "true").length;
    return `${t} true, ${present.length - t} false${missing}`;
  }
  /** @type {Map<string, number>} */
  const counts = new Map();
  for (const v of present) counts.set(v, (counts.get(v) ?? 0) + 1);
  if (counts.size <= MAX_LEVELS) {
    const levels = [...counts].sort((a, b) => b[1] - a[1]).map(([k, n]) => `"${k.length > 40 ? k.slice(0, 39) + "…" : k}" (${n})`);
    return `${counts.size} values: ${levels.join(", ")}${missing}`;
  }
  const unique = counts.size === present.length ? ", all different" : "";
  return `${counts.size.toLocaleString("en-US")} distinct values${unique}${missing}`;
}

/** Numbers to at most 6 significant digits, without exponent noise. @param {number} n */
export function fmt(n) {
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  return String(Number(n.toPrecision(6)));
}

/**
 * Split an AI reply into its SQL and its explanation, at the "How this query works" heading the prompt
 * asks for. The SQL is taken only from the part before that heading, so SQL snippets in the explanation
 * stay there. Without the heading, the explanation is "" and the SQL is extracted from the whole reply.
 * @param {string} text
 */
export function splitReply(text) {
  const heading = /^[ \t]{0,3}#{1,6}[ \t]*(?:\*\*)?(?:\d+[.)][ \t]*)?(?:\*\*)?How (?:this|the) query works\b.*$/im.exec(text);
  if (!heading) return { sql: extractSQL(text), explanation: "" };
  let explanation = text.slice(heading.index + heading[0].length).trim();
  // An explanation sent as one ```markdown block: use what's inside it.
  const wrapped = /^```[ \t]*(?:markdown|md)?[ \t]*\n([\s\S]*?)\n```\s*$/i.exec(explanation);
  if (wrapped) explanation = wrapped[1].trim();
  const before = text.slice(0, heading.index);
  return { sql: before.includes("```") ? extractSQL(before) : "", explanation };
}

/**
 * Take the SQL out of an AI reply: the ```sql blocks if there are any, otherwise all fenced blocks,
 * otherwise everything.
 * @param {string} text
 */
export function extractSQL(text) {
  const blocks = [...text.matchAll(/```[ \t]*([A-Za-z]*)[^\n]*\n([\s\S]*?)```/g)];
  if (!blocks.length) return text;
  const sql = blocks.filter((m) => /^(sql|postgres|postgresql|pgsql|psql|plpgsql)$/i.test(m[1]));
  return (sql.length ? sql : blocks).map((m) => m[2].trimEnd()).join("\n\n") + "\n";
}
