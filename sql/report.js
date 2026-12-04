// @ts-check
import { markdownToHtml } from "./markdown.js";
import { fence, mdRow } from "./prompt.js";

/**
 * The full report of one query: question, data model, SQL, how it works, results and interpretation.
 * Written as Markdown (for Copy report) and as a self-contained HTML page (which opens in Word, and prints
 * to PDF from a browser). Pure: no Office or database calls.
 *
 * @typedef {import("./prompt.js").PromptModel} PromptModel
 * @typedef {{ title: string, header: string[], rows: string[][], total: number }} ReportResult rows as text
 * @typedef {{
 *   title: string, ranAt: Date, pgVersion: string, ms: number, question: string, description: string,
 *   model: PromptModel, sql: string, explanation: string, error: string | null, results: ReportResult[],
 *   plan: string[] | null, interpretation: string
 * }} ReportInput
 */

/** Most rows of each result in the report. */
const MAX_ROWS = 200;

/**
 * The report as Markdown.
 * @param {ReportInput} r
 */
export function buildReport(r) {
  const out = [`# ${r.title}`, ""];
  out.push(`*${r.ranAt.toLocaleString()} · PostgreSQL ${r.pgVersion || "18"} · ran in ${(r.ms / 1000).toFixed(2)} s*`, "");

  out.push("## Question", "", r.question.trim() || "*(No question was given.)*", "");
  if (r.description.trim() && r.description.trim() !== r.question.trim()) out.push("**Description:** " + r.description.trim(), "");

  out.push("## Data model", "");
  if (!r.model.tables.length) out.push("No workbook tables were used.", "");
  for (const t of r.model.tables) {
    out.push(`### \`${t.name}\``, "", `${t.where} · ${t.rows.toLocaleString()} rows`, "");
    out.push(mdRow(["Column", "Excel header", "Type", "Key / reference", "Summary"]), mdRow(Array(5).fill("---")));
    for (const c of t.columns) out.push(mdRow([`\`${c.name}\``, c.label, c.type, [c.key ? "primary key" : "", c.refs ? `→ ${c.refs}` : ""].filter(Boolean).join(", "), c.summary]));
    out.push("");
  }
  if (r.model.relationships.length) out.push("**Relationships:**", "", ...r.model.relationships.map((x) => `- ${x.replace(/:.*$/, "")}`), "");

  out.push("## SQL", "", fence(r.sql.trim(), "sql"), "");
  if (r.explanation.trim()) out.push("## How this query works", "", shiftHeadings(r.explanation.trim(), 2), "");
  if (r.plan?.length) out.push("### PostgreSQL's execution plan", "", fence(r.plan.join("\n")), "");

  out.push("## Results", "");
  if (r.error) out.push(`**The SQL stopped with an error:** ${r.error}`, "");
  if (!r.results.length && !r.error) out.push("No statement returned rows.", "");
  for (const res of r.results) {
    out.push(`### ${res.title}`, "");
    const rows = res.rows.slice(0, MAX_ROWS);
    out.push(mdRow(res.header), mdRow(res.header.map(() => "---")), ...rows.map(mdRow));
    if (res.total > rows.length) out.push("", `*The first ${rows.length} of ${res.total.toLocaleString()} rows.*`);
    out.push("");
  }

  if (r.interpretation.trim()) out.push("## Interpretation", "", shiftHeadings(r.interpretation.trim(), 2), "");
  out.push("---", "", "*Made with SQL for Excel.*", "");
  return out.join("\n");
}

/** Move Markdown headings down `by` levels (at most ######), leaving code blocks alone. @param {string} md @param {number} by */
export function shiftHeadings(md, by) {
  let inFence = "";
  return md
    .split("\n")
    .map((line) => {
      const f = line.match(/^\s*(```+|~~~+)/);
      if (f) {
        if (!inFence) inFence = f[1];
        else if (line.trim().startsWith(inFence)) inFence = "";
        return line;
      }
      if (inFence) return line;
      return line.replace(/^(\s{0,3})(#{1,6})(?=\s)/, (_, sp, h) => sp + "#".repeat(Math.min(6, h.length + by)));
    })
    .join("\n");
}

/** @param {string} s */
const escapeHtml = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/**
 * The report as a complete HTML page.
 * @param {ReportInput} r
 * @param {string} [setup] the query as an HTML comment (queryComment in model.js), so the report can be imported
 */
export function reportHtml(r, setup = "") {
  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(r.title)}</title>
${setup}
<style>
  body { max-width: 56rem; margin: 2rem auto; padding: 0 1rem; color: #1f1f1f; font: 11pt/1.5 Georgia, "Times New Roman", serif; }
  h1, h2, h3, h4, h5, h6 { font-family: "Segoe UI", Calibri, Arial, sans-serif; line-height: 1.25; }
  h1 { font-size: 20pt; margin-bottom: 0.2rem; }
  h2 { font-size: 15pt; margin-top: 2rem; padding-bottom: 0.2rem; border-bottom: 1px solid #ccc; }
  h3 { font-size: 12pt; margin-top: 1.4rem; }
  h4, h5, h6 { font-size: 11pt; }
  code { font: 9.5pt Consolas, "Courier New", monospace; background: #f3f3f3; padding: 0 0.2em; }
  pre { background: #f3f3f3; padding: 0.6rem 0.8rem; overflow-x: auto; white-space: pre-wrap; }
  pre code { padding: 0; }
  table { border-collapse: collapse; margin: 0.5rem 0 1rem; font-size: 10pt; }
  th, td { border: 1px solid #bbb; padding: 0.2rem 0.5rem; text-align: left; vertical-align: top; }
  th { background: #f3f3f3; }
  blockquote { margin-left: 0; padding-left: 0.8rem; border-left: 3px solid #ccc; color: #555; }
  hr { border: none; border-top: 1px solid #ccc; margin-top: 2rem; }
  @media print {
    body { margin: 0; max-width: none; }
    h2, h3 { break-after: avoid; }
    pre, table { break-inside: avoid; }
  }
</style>
</head>
<body>
${markdownToHtml(buildReport(r))}
</body>
</html>
`;
}
