// @ts-check
import van from "van";
import { applyPick, buildSql, clickText, emptyBuild, newHistory, readBuild, readsAs, redoBuild, remember, undoBuild } from "./builder.js";
import { lineAndColumn, resultToGrid, safeFileName, sheetName, tableSheetName } from "./data.js";
import { loadMadeSheets, writeGrid, writeTableGrid, writeToSheet } from "./excel.js";
import { canStop, explain, runSQL, startDB, stopDB } from "./db.js";
import { EXAMPLES } from "./examples.js";
import { htmlByName, looksLikeHtml, safeHtml } from "./html.js";
import { markdownToHtml } from "./markdown.js";
import { parseQuery, queryComment, serializeQuery } from "./model.js";
import { ModelPicker, ModelTab, QueryModel, dataStatusText, discover, ensureData, forgetData, getModel, loadModel, modelLinks, modelVersion, tableColumns, pgVersion, promptModel, reloadData, showModel } from "./modelview.js";
import { askWhere } from "./wheredialog.js";
import { popOut } from "./popout.js";
import { buildFixPrompt, buildInterpretPrompt, buildPrompt, extractSQL, splitReply } from "./prompt.js";
import { buildReport, reportHtml } from "./report.js";
import { busy, BusyBar, chooseIn, confirmIn, downloadFile, manualCopy, message, off, offerText, pickFile, plural, promptIn, show, work } from "./ui.js";

/**
 * SQL for Excel: run SQL on the workbook's tables and put the results back in Excel.
 *
 * The idea is that the user's own AI assistant writes the SQL. The first tab is the workbook's data model:
 * its tables, their columns' types, keys and relationships (modelview.js). Each other tab is a query. The
 * app builds a prompt that describes the whole data model, runs the SQL that comes back in PostgreSQL
 * (PGlite, see db.js), and writes the results to sheets. All tabs share one database, so data imported
 * for one query is reused by the next.
 *
 * Each tab has its own view, kept while the panel is open. Any tab can be moved into a window of its own
 * (popout.js), so the data model or another query can stay in sight while you work.
 *
 * How it talks to Excel: every Office call goes through `jolt.run`, in excel.js.
 */

const { main, header, h1, h2, h3, p, button, label, input, textarea, select, option, div, span, small, pre, table, tr, td, th, details, summary, ul, li } = van.tags;

/** Most rows shown in a result's preview. */
const PREVIEW_ROWS = 50;

/**
 * @typedef {import("./db.js").RunResult} RunResult
 * @typedef {import("./db.js").StatementResult} StatementResult
 * @typedef {import("./popout.js").Popped} Popped
 * @typedef {import("./builder.js").Build} Build
 * @typedef {import("./builder.js").BuildHistory} BuildHistory
 * @typedef {RunResult & { sql: string, ranAt: Date }} Result
 * @typedef {{ sql: string, plan: string[], analyzed: boolean }} Plan
 * @typedef {{ id: string, name: string, description: string, question: string, includeSample: boolean, sql: string, explanation: string, interpretation: string, outputSheet: string, layout?: import("./modelview.js").QueryLayout, mode?: "ai" | "hand", html?: Record<string, boolean> }} Query
 *   One query tab: everything the user has set up for it. Saved in the workbook. layout: where the user put the
 *   tables in its diagram of the tables it uses. mode: whether the SQL is written with an AI's help (the default)
 *   or by hand, built by clicking the data model's diagram. html: result columns the user chose to show as HTML
 *   (true) or as text (false), by name; others follow their names (see htmlByName).
 * @template T @typedef {{ val: T }} State
 * @typedef {{
 *   q: Query, description: State<string>, question: State<string>, explanation: State<string>, interpretation: State<string>,
 *   includeSample: State<boolean>, outputSheet: State<string>, sqlText: State<string>, promptText: State<string>, result: State<Result | null>,
 *   plan: State<Plan | null>, running: State<boolean>, editingExplanation: State<boolean>, editingInterpretation: State<boolean>,
 *   mode: State<"ai" | "hand">, html: State<Record<string, boolean>>, clause: State<"select" | "where" | "orderby">, build: Build, buildHistory: BuildHistory, buildVersion: State<number>,
 *   editor: HTMLTextAreaElement, element: HTMLElement
 * }} QueryTab
 *   A query tab's view and its states. The results, prompt and plan are for this session only.
 */

/** The id of the Data model tab, which is always first. */
const MODEL = "model";

const queries = van.state(/** @type {Query[]} */ ([]));
/** The tab shown in the task pane: MODEL or a query's id. */
const activeTab = van.state(MODEL);
/** Each query tab's view, by id. */
const views = new Map(/** @type {[string, QueryTab][]} */ ([]));
/** Tabs in windows of their own, by id. */
const popped = van.state(/** @type {Record<string, Popped>} */ ({}));
/** Where each tab's view sits in the task pane, by id. */
const slots = new Map(/** @type {[string, HTMLElement][]} */ ([]));
/** The Data model tab's view. */
let modelView = /** @type {HTMLElement | null} */ (null);
/** The task pane's area that holds the tabs' views. */
let tabBody = /** @type {HTMLElement | null} */ (null);

const dbStatus = van.state(/** @type {{ state: "starting" | "ready" | "failed" | "stopped", text: string }} */ ({ state: "starting", text: "" }));

// ---- The database ----------------------------------------------------------------------------------------

async function bootDB() {
  dbStatus.val = { state: "starting", text: "Starting PostgreSQL… The first time, this downloads about 5 MB." };
  try {
    const version = await startDB();
    dbStatus.val = { state: "ready", text: `PostgreSQL ${version} is ready.` };
  } catch (e) {
    dbStatus.val = { state: "failed", text: `PostgreSQL didn't start: ${message(e)}` };
  }
}

function stop() {
  if (!stopDB()) return jolt.notify("This panel runs PostgreSQL without a worker, so a query can't be stopped. Close and reopen the app instead.", "info");
  forgetData();
  dbStatus.val = { state: "stopped", text: "Stopped. PostgreSQL starts again, and the data is imported again, when it's next needed." };
  void startDB().then(
    (v) => (dbStatus.val = { state: "ready", text: `PostgreSQL ${v} is ready. The data will be imported again when it's needed.` }),
    (e) => (dbStatus.val = { state: "failed", text: `PostgreSQL didn't start: ${message(e)}` }),
  );
}

// ---- Prompts ---------------------------------------------------------------------------------------------

/** The question for the AI: what's in "Ask your AI", or the description when that's empty. @param {QueryTab} t */
const askedQuestion = (t) => t.question.val.trim() || t.description.val.trim();

/** The document a tab is shown in: the task pane's, or its own window's. @param {QueryTab} t */
const docOf = (t) => t.element.ownerDocument;

/** @param {QueryTab} t */
async function copyPrompt(t) {
  await work("Reading the data…", async () => {
    await ensureData();
    const text = buildPrompt({ model: promptModel(t.includeSample.val), question: askedQuestion(t), pgVersion: pgVersion.val });
    t.promptText.val = text;
    await offerText(text, "Prompt copied. Paste it into your AI assistant, then paste its reply into the SQL box below.", docOf(t));
  });
}

/** The error of a run as text for the user and the AI: the message, where it is, and PostgreSQL's detail and hint. @param {Result} r */
function errorText(r) {
  const e = r.error;
  if (!e) return "";
  const where = e.at !== undefined ? lineAndColumn(r.sql, e.at) : null;
  return [e.message + (where ? ` (line ${where.line}, column ${where.column})` : ""), e.detail ? `Detail: ${e.detail}` : "", e.hint ? `Hint: ${e.hint}` : ""].filter(Boolean).join("\n");
}

/** @param {QueryTab} t */
async function copyFixPrompt(t) {
  const r = t.result.val;
  if (!r?.error) return;
  await work("Reading the data…", async () => {
    await ensureData();
    const text = buildFixPrompt({ model: promptModel(t.includeSample.val), sql: r.sql, error: errorText(r), failed: r.error?.sql ?? "", pgVersion: pgVersion.val });
    t.promptText.val = text;
    await offerText(text, "Copied. Paste it into your AI assistant, then paste the corrected SQL it sends back.", docOf(t));
  });
}

/** Results with rows, as text, for the interpretation prompt and the report. @param {Result} r */
function textResults(r) {
  const rows = r.statements.filter((s) => s.fields.length);
  return rows.map((s, i) => ({
    title: resultTitle(i, rows.length),
    header: s.fields.map((f) => f.name),
    rows: s.rows.map((row) => row.map((v) => (v === null ? "NULL" : show(v)))),
    total: s.rows.length,
  }));
}

/** @param {QueryTab} t */
async function copyInterpretPrompt(t) {
  const r = t.result.val;
  if (!r) return;
  const text = buildInterpretPrompt({ question: askedQuestion(t), results: textResults(r), error: r.error ? errorText(r) : null });
  await offerText(text, "Copied. Paste it into the same AI conversation that wrote the SQL, then paste its answer below.", docOf(t));
}

// ---- Running SQL -----------------------------------------------------------------------------------------

/** @param {QueryTab} t */
async function run(t) {
  const sql = extractSQL(t.editor.value);
  if (!sql.trim()) return jolt.notify("Paste or type some SQL first.", "info");
  if (sql !== t.editor.value) setSQL(t, sql);
  await work("Reading the data…", async () => {
    await ensureData();
    busy.val = "Running…";
    t.running.val = true;
    /** @type {Result} */
    let result;
    try {
      result = { ...(await runSQL(sql)), sql, ranAt: new Date() };
      t.result.val = result;
    } finally {
      t.running.val = false;
    }
    const target = t.outputSheet.val.trim();
    const withRows = result.statements.filter((s) => s.fields.length);
    const grids = withRows.map((s, i) => resultToGrid({ title: resultTitle(i, withRows.length), fields: s.fields, rows: s.rows }));
    if (target && grids.length) {
      busy.val = "Writing to Excel…";
      await writeToSheet(target, grids);
      jolt.notify(`Wrote ${plural(grids.length, "result")} to the sheet ${sheetName(target)}.`, "success");
    }
  });
}

/** @param {QueryTab} t */
async function showPlan(t) {
  const sql = extractSQL(t.editor.value);
  if (!sql.trim()) return jolt.notify("Paste or type some SQL first.", "info");
  await work("Reading the data…", async () => {
    await ensureData();
    busy.val = "Asking PostgreSQL for its plan…";
    t.running.val = true;
    try {
      t.plan.val = await explain(sql);
    } catch (e) {
      throw new Error(`PostgreSQL couldn't plan the query: ${message(e)}`);
    } finally {
      t.running.val = false;
    }
  });
}

/** @param {QueryTab} t @param {string} sql */
function setSQL(t, sql) {
  t.editor.value = sql;
  t.sqlText.val = sql;
  void save();
}

/** @param {QueryTab} t @param {number} i */
async function loadExample(t, i) {
  const ex = EXAMPLES[i];
  if (!ex) return;
  if (t.editor.value.trim() && !(await confirmIn(docOf(t), "Replace the SQL in the box with this example?", { title: ex.title, ok: "Replace" }))) return;
  setSQL(t, ex.sql(promptModel(false)));
  t.explanation.val = "";
  t.plan.val = null;
}

/** "Result", or "Result 2 of 3". @param {number} i @param {number} n */
const resultTitle = (i, n) => (n > 1 ? `Result ${i + 1} of ${n}` : "Result");

/** @param {QueryTab} t @param {StatementResult} s @param {string} title @param {"sheet" | "selection" | "table"} where */
async function writeResult(t, s, title, where) {
  if (where === "table") {
    // One name for the new sheet and its Table, suggested from the query's name as it would be made valid.
    const name = await promptIn(docOf(t), "Name the new sheet and its Excel Table: the same name is used for both. Characters a Table name can't have, such as spaces, become _.", tableSheetName(t.q.name, []), {
      title: "Save as Excel Table",
      ok: "Save",
    });
    if (name === null || name === undefined) return;
    await work("Writing to Excel…", async () => {
      const used = await writeTableGrid(resultToGrid({ title: undefined, fields: s.fields, rows: s.rows }), name);
      jolt.notify(`Wrote ${plural(s.rows.length, "row")} to the new sheet ${used}, as the Excel Table ${used}.`, "success");
    });
    return;
  }
  await work("Writing to Excel…", async () => {
    const grid = resultToGrid({ title: `${t.q.name}: ${title}`, fields: s.fields, rows: s.rows });
    await writeGrid(grid, where, t.q.name);
    jolt.notify(where === "selection" ? `Wrote ${plural(s.rows.length, "row")} at the selected cell.` : `Wrote ${plural(s.rows.length, "row")} to a new sheet.`, "success");
  });
}

// ---- Report ----------------------------------------------------------------------------------------------

/** Everything the report needs, from a tab and its last run. @param {QueryTab} t */
function reportInput(t) {
  const r = /** @type {Result} */ (t.result.val);
  return {
    title: t.q.name,
    ranAt: r.ranAt,
    pgVersion: pgVersion.val,
    ms: r.ms,
    question: askedQuestion(t),
    description: t.description.val,
    model: promptModel(false),
    sql: r.sql,
    explanation: t.explanation.val,
    error: r.error ? errorText(r) : null,
    results: textResults(r),
    plan: t.plan.val?.plan ?? null,
    interpretation: t.interpretation.val,
  };
}

/** @param {QueryTab} t */
async function copyReport(t) {
  if (!t.result.val) return;
  await offerText(buildReport(reportInput(t)), "Copied the report. Paste it into a document or a Markdown editor.", docOf(t));
}

/** Download the report as a web page, which opens in Word and prints to PDF. @param {QueryTab} t */
function downloadReport(t) {
  if (!t.result.val) return;
  // The query goes in too, as a comment, so importing the report rebuilds the query.
  const html = reportHtml(reportInput(t), queryComment(queryJSON(t).json));
  downloadFile(`${safeFileName(t.q.name)} report.html`, html, "text/html", "Copy report", docOf(t));
}

// ---- Tabs ------------------------------------------------------------------------------------------------

/** "Query 1", "Query 2"… whichever isn't taken. */
function nextName() {
  const taken = new Set(queries.val.map((q) => q.name.toLowerCase()));
  for (let i = 1; ; i++) if (!taken.has(`query ${i}`)) return `Query ${i}`;
}

/** @returns {Query} */
const blankQuery = (name = nextName()) => ({ id: crypto.randomUUID(), name, description: "", question: "", includeSample: true, sql: "", explanation: "", interpretation: "", outputSheet: "", mode: "ai" });

/** Make a query tab's view and its place in the task pane. @param {Query} q */
function createView(q) {
  /** @type {QueryTab} */
  const t = /** @type {any} */ ({
    q,
    description: van.state(q.description ?? ""),
    question: van.state(q.question ?? ""),
    explanation: van.state(q.explanation ?? ""),
    interpretation: van.state(q.interpretation ?? ""),
    includeSample: van.state(q.includeSample !== false),
    outputSheet: van.state(q.outputSheet ?? ""),
    sqlText: van.state(q.sql ?? ""),
    mode: van.state(q.mode === "hand" ? "hand" : "ai"),
    html: van.state(q.html ?? {}),
    clause: van.state("select"),
    build: emptyBuild(),
    buildHistory: newHistory(),
    buildVersion: van.state(0),
    promptText: van.state(""),
    result: van.state(null),
    plan: van.state(null),
    running: van.state(false),
    editingExplanation: van.state(false),
    editingInterpretation: van.state(false),
  });
  t.element = QueryView(t);
  views.set(q.id, t);
  addSlot(q.id, t.element);
  return t;
}

/** The place in the task pane where a tab's view sits, or says it's in a window of its own. @param {string} id @param {HTMLElement} element */
function addSlot(id, element) {
  const slot = div({ class: "tab-slot", hidden: () => activeTab.val !== id }, () => (popped.val[id] ? PoppedNote(id) : span()), element);
  slots.set(id, slot);
  tabBody?.append(slot);
}

/** Shown in the task pane for a tab that's in a window of its own. @param {string} id */
const PoppedNote = (id) =>
  div(
    { class: "panel popped-note" },
    p(`${tabName(id)} is open in its own window.`),
    div({ class: "toolbar" }, button({ class: "primary", onclick: () => popped.val[id]?.focus() }, "Show the window"), button({ onclick: () => popped.val[id]?.close() }, "Put it back here")),
  );

/** @param {string} id */
const tabName = (id) => (id === MODEL ? "The data model" : (queries.val.find((q) => q.id === id)?.name ?? "This query"));

/** @param {string} id MODEL or a query id */
async function switchTab(id) {
  if (popped.val[id]) {
    popped.val[id].focus();
    return;
  }
  if (id === activeTab.val || busy.val) return;
  activeTab.val = id;
  if (id === MODEL) showModel();
  await save();
}

/** Add a query tab and show it. @param {Query} q */
async function openTab(q) {
  queries.val = [...queries.val, q];
  createView(q);
  activeTab.val = q.id;
  await save();
}

/** @param {string} id */
async function closeTab(id) {
  const q = queries.val.find((x) => x.id === id);
  if (!q || busy.val) return;
  const ok = await jolt.confirm(`Close "${q.name}"? Its description, question, SQL and explanation will be removed from this workbook. To keep a copy, click Cancel and download it first.`, {
    title: "Close query",
    ok: "Close",
  });
  if (!ok) return;
  popped.val[id]?.close();
  const i = queries.val.findIndex((x) => x.id === id);
  queries.val = queries.val.filter((x) => x.id !== id);
  views.delete(id);
  slots.get(id)?.remove();
  slots.delete(id);
  if (!queries.val.length) await openTab(blankQuery("Query 1"));
  if (activeTab.val === id) activeTab.val = paneTab(queries.val[Math.min(i, queries.val.length - 1)].id);
  await save();
}

/** `id` if it's in the task pane, otherwise the first tab that is (or the model tab). @param {string} id */
function paneTab(id) {
  if (!popped.val[id]) return id;
  return [MODEL, ...queries.val.map((q) => q.id)].find((x) => !popped.val[x]) ?? MODEL;
}

/** @param {string} id @param {Document} [doc] the document of what was clicked, which may be a popped-out window's */
async function renameTab(id, doc = document) {
  const q = queries.val.find((x) => x.id === id);
  if (!q) return;
  const name = (await promptIn(doc, "Name this query.", q.name, { title: "Rename query", ok: "Rename" }))?.trim();
  if (!name || name === q.name) return;
  // The record is shared with its view, so it's changed in place.
  q.name = name.slice(0, 60);
  queries.val = [...queries.val];
  popped.val[id]?.setTitle(q.name);
  await save();
}

/** Move a tab into a window of its own. The task pane shows another tab meanwhile. @param {string} id */
async function popOutTab(id) {
  if (popped.val[id]) return popped.val[id].focus();
  const element = id === MODEL ? modelView : views.get(id)?.element;
  if (!element) return;
  const handle = await popOut({
    element,
    title: id === MODEL ? "Data model" : tabName(id),
    name: id,
    onClose: () => dock(id, element),
  });
  popped.val = { ...popped.val, [id]: handle };
  if (activeTab.val === id) activeTab.val = paneTab(id);
  if (id === MODEL) showModel(true);
}

/** Put a tab back in the task pane, after its window closed. @param {string} id @param {HTMLElement} element */
function dock(id, element) {
  const { [id]: _, ...rest } = popped.val;
  popped.val = rest;
  // A tab closed while it was out has no slot any more.
  const slot = slots.get(id);
  if (slot) slot.append(element);
  if (id === MODEL) showModel(true);
}

/** A query tab as a query file. @param {QueryTab} t */
function queryJSON(t) {
  capture(t);
  return { json: serializeQuery(t.q), file: `${safeFileName(t.q.name)}.sql-query.json` };
}

/** Open a query file in a new tab. @param {string} text */
async function importText(text) {
  await work("Importing…", async () => {
    const saved = parseQuery(text);
    const taken = new Set(queries.val.map((q) => q.name.toLowerCase()));
    let name = saved.name;
    for (let i = 2; taken.has(name.toLowerCase()); i++) name = `${saved.name} (${i})`;
    await openTab({ ...blankQuery(name), ...saved, name });
    jolt.notify(`Opened "${name}" in a new tab.`, "success");
  });
}

/** @param {Document} doc */
async function importFile(doc) {
  const text = await pickFile(".json,.html,.htm,application/json,text/html,text/plain", doc);
  if (text) await importText(text);
}

/** @param {Document} [doc] the document of what was clicked */
async function importPasted(doc = document) {
  const text = await promptIn(doc, "Paste the query JSON (from Copy as JSON or a downloaded file), or a whole HTML report.", "", { title: "Import query", ok: "Import" });
  if (text?.trim()) await importText(text);
}

// ---- Saving ----------------------------------------------------------------------------------------------

/** Copy a query tab's states into its record. @param {QueryTab} t */
function capture(t) {
  const q = t.q;
  q.description = t.description.val;
  q.question = t.question.val;
  q.includeSample = t.includeSample.val;
  q.explanation = t.explanation.val;
  q.interpretation = t.interpretation.val;
  q.outputSheet = t.outputSheet.val;
  q.mode = t.mode.val;
  q.html = t.html.val;
  q.sql = t.editor.value;
}

/** Save every query tab in the workbook. */
async function save() {
  for (const t of views.values()) capture(t);
  await jolt.storage.set("queries", { tabs: queries.val, active: activeTab.val });
}

// ---- A query tab -----------------------------------------------------------------------------------------

/**
 * A box for Markdown from the AI: a text box while it's empty or being edited, otherwise the formatted text.
 * @param {{ text: State<string>, editing: State<boolean>, title: string, placeholder: string, extract: (pasted: string) => string }} o
 *   extract picks the part of a pasted reply to keep
 */
const MarkdownBox = ({ text, editing, title, placeholder, extract }) => {
  const showBox = van.derive(() => editing.val || !text.val.trim());
  const box = textarea({
    class: "markdown-text",
    rows: 6,
    hidden: () => !showBox.val,
    placeholder,
    value: text,
    onfocus: () => (editing.val = true),
    onblur: () => (editing.val = false),
    onpaste: (/** @type {ClipboardEvent} */ e) => {
      e.preventDefault();
      box.setRangeText(extract(e.clipboardData?.getData("text") ?? ""), box.selectionStart, box.selectionEnd, "end");
      text.val = box.value;
      editing.val = false;
      void save();
    },
    oninput: () => {
      text.val = box.value;
      void save();
    },
  });
  const edit = () => {
    editing.val = true;
    setTimeout(() => box.focus());
  };
  return div(
    { class: "markdown-box" },
    div({ class: "markdown-head" }, h3(title), () => (showBox.val ? span() : button({ class: "link", onclick: edit, title: "Edit the Markdown" }, "Edit"))),
    box,
    div({ class: "markdown", hidden: showBox, innerHTML: () => markdownToHtml(text.val), ondblclick: edit }),
  );
};

/** A text box bound to a state, saved as it's typed. @param {State<string>} state @param {Record<string, any>} props */
const boundText = (state, props) =>
  textarea({
    ...props,
    value: state,
    oninput: (/** @type {Event} */ e) => {
      state.val = /** @type {HTMLTextAreaElement} */ (e.target).value;
      void save();
    },
  });

/** The data the query runs on, with a way to reload it. */
const DataLine = () =>
  div(
    { class: "data-line" },
    small(
      { class: "muted" },
      () => `${modelVersion.val >= 0 && getModel().tables.length ? `Uses the data model (${plural(getModel().tables.filter((t) => !t.missing).length, "table")}). ` : "The data model has no tables yet. "}${dataStatusText()}`,
    ),
    button({ class: "link", onclick: reloadData, disabled: off, title: "Read every table from the workbook again, so edits are included" }, "Reload data"),
    button({ class: "link", onclick: () => switchTab(MODEL), disabled: off }, "Data model"),
  );

/** @param {QueryTab} t */
const PromptPanel = (t) =>
  details(
    { class: "panel", open: true },
    summary(h2("1. Ask your AI")),
    p({ class: "muted" }, "Describe what you want to find out. The prompt tells your AI assistant about every table in the data model, how they relate, and how this PostgreSQL works."),
    boundText(t.question, {
      class: "question",
      rows: 3,
      placeholder: () =>
        t.description.val.trim() ? `Leave blank to ask the description: ${t.description.val.trim()}` : "For example: Which 10 customers spent the most, and how many orders did each place?",
    }),
    div(
      { class: "toolbar" },
      button({ class: "primary", onclick: () => copyPrompt(t), disabled: off }, "Copy prompt"),
      label(
        input({
          type: "checkbox",
          checked: t.includeSample,
          onchange: (/** @type {Event} */ e) => {
            t.includeSample.val = /** @type {HTMLInputElement} */ (e.target).checked;
            void save();
          },
        }),
        " Include 5 sample rows of each table",
      ),
    ),
    () => (t.promptText.val ? details({ class: "prompt-preview" }, summary(small("Show the prompt")), textarea({ class: "prompt-text", readonly: true, rows: 10, value: t.promptText.val })) : span()),
  );

/** PostgreSQL's own plan for the query, to compare with the AI's explanation. @param {QueryTab} t */
const PlanBox = (t) => () => {
  const pl = t.plan.val;
  if (!pl) return div();
  return div(
    { class: "plan" },
    div({ class: "markdown-head" }, h3("PostgreSQL's execution plan"), button({ class: "link", onclick: () => (t.plan.val = null) }, "Hide")),
    p(
      { class: "muted" },
      pl.analyzed
        ? "How PostgreSQL actually ran the last statement (EXPLAIN ANALYZE): read it from the most indented line up. Each line is a step, with the rows it produced. PostgreSQL may do the steps in a different order than the SQL is written, but the result is the same."
        : "How PostgreSQL would run the last statement (EXPLAIN). It changes data, so it wasn't run to measure it.",
    ),
    pre({ class: "console" }, pl.plan.join("\n")),
  );
};

/** @param {QueryTab} t */
const SqlPanel = (t) => {
  const editor = textarea({
    class: "code",
    rows: 14,
    spellcheck: false,
    placeholder: () =>
      t.mode.val === "hand"
        ? "Click the diagram above to build a query, or type SQL, then click Run (or press Ctrl+Enter)."
        : "Paste the AI's whole reply, or type SQL, then click Run (or press Ctrl+Enter).",
    onkeydown: (/** @type {KeyboardEvent} */ e) => {
      if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
        e.preventDefault();
        void run(t);
      } else if (e.key === "Tab" && !e.shiftKey) {
        e.preventDefault();
        editor.setRangeText("  ", editor.selectionStart, editor.selectionEnd, "end");
      }
    },
    onpaste: (/** @type {ClipboardEvent} */ e) => {
      // A whole AI reply pasted in: keep just the SQL, and put its explanation in the box below.
      const text = e.clipboardData?.getData("text") ?? "";
      const reply = splitReply(text);
      if (!text.includes("```") && !reply.explanation) return;
      e.preventDefault();
      editor.setRangeText(reply.sql, editor.selectionStart, editor.selectionEnd, "end");
      t.plan.val = null;
      if (reply.explanation) {
        t.explanation.val = reply.explanation;
        t.editingExplanation.val = false;
        jolt.notify("Put the SQL in the box, and the AI's explanation below it.", "success");
      }
      t.sqlText.val = editor.value;
      void save();
    },
    oninput: () => {
      t.sqlText.val = editor.value;
      void save();
    },
  });
  editor.value = t.q.sql ?? "";
  t.editor = editor;
  return details(
    { class: "panel", open: true },
    summary(h2("2. Run SQL")),
    editor,
    div(
      { class: "toolbar" },
      button({ class: "primary", onclick: () => run(t), disabled: off }, "Run"),
      () => (t.running.val && canStop() ? button({ class: "danger", onclick: stop, title: "End the query by restarting PostgreSQL. The data is imported again." }, "Stop") : span()),
      select(
        {
          disabled: off,
          onchange: (/** @type {Event} */ e) => {
            const el = /** @type {HTMLSelectElement} */ (e.target);
            void loadExample(t, Number(el.value));
            el.value = "";
          },
        },
        option({ value: "" }, "Examples…"),
        ...EXAMPLES.map((ex, i) => option({ value: String(i) }, ex.title)),
      ),
      button({ class: "link", onclick: () => showPlan(t), disabled: off, title: "Show how PostgreSQL runs the query, to compare with the explanation" }, "Show execution plan"),
    ),
    // The AI's explanation of its SQL, only for a query written with an AI's help.
    div(
      { hidden: () => t.mode.val !== "ai" },
      MarkdownBox({
        text: t.explanation,
        editing: t.editingExplanation,
        title: "How this query works",
        placeholder: `Paste the AI's "How this query works" part here. It's written in Markdown and is shown formatted once you paste it or click away.`,
        // Pasted the whole reply: keep only the explanation part.
        extract: (text) => splitReply(text).explanation || text,
      }),
    ),
    PlanBox(t),
  );
};

/**
 * A result with rows: a preview, and buttons to write it to Excel. A column that holds HTML (or is named
 * …_html) has a toggle in its header to show the HTML drawn, made safe (see html.js), instead of as text.
 * @param {QueryTab} t @param {StatementResult} s @param {number} i @param {number} n
 */
const ResultCard = (t, s, i, n) => {
  const title = resultTitle(i, n);
  const rows = s.rows.slice(0, PREVIEW_ROWS);
  const offer = s.fields.map((f, c) => htmlByName(f.name) || looksLikeHtml(rows.map((r) => r[c])));
  /** Is the column shown as HTML: as the user chose, or else by its name? @param {string} name */
  const asHtml = (name) => t.html.val[name] ?? htmlByName(name);
  /** @param {string} name */
  const toggle = (name) =>
    input({
      type: "checkbox",
      class: "html-toggle",
      title: "Render HTML",
      "aria-label": `Render ${name} as HTML`,
      checked: () => asHtml(name),
      onchange: (/** @type {Event} */ e) => {
        t.html.val = { ...t.html.val, [name]: /** @type {HTMLInputElement} */ (e.target).checked };
        void save();
      },
    });
  /** @param {unknown} v @param {number} c */
  const cell = (v, c) =>
    typeof v === "string" && offer[c] && asHtml(s.fields[c].name)
      ? td({ class: "html" }, div({ class: "html-cell" }, safeHtml(v, document)))
      : td({ class: v === null ? "null" : typeof v === "number" ? "num" : "" }, show(v));
  return li(
    { class: "output" },
    div({ class: "output-head" }, span({ class: "output-name" }, title), small({ class: "muted" }, ` · ${plural(s.rows.length, "row")} · ${(s.ms / 1000).toFixed(2)} s`)),
    n > 1 ? small({ class: "muted statement" }, firstLine(s.sql)) : null,
    div(
      { class: "preview" },
      // Drawn again when a column is switched between HTML and text.
      () =>
        table(
          tr(...s.fields.map((f, c) => th(f.name, offer[c] ? toggle(f.name) : null))),
          ...rows.map((r) => tr(...r.map(cell))),
        ),
      s.rows.length > rows.length ? small({ class: "muted" }, `…${(s.rows.length - rows.length).toLocaleString()} more rows`) : null,
      !s.rows.length ? small({ class: "muted" }, "No rows matched.") : null,
    ),
    div(
      { class: "toolbar" },
      button({ onclick: () => writeResult(t, s, title, "sheet"), disabled: off }, "New sheet"),
      button({ onclick: () => writeResult(t, s, title, "table"), disabled: off, title: "A new sheet, as an Excel Table you can sort and filter" }, "As Excel Table"),
      button({ onclick: () => writeResult(t, s, title, "selection"), disabled: off, title: "Overwrites the cells there" }, "At selected cell"),
    ),
  );
};

/** @param {string} sql */
const firstLine = (sql) => {
  const line = sql.split("\n").find((l) => l.trim() && !l.trim().startsWith("--")) ?? sql;
  return line.length > 80 ? line.slice(0, 79) + "…" : line;
};

/** @param {QueryTab} t */
const Results = (t) => () => {
  const r = t.result.val;
  if (!r) return div();
  const withRows = r.statements.filter((s) => s.fields.length);
  const changes = r.statements.filter((s) => !s.fields.length);
  const notices = r.statements.flatMap((s) => s.notices);
  return details(
    { class: "panel results", open: true },
    summary(h2("3. Results"), small({ class: "muted" }, ` · ${(r.ms / 1000).toFixed(2)} s`)),
    r.error
      ? div(
          { class: "error-box" },
          p(span({ class: "error-label" }, "Error: "), errorText(r)),
          r.statements.length ? small({ class: "muted" }, `The ${plural(r.statements.length, "statement")} before it ran.`) : null,
          button({ class: "primary", onclick: () => copyFixPrompt(t), disabled: off }, "Copy a prompt to fix it"),
        )
      : null,
    notices.length ? pre({ class: "console" }, notices.map((n) => `NOTICE: ${n}`).join("\n")) : null,
    changes.length ? ul({ class: "changes" }, ...changes.map((s) => li(small(`${s.command || "Done"}${s.affectedRows ? `: ${plural(s.affectedRows, "row")} affected` : ""} · ${firstLine(s.sql)}`)))) : null,
    withRows.length ? ul({ class: "outputs" }, ...withRows.map((s, i) => ResultCard(t, s, i, withRows.length))) : !r.error ? p({ class: "muted" }, "No statement returned rows.") : null,
    div(
      { class: "toolbar auto-sheet" },
      label(
        { title: "After each run, write the results to this sheet, replacing the last run's" },
        input({
          type: "checkbox",
          checked: () => !!t.outputSheet.val,
          onchange: async (/** @type {Event} */ e) => {
            const on = /** @type {HTMLInputElement} */ (e.target).checked;
            t.outputSheet.val = on ? ((await promptIn(docOf(t), "Write the results to which sheet after each run? The sheet is made if it doesn't exist.", t.q.name, { title: "Results sheet", ok: "OK" }))?.trim() ?? "") : "";
            void save();
          },
        }),
        () => (t.outputSheet.val ? ` After each run, write the results to the sheet "${sheetName(t.outputSheet.val)}"` : " After each run, write the results to a sheet"),
      ),
    ),
  );
};

/** @param {QueryTab} t */
const InterpretationPanel = (t) =>
  details(
    { class: "panel", open: true },
    summary(h2("4. Interpretation")),
    p({ class: "muted" }, "Copy a prompt with the results, and paste it into the same AI conversation that wrote the SQL, so the AI already knows your data and question. Then paste its answer below."),
    div({ class: "toolbar" }, button({ class: "primary", onclick: () => copyInterpretPrompt(t), disabled: off }, "Copy interpretation prompt")),
    MarkdownBox({
      text: t.interpretation,
      editing: t.editingInterpretation,
      title: "The AI's interpretation",
      placeholder: "Paste the AI's interpretation here. It's shown formatted once you paste it or click away.",
      extract: (text) => text,
    }),
  );

/** @param {QueryTab} t */
const ReportPanel = (t) =>
  details(
    { class: "panel", open: true },
    summary(h2("5. Report")),
    p({ class: "muted" }, "The whole query in one document: the question, the data model, the SQL and how it works, the results and the interpretation."),
    div(
      { class: "toolbar" },
      button({ class: "primary", onclick: () => copyReport(t), disabled: off }, "Copy report"),
      button({ onclick: () => downloadReport(t), disabled: off, title: "A web page, which opens in Word and prints to PDF" }, "Download .html"),
    ),
    small({ class: "muted" }, "For Word: open the .html file in Word, then Save As a Word document. For PDF: open it in a web browser, then Print and choose Save as PDF."),
  );

/** Whether the SQL is written with an AI's help or by hand. @param {QueryTab} t */
const ModeChoice = (t) => {
  /** @param {"ai" | "hand"} mode @param {string} text @param {string} title */
  const choice = (mode, text, title) =>
    button(
      {
        class: () => `menu-choice${t.mode.val === mode ? " on" : ""}`,
        role: "radio",
        "aria-checked": () => String(t.mode.val === mode),
        title,
        onclick: () => {
          t.mode.val = mode;
          void save();
        },
      },
      text,
    );
  return div(
    { class: "menu-switch mode-choice", role: "radiogroup", "aria-label": "How the SQL is written" },
    span({ class: "muted" }, "SQL:"),
    choice("ai", "AI-assisted", "Describe what you want, and copy a prompt for your AI assistant to write the SQL"),
    choice("hand", "Hand-written", "Write the SQL yourself, or build it by clicking the data model's diagram"),
  );
};

/**
 * A click on the builder's diagram. While the SQL box holds a statement clicks could have made (what the
 * builder last wrote, an edit of it the builder can read back, or nothing), the click grows the statement;
 * otherwise it types the clicked name at the cursor instead, so the builder never overwrites what someone
 * wrote. The first such click after a build asks first (see askToUndo).
 * @param {QueryTab} t @param {import("./builder.js").Pick} pick @param {boolean} ctrl
 */
async function buildByClick(t, pick, ctrl) {
  const editor = t.editor;
  const current = editor.value.trim();
  if (!current) {
    t.build = emptyBuild();
    t.buildHistory = newHistory();
  } else if (current !== buildSql(t.build)) {
    const read = readBuild(current);
    if (read) {
      // Carry on from the edit, which Undo can then step back to.
      t.build = read;
      remember(t.buildHistory, read);
    } else {
      const undo = await askToUndo(t);
      if (undo === null) return;
      if (!undo) {
        editor.focus();
        editor.setRangeText(clickText(pick, ctrl), editor.selectionStart, editor.selectionEnd, "end");
        t.sqlText.val = editor.value;
        void save();
        return;
      }
      setSQL(t, buildSql(t.build));
    }
  }
  keptEdits.delete(t);
  const before = JSON.stringify(t.build);
  const msg = await applyPick(
    t.build,
    pick,
    t.clause.val,
    (target, tables) => askWhere(docOf(t), { target, tables, columns: tables.flatMap((table) => tableColumns(table).map((column) => ({ table, column }))) }),
    modelLinks(),
  );
  if (msg) return jolt.notify(msg, "info");
  // A click that changed nothing leaves the SQL box (and its spacing) alone.
  if (JSON.stringify(t.build) === before) return;
  remember(t.buildHistory, t.build);
  setSQL(t, buildSql(t.build));
  t.buildVersion.val++;
}

/** Tabs whose SQL the user chose to keep though clicks can't build on it, so they aren't asked again until clicks build again. */
const keptEdits = new WeakSet();
/** Ask before clicks stop building (see askToUndo)? Turned off for the rest of the session if the user says so. */
let askBeforeTyping = true;

/**
 * A click on the diagram found SQL it can't build on. If the builder had built something, say what that
 * means and offer to undo the edits back to the last click. True to undo, false to keep the edits (or if
 * there was nothing to ask), null if the user closed the message.
 * @param {QueryTab} t
 * @returns {Promise<boolean | null>}
 */
async function askToUndo(t) {
  if (!askBeforeTyping || keptEdits.has(t) || !buildSql(t.build)) return false;
  const r = await chooseIn(docOf(t), {
    title: "Clicks will type names instead",
    message:
      "Your changes have made the SQL into something clicks couldn't have built (for example, it has a comment, OR, a function or an alias), so the builder can't read it back.\n\n" +
      "If you keep your changes, a click on the diagram types the name you clicked at the cursor instead of adding it to the query, and the builder's Undo and Redo stop working. Clicks build again once the SQL is something they could have made.\n\n" +
      "If you undo your changes, the SQL goes back to how it was after your last click, and this click is added to it. Any other changes since that click are lost too.",
    choices: [
      { value: "undo", label: "Undo my changes" },
      { value: "keep", label: "Keep my changes" },
    ],
    check: "Don't show this again this session",
  });
  if (!r) return null;
  if (r.checked) askBeforeTyping = false;
  if (r.choice === "keep") keptEdits.add(t);
  return r.choice === "undo";
}

/** Step back (or, with `again`, forward) through the builder's clicks. @param {QueryTab} t @param {boolean} again */
function undoClick(t, again) {
  if (!readsAs(t.editor.value, t.build)) return;
  const b = again ? redoBuild(t.buildHistory) : undoBuild(t.buildHistory);
  if (!b) return;
  t.build = b;
  setSQL(t, buildSql(b));
  t.buildVersion.val++;
}

/**
 * For a hand-written query: the data model's diagram, to build a SELECT by clicking (see builder.js), with
 * the clause a column click adds to, and Undo and Redo.
 * @param {QueryTab} t
 */
const BuilderPanel = (t) => {
  /** Does the SQL box still hold what the builder wrote, give or take spacing? Undo and Redo only work then. */
  const built = () => {
    void t.buildVersion.val;
    return readsAs(t.sqlText.val, t.build);
  };
  /** @param {"select" | "where" | "orderby"} clause @param {string} text @param {string} title */
  const clause = (clause, text, title) =>
    button({ class: () => `menu-choice${t.clause.val === clause ? " on" : ""}`, role: "radio", "aria-checked": () => String(t.clause.val === clause), title, onclick: () => (t.clause.val = clause) }, text);
  const editedTip = "The SQL has changed since the last click. Use Ctrl+Z in the SQL box instead, or click the diagram to carry on building from it.";
  return details(
    { class: "panel", open: true },
    summary(h2("1. Build the query")),
    p(
      { class: "muted" },
      "Click a table to start a query, then click its columns to choose them, and a line to join the table at its other end. Click a table (or a column) that isn't in the query yet to join it by the fewest lines, through other tables if need be. A column click goes into the clause chosen below. You can edit the SQL and keep clicking, as long as it stays a query the clicks could have made. Once it isn't (say, with a comment, OR or a function), clicks type the name you click at the cursor instead (with Ctrl, after a comma).",
    ),
    div(
      { class: "toolbar" },
      div(
        { class: "menu-switch", role: "radiogroup", "aria-label": "Clause a column click adds to" },
        span({ class: "muted" }, "Columns go into"),
        clause("select", "Select", "Add the column to the columns the query returns"),
        clause("where", "Where", "Choose a condition on the column (equals, between, contains, is empty, …), and keep only the rows that meet it"),
        clause("orderby", "Order by", "Sort the rows by the column"),
      ),
      button(
        {
          class: "icon-button",
          "aria-label": "Undo",
          title: () => (built() ? "Undo the last click" : editedTip),
          disabled: () => !built() || t.buildHistory.at <= 0,
          onclick: () => undoClick(t, false),
        },
        "↶",
      ),
      button(
        {
          class: "icon-button",
          "aria-label": "Redo",
          title: () => (built() ? "Redo the click you undid" : editedTip),
          disabled: () => !built() || t.buildHistory.at >= t.buildHistory.steps.length - 1,
          onclick: () => undoClick(t, true),
        },
        "↷",
      ),
    ),
    ModelPicker({ sql: t.sqlText, onPick: (pick, ctrl) => void buildByClick(t, pick, ctrl) }),
  );
};

/** The tools for one query: rename, save and open. Shown with the query, so they travel with it to its own window. @param {QueryTab} t */
const QueryTools = (t) =>
  div(
    { class: "toolbar tab-tools" },
    button({ class: "link", onclick: () => renameTab(t.q.id, docOf(t)), disabled: off }, "Rename"),
    button({ class: "link", onclick: () => downloadFile(queryJSON(t).file, queryJSON(t).json, "application/json", "Copy as JSON", docOf(t)), disabled: off, title: "Save this query as a .json file" }, "Download"),
    button(
      {
        class: "link",
        onclick: () => offerText(queryJSON(t).json, "Copied as JSON. Save it in a text file, or paste it into Import in another workbook.", docOf(t)),
        disabled: off,
        title: "Copy this query as JSON text",
      },
      "Copy as JSON",
    ),
    select(
      {
        disabled: off,
        onchange: async (/** @type {Event} */ e) => {
          const el = /** @type {HTMLSelectElement} */ (e.target);
          const v = el.value;
          el.value = "";
          if (v === "file") await importFile(docOf(t));
          if (v === "paste") await importPasted(docOf(t));
        },
      },
      option({ value: "" }, "Import…"),
      option({ value: "file" }, "From a file…"),
      option({ value: "paste" }, "From pasted JSON…"),
    ),
  );

/** @param {QueryTab} t */
function QueryView(t) {
  // A hand-written query stops at its results: the interpretation and report are for a query an AI helped with.
  const ai = van.derive(() => t.mode.val === "ai");
  /** Changes only when the report's condition flips, not on every keystroke. */
  const showReport = van.derive(() => ai.val && !!t.result.val && !!t.interpretation.val.trim());
  return div(
    { class: "query-view" },
    QueryTools(t),
    ModeChoice(t),
    boundText(t.description, {
      class: "description",
      rows: 2,
      "aria-label": "Description of this query",
      placeholder: () =>
        t.mode.val === "hand"
          ? "Description of this query: what you want to find out. For example: Which customers spent the most last year?"
          : "Description of this query: what you want to find out. For example: Which customers spent the most last year? (Used as the question for your AI if you leave that box blank.)",
    }),
    DataLine(),
    // Both ways are built once and shown or hidden, so the diagrams and boxes keep their state.
    div({ hidden: () => t.mode.val !== "ai" }, PromptPanel(t)),
    div({ hidden: () => t.mode.val !== "hand" }, BuilderPanel(t)),
    SqlPanel(t),
    div(
      { hidden: () => t.mode.val !== "ai" },
      QueryModel({
        sql: t.sqlText,
        layout: () => t.q.layout ?? {},
        setLayout: (l) => {
          t.q.layout = l;
          void save();
        },
      }),
    ),
    BusyBar(),
    Results(t),
    () => (ai.val && t.result.val ? InterpretationPanel(t) : span()),
    () => (showReport.val ? ReportPanel(t) : span()),
  );
}

// ---- The page --------------------------------------------------------------------------------------------

/** One tab in the strip: its name, a button to move it to its own window, and (for queries) close. @param {string} id @param {string} name */
const Tab = (id, name) =>
  div(
    { class: () => `tab${id === MODEL ? " model-tab-button" : ""}${activeTab.val === id ? " active" : ""}${popped.val[id] ? " popped" : ""}` },
    button(
      {
        class: "tab-name",
        role: "tab",
        "aria-selected": () => String(activeTab.val === id),
        title: () => (popped.val[id] ? "Open in its own window: click to show it" : id === MODEL ? "The tables and how they relate" : "Double-click to rename"),
        disabled: off,
        onclick: () => switchTab(id),
        ondblclick: () => id !== MODEL && renameTab(id),
      },
      name,
    ),
    button(
      {
        class: "tab-pop",
        title: () => (popped.val[id] ? "Put it back in the panel" : "Open in its own window"),
        "aria-label": () => (popped.val[id] ? `Put ${name} back in the panel` : `Open ${name} in its own window`),
        onclick: () => (popped.val[id] ? popped.val[id].close() : popOutTab(id)),
      },
      () => (popped.val[id] ? "⇲" : "⧉"),
    ),
    id === MODEL ? null : button({ class: "tab-close", title: `Close ${name}`, disabled: off, onclick: () => closeTab(id) }, "✕"),
  );

const TabStrip = () =>
  div(
    { class: "tabs" },
    () =>
      div(
        { class: "tab-list", role: "tablist" },
        Tab(MODEL, "Data model"),
        ...queries.val.map((q) => Tab(q.id, q.name)),
        button({ class: "tab-add", title: "New query", disabled: off, onclick: () => openTab(blankQuery()) }, "+"),
      ),
  );

/** Text to copy by hand, when the task pane blocks the clipboard. */
const ManualCopy = () =>
  manualCopy.val
    ? div(
        { class: "manual-copy panel" },
        div({ class: "markdown-head" }, small("Couldn't reach the clipboard. Press Ctrl+C (⌘C on a Mac) to copy this:"), button({ class: "link", onclick: () => (manualCopy.val = "") }, "Close")),
        textarea({ readonly: true, rows: 6, value: manualCopy.val }),
      )
    : div();

const App = () => {
  modelView = div({ class: "model-view" }, ModelTab(), BusyBar());
  tabBody = div({ class: "tab-body" });
  addSlot(MODEL, modelView);
  return main(
    { class: "app" },
    header(
      h1("SQL for Excel"),
      p({ class: "muted" }, "Query your workbook's tables with SQL. Your AI assistant writes the SQL, and the results go back into Excel."),
      () => p({ class: `db-status ${dbStatus.val.state}` }, dbStatus.val.text, dbStatus.val.state === "failed" ? button({ class: "link", onclick: bootDB }, " Try again") : ""),
    ),
    ManualCopy,
    TabStrip(),
    tabBody,
  );
};

export async function autoRun() {
  loadModel();
  loadMadeSheets();
  const stored = /** @type {{ tabs?: Query[], active?: string } | undefined} */ (jolt.storage.get("queries"));
  queries.val = stored?.tabs?.length ? stored.tabs : [blankQuery("Query 1")];
  // A new workbook opens on the data model, so the user sees what was found.
  activeTab.val = stored?.active && queries.val.some((q) => q.id === stored.active) ? stored.active : MODEL;
  van.add(/** @type {Element} */ (jolt.$("#app")), App());
  for (const q of queries.val) createView(q);
  // Start PostgreSQL straight away: it takes a few seconds, and longer the first time.
  void bootDB();
  await work("Looking for tables in the workbook…", async () => {
    const added = await discover();
    if (added.length) jolt.notify(`Found ${plural(added.length, "table")} in the workbook: ${added.map((t) => t.name).join(", ")}.`, "success");
  });
  if (!stored) await save();
}
