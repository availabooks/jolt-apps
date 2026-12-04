// @ts-check
import van from "van";
import {
  analysisComment,
  analysisFileName,
  blocksToGrid,
  freeSheetName,
  looksLikeHeaders,
  parseAnalysis,
  rName,
  safeFileName,
  serializeAnalysis,
  sheetName,
  splitAddress,
  toFrame,
  uniqueNames,
} from "./data.js";
import { EXAMPLES, pickColumns } from "./examples.js";
import { markdownToHtml } from "./markdown.js";
import { popOut } from "./popout.js";
import { buildReport, reportHtml } from "./report.js";
import { buildFixPrompt, buildInterpretPrompt, buildPrompt, extractCode, splitReply } from "./prompt.js";
import { bindFrames, ensurePackages, restartR, runCode, startR } from "./rsession.js";

/**
 * R for Excel: run R code on data from the workbook and put the results back in Excel.
 *
 * The idea is that the user's own AI assistant writes the R code. This app reads the data, builds a
 * prompt that describes it, runs the code that comes back, and writes the tables and plots to sheets.
 *
 * Each tab has its own view, kept while the panel is open. Any tab can be moved into a window of its own
 * (popout.js), so another analysis can stay in sight while you work.
 *
 * How it talks to Excel: every Office call goes through `jolt.run(async (context) => …)`, which is
 * Excel.run. R runs in a web worker (webR); see rsession.js.
 */

const { main, header, h1, h2, h3, p, button, label, input, textarea, select, option, ul, li, div, span, small, pre, img, table, tr, td, th, details, summary } =
  van.tags;

/** Larger blocks are slow to read and to send to R. */
const MAX_CELLS = 2_000_000;
/** Plots are inserted into Excel at this width, in points. */
const PLOT_WIDTH = 480;

/**
 * @typedef {import("./data.js").Frame} Frame
 * @typedef {import("./data.js").Output} Output
 * @typedef {import("./data.js").Block} Block
 * @typedef {import("./data.js").Grid} Grid
 * @typedef {import("./rsession.js").ConsoleLine} ConsoleLine
 * @typedef {import("./popout.js").Popped} Popped
 * @typedef {{ id: string, name: string, kind: "table" | "range", table?: string, sheet?: string, address?: string, headers: boolean }} Source
 *   Where a data frame comes from: an Excel Table (which can grow) or a fixed range.
 * @typedef {{ console: ConsoleLine[], plots: string[], outputs: Output[], error: string | null, ms: number, code: string, ranAt: Date }} Result
 *   plots are PNG data URLs
 * @typedef {{ id: string, name: string, description: string, sources: Source[], question: string, includeSample: boolean, code: string, explanation: string, interpretation: string }} Analysis
 *   One tab: everything the user has set up for one analysis. Saved in the workbook.
 * @template T @typedef {{ val: T }} State
 * @typedef {{
 *   a: Analysis, sources: State<Source[]>, description: State<string>, question: State<string>, explanation: State<string>,
 *   interpretation: State<string>, includeSample: State<boolean>, promptText: State<string>, result: State<Result | null>,
 *   editingExplanation: State<boolean>, editingInterpretation: State<boolean>, editor: HTMLTextAreaElement, element: HTMLElement
 * }} AnalysisTab
 *   A tab's view and its states. explanation and interpretation are the AI's Markdown. The results and prompt are for this session only.
 */

const analyses = van.state(/** @type {Analysis[]} */ ([]));
/** The tab shown in the task pane. */
const activeId = van.state("");
/** Each tab's view, by id. */
const views = new Map(/** @type {[string, AnalysisTab][]} */ ([]));
/** Tabs in windows of their own, by id. */
const popped = van.state(/** @type {Record<string, Popped>} */ ({}));
/** Where each tab's view sits in the task pane, by id. */
const slots = new Map(/** @type {[string, HTMLElement][]} */ ([]));
/** The task pane's area that holds the tabs' views. */
let tabBody = /** @type {HTMLElement | null} */ (null);

const rStatus = van.state(/** @type {{ state: "starting" | "ready" | "failed", text: string }} */ ({ state: "starting", text: "" }));
/** Every tab's data frames, by source id. */
const frames = van.state(/** @type {Record<string, Frame>} */ ({}));
const tables = van.state(/** @type {string[]} */ ([]));
const busy = van.state("");
let rVersion = "";
let helpers = "";

// ---- R ---------------------------------------------------------------------------------------------------

async function bootR() {
  rStatus.val = { state: "starting", text: "Starting R… The first time, this downloads about 30 MB." };
  try {
    helpers ||= await jolt.files.read("jolt.R");
    rVersion = await startR(helpers);
    rStatus.val = { state: "ready", text: `R ${rVersion} is ready.` };
  } catch (e) {
    rStatus.val = { state: "failed", text: `R didn't start: ${message(e)}` };
  }
}

/** Wait for R to finish starting, starting it again if it failed. */
async function readyR() {
  if (rStatus.val.state === "failed") await bootR();
  busy.val = "Waiting for R to start…";
  rVersion = await startR(helpers);
}

async function restart() {
  await work("Restarting R…", async () => {
    rStatus.val = { state: "starting", text: "Restarting R…" };
    rVersion = await restartR(helpers);
    rStatus.val = { state: "ready", text: `R ${rVersion} restarted. Every variable was cleared.` };
  });
}

// ---- Data: Excel → R -------------------------------------------------------------------------------------

/** The block to use: the selection, or the data around the active cell when only one cell is selected. */
async function selectedBlock() {
  /** @param {(sel: Excel.Range) => Excel.Range} pick */
  const read = (pick) =>
    jolt.run(async (context) => {
      const range = pick(context.workbook.getSelectedRange());
      range.load("address,cellCount,isNullObject");
      await context.sync();
      if (range.isNullObject) throw new Error("The selection has no data in it.");
      return { address: range.address, cells: range.cellCount };
    });
  // A whole selected column or row is mostly empty: keep only the part that has data.
  const selection = await read((sel) => sel.getIntersectionOrNullObject(sel.worksheet.getUsedRange()));
  if (selection.cells > 1) return selection;
  try {
    // One cell: use the "current region", the block of filled cells around it (Ctrl+A in Excel).
    return await read((sel) => sel.getSurroundingRegion());
  } catch {
    return read((sel) => sel.worksheet.getUsedRange());
  }
}

/** Names and full-range addresses of every Excel Table in the workbook. */
async function readTables() {
  return jolt.run(async (context) => {
    const items = context.workbook.tables;
    items.load("items/name");
    await context.sync();
    const ranges = items.items.map((t) => t.getRange().load("address"));
    await context.sync();
    return items.items.map((t, i) => ({ name: t.name, address: ranges[i].address }));
  });
}

/** Add the selected data (or the Table it's in) as a data frame. @param {AnalysisTab} t */
async function addSelection(t) {
  await work("Reading the selection…", async () => {
    const block = await selectedBlock();
    const inTable = (await readTables()).find((x) => x.address === block.address);
    if (inTable) return addSource(t, { kind: "table", table: inTable.name, headers: true }, inTable.name);
    const [sheet, address] = splitAddress(block.address);
    const { values } = await readRange({ id: "", name: "", kind: "range", sheet, address, headers: false });
    await addSource(t, { kind: "range", sheet, address, headers: looksLikeHeaders(values) }, sheet);
  });
}

/** @param {AnalysisTab} t @param {string} name */
async function addTable(t, name) {
  await work("Reading the table…", () => addSource(t, { kind: "table", table: name, headers: true }, name));
}

/** @param {AnalysisTab} t @param {Omit<Source, "id" | "name">} source @param {string} suggested */
async function addSource(t, source, suggested) {
  const taken = t.sources.val.map((s) => s.name);
  const name = uniqueNames([...taken, rName(suggested, "data")]).at(-1) ?? "data";
  const s = { ...source, id: crypto.randomUUID(), name };
  await readFrame(s);
  t.sources.val = [...t.sources.val, s];
  await save();
  void refreshTables();
}

/** @param {AnalysisTab} t @param {string} id @param {Partial<Source>} change */
async function updateSource(t, id, change) {
  t.sources.val = t.sources.val.map((s) => (s.id === id ? { ...s, ...change } : s));
  await save();
  const s = t.sources.val.find((x) => x.id === id);
  if (s) await work("Reading…", async () => void (await readFrame(s)));
}

/** @param {AnalysisTab} t @param {string} id */
async function removeSource(t, id) {
  t.sources.val = t.sources.val.filter((s) => s.id !== id);
  const { [id]: _, ...rest } = frames.val;
  frames.val = rest;
  await save();
}

/** @param {Source} s */
async function readRange(s) {
  return jolt.run(async (context) => {
    let range;
    let headers = s.headers;
    if (s.kind === "table") {
      const t = context.workbook.tables.getItemOrNullObject(s.table ?? "");
      t.load("isNullObject,showHeaders");
      await context.sync();
      if (t.isNullObject) throw new Error(`There's no table called "${s.table}" any more. Remove ${s.name} from the data list.`);
      headers = t.showHeaders;
      range = t.getRange();
    } else {
      const sheet = context.workbook.worksheets.getItemOrNullObject(s.sheet ?? "");
      await context.sync();
      if (sheet.isNullObject) throw new Error(`There's no sheet called "${s.sheet}" any more. Remove ${s.name} from the data list.`);
      range = sheet.getRange(s.address);
    }
    range.load("cellCount");
    await context.sync();
    if (range.cellCount > MAX_CELLS) throw new Error(`${s.name} has ${range.cellCount.toLocaleString()} cells. The limit is ${MAX_CELLS.toLocaleString()}.`);
    range.load("values,numberFormat,address");
    await context.sync();
    return { values: range.values, formats: /** @type {string[][]} */ (range.numberFormat), headers, address: range.address };
  });
}

/** Read one source from the workbook and keep its frame. @param {Source} s */
async function readFrame(s) {
  const { values, formats, headers } = await readRange(s);
  const frame = toFrame(values, formats, { name: s.name, headers });
  if (!frame.rows) throw new Error(`${s.name} has no rows of data.`);
  frames.val = { ...frames.val, [s.id]: frame };
  return frame;
}

/** Read every source of a tab again, so edits in the workbook are included. @param {AnalysisTab} t */
async function readFrames(t) {
  const out = [];
  for (const s of t.sources.val) out.push(await readFrame(s));
  return out;
}

// ---- Prompts ---------------------------------------------------------------------------------------------

/** @param {AnalysisTab} t */
async function copyPrompt(t) {
  await work("Reading the data…", async () => {
    const text = buildPrompt({ frames: await readFrames(t), question: askedQuestion(t), includeSample: t.includeSample.val, rVersion });
    await offerText(t, text, "Prompt copied. Paste it into your AI assistant, then paste its code into the box below.");
  });
}

/** @param {AnalysisTab} t */
async function copyFixPrompt(t) {
  const r = t.result.val;
  if (!r?.error) return;
  await work("Reading the data…", async () => {
    const consoleTail = r.console.filter((l) => l.kind !== "error").map((l) => l.text).slice(-15).join("\n");
    const text = buildFixPrompt({ frames: await readFrames(t), code: r.code, error: r.error ?? "", consoleTail, includeSample: t.includeSample.val, rVersion });
    await offerText(t, text, "Copied. Paste it into your AI assistant and run the corrected code it sends back.");
  });
}

// ---- Report ----------------------------------------------------------------------------------------------

/** Everything the report needs, from a tab and its last run. @param {AnalysisTab} t */
function reportInput(t) {
  const r = /** @type {Result} */ (t.result.val);
  return {
    title: t.a.name,
    ranAt: r.ranAt,
    rVersion,
    ms: r.ms,
    question: askedQuestion(t),
    description: t.description.val,
    sources: t.sources.val.map((s) => ({ name: s.name, where: sourceWhere(s), frame: frames.val[s.id] })),
    code: r.code,
    explanation: t.explanation.val,
    error: r.error,
    consoleLines: consoleText(r.console),
    outputs: r.outputs,
    plots: r.plots.length,
    interpretation: t.interpretation.val,
  };
}

/** @param {AnalysisTab} t */
async function copyReport(t) {
  if (!t.result.val) return;
  await offerText(t, buildReport(reportInput(t)), "Copied the report. Paste it into a document or a Markdown editor.");
}

/** Download the report as a web page with the plots in it, which opens in Word and prints to PDF. @param {AnalysisTab} t */
function downloadReport(t) {
  const r = t.result.val;
  if (!r) return;
  // The analysis goes in too, as a comment, so importing the report rebuilds the analysis.
  const html = reportHtml(reportInput(t), r.plots, analysisComment(analysisJSON(t).json));
  downloadFile(`${safeFileName(t.a.name)} report.html`, html, "text/html", "Copy report", docOf(t));
}

/** Copy a prompt that asks the AI to interpret the last run's results. @param {AnalysisTab} t */
async function copyInterpretPrompt(t) {
  const r = t.result.val;
  if (!r) return;
  const text = buildInterpretPrompt({
    question: askedQuestion(t),
    consoleLines: consoleText(r.console),
    results: r.outputs.map((o) => ({ name: o.name, rows: outputGrid(o).values })),
    plots: r.plots.length,
    error: r.error,
  });
  await offerText(t, text, "Copied. Paste it into the same AI conversation that wrote the R code, then paste its answer below.");
}

/**
 * Copy text to the clipboard. If the task pane won't allow it, show the text to copy by hand.
 * @param {AnalysisTab} t @param {string} text @param {string} done
 */
async function offerText(t, text, done) {
  t.promptText.val = text;
  if (await copyText(text, docOf(t))) jolt.notify(done, "success");
  else {
    // The box is drawn after this state change, so it's looked for afterwards.
    setTimeout(() => {
      const box = /** @type {HTMLTextAreaElement | null} */ (t.element.querySelector(".prompt-text"));
      box?.focus();
      box?.select();
    });
    jolt.notify("Couldn't reach the clipboard. The prompt is selected below: press Ctrl+C (⌘C on a Mac).", "info");
  }
}

/** @param {string} text @param {Document} doc the document of the button pressed, which may be a popped-out window's */
async function copyText(text, doc) {
  try {
    await (doc.defaultView ?? window).navigator.clipboard.writeText(text);
    return true;
  } catch {
    // Some Office task panes block the Clipboard API: fall back to the older copy command.
    const area = doc.createElement("textarea");
    area.value = text;
    area.style.position = "fixed";
    area.style.opacity = "0";
    /** @type {Node} */ (holder(doc)).appendChild(area);
    area.select();
    const ok = doc.execCommand("copy");
    area.remove();
    return ok;
  }
}

/** Where to put a hidden element in a document: JOLT's root in the panel, the body in a popped-out window. @param {Document} doc */
const holder = (doc) => (doc === document ? (jolt.root ?? document.body) : doc.body);

// ---- Running code ----------------------------------------------------------------------------------------

/** @param {AnalysisTab} t */
async function run(t) {
  const code = extractCode(t.editor.value);
  if (!code.trim()) return jolt.notify("Paste or type some R code first.", "info");
  if (code !== t.editor.value) setCode(t, code);
  await work("Reading the data…", async () => {
    await readyR();
    busy.val = "Reading the data…";
    const data = await readFrames(t);
    await bindFrames(data);
    await ensurePackages(code, (m) => (busy.val = m));
    busy.val = "Running…";
    const r = await runCode(code);
    t.result.val = { console: r.console, plots: r.images.map(toPNG), outputs: r.outputs, error: r.error, ms: r.ms, code, ranAt: new Date() };
    void refreshTables();
    const auto = r.outputs.filter((o) => o.sheet || o.cell);
    if (auto.length) {
      busy.val = "Writing to Excel…";
      await writeAuto(auto);
    }
  });
}

/** @param {ImageBitmap} image */
function toPNG(image) {
  const canvas = document.createElement("canvas");
  canvas.width = image.width;
  canvas.height = image.height;
  canvas.getContext("2d")?.drawImage(image, 0, 0);
  image.close();
  return canvas.toDataURL("image/png");
}

/** @param {AnalysisTab} t @param {string} code */
function setCode(t, code) {
  t.editor.value = code;
  void save();
}

/** @param {AnalysisTab} t @param {number} i */
async function loadExample(t, i) {
  const ex = EXAMPLES[i];
  if (!ex) return;
  if (t.editor.value.trim() && !(await jolt.confirm("Replace the code in the box with this example?", { title: ex.title, ok: "Replace" }))) return;
  const s = t.sources.val[0];
  setCode(t, ex.code(pickColumns(s && frames.val[s.id])));
}

// ---- Results: R → Excel ----------------------------------------------------------------------------------

/** Border colour for data cells, close to Excel's own gridlines. */
const GRIDLINE = "#D9D9D9";

/**
 * Write a grid of cells with its styling, starting at `anchor`. Queues the changes; the caller syncs.
 * @param {Excel.Range} anchor top-left cell @param {Grid} grid @param {{ table?: boolean }} [options]
 */
function putGrid(anchor, grid, options = {}) {
  if (!grid.values.length) return;
  const range = anchor.getResizedRange(grid.values.length - 1, grid.width - 1);
  range.values = grid.values;
  /** @param {import("./data.js").Mark} m */
  const area = (m) => anchor.getOffsetRange(m.row, m.col).getResizedRange(m.rows - 1, m.cols - 1);
  /** @param {Excel.Range} r @param {"EdgeTop" | "EdgeBottom" | "EdgeLeft" | "EdgeRight" | "InsideHorizontal" | "InsideVertical"} edge @param {string} color @param {"Thin" | "Medium"} [weight] */
  const line = (r, edge, color, weight = "Thin") => {
    const b = r.format.borders.getItem(edge);
    b.style = "Continuous";
    b.color = color;
    b.weight = weight;
  };
  // Light grey lines stand in for the gridlines our sheets hide. They go first so the header and end lines draw over them.
  for (const m of grid.marks) {
    if (m.kind !== "table") continue;
    const r = area(m);
    for (const edge of /** @type {const} */ (["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"])) line(r, edge, GRIDLINE);
  }
  for (const m of grid.marks) {
    const r = area(m);
    if (m.kind === "title") r.format.font.bold = true;
    if (m.kind === "header") {
      r.format.font.italic = true;
      line(r, "EdgeTop", "#000000", "Medium");
      line(r, "EdgeBottom", "#000000");
    }
    if (m.kind === "end") line(r, "EdgeBottom", "#000000");
    if (m.kind === "text") r.format.font.name = "Consolas";
    if (m.kind === "format" && m.format) r.numberFormat = Array.from({ length: m.rows }, () => [m.format]);
    if (m.kind === "table") r.format.autofitColumns();
  }
  if (options.table) {
    const t = grid.marks.find((m) => m.kind === "table");
    if (t) anchor.worksheet.tables.add(area(t), true);
  }
}

/** Sheets this app has made, so it can clear them before writing to them again. */
const madeSheets = new Set(/** @type {string[]} */ ([]));

/** A new, empty sheet with a free name based on `base`, activated. @param {Excel.RequestContext} context @param {string} base */
async function newSheet(context, base) {
  const sheets = context.workbook.worksheets;
  sheets.load("items/name");
  await context.sync();
  const name = freeSheetName(base, sheets.items.map((s) => s.name));
  const sheet = sheets.add(name);
  sheet.showGridlines = false;
  sheet.activate();
  madeSheets.add(name);
  void jolt.storage.set("madeSheets", [...madeSheets]);
  return sheet;
}

/** Turn an output into a grid, putting its name above it if the first block has no title of its own. @param {Output} o */
function outputGrid(o) {
  const blocks = o.blocks[0]?.title || !o.name ? o.blocks : [{ title: o.name }, ...o.blocks];
  return blocksToGrid(o.table ? o.blocks : blocks);
}

/** @param {Output} o @param {"sheet" | "selection"} where */
async function writeOutput(o, where) {
  await work("Writing to Excel…", async () => {
    const grid = outputGrid(o);
    await jolt.run(async (context) => {
      const anchor = where === "sheet" ? (await newSheet(context, o.name || "R Output")).getRange("A1") : context.workbook.getSelectedRange().getCell(0, 0);
      putGrid(anchor, grid, { table: o.table });
      await context.sync();
    });
    jolt.notify(where === "sheet" ? `Wrote "${o.name}" to a new sheet.` : `Wrote "${o.name}" at the selected cell.`, "success");
  });
}

/**
 * Outputs that named their own sheet or cell in excel_out(). Outputs for the same sheet without a cell are
 * stacked from A1, after clearing the sheet if this app made it.
 * @param {Output[]} outputs
 */
async function writeAuto(outputs) {
  await jolt.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();
    const names = new Map(sheets.items.map((s) => [s.name.toLowerCase(), s]));
    /** @param {string} name */
    const sheetFor = (name) => {
      const n = sheetName(name);
      let s = names.get(n.toLowerCase());
      if (!s) {
        s = sheets.add(n);
        s.showGridlines = false;
        names.set(n.toLowerCase(), s);
        madeSheets.add(n);
      }
      return s;
    };
    const active = context.workbook.worksheets.getActiveWorksheet();
    /** @type {Map<string, Output[]>} */
    const stacks = new Map();
    for (const o of outputs) {
      if (o.cell) {
        const sheet = o.sheet ? sheetFor(o.sheet) : active;
        putGrid(sheet.getRange(o.cell).getCell(0, 0), outputGrid(o), { table: o.table });
      } else if (o.sheet) {
        const key = sheetName(o.sheet);
        stacks.set(key, [...(stacks.get(key) ?? []), o]);
      }
    }
    for (const [name, list] of stacks) {
      const sheet = sheetFor(name);
      if (madeSheets.has(name)) {
        // Clear the last run's results. Tables go first: clearing their cells would leave empty tables behind.
        sheet.tables.load("items");
        await context.sync();
        for (const t of sheet.tables.items) t.delete();
        sheet.getRange().clear();
      }
      let row = 0;
      for (const o of list) {
        const grid = outputGrid(o);
        putGrid(sheet.getRange("A1").getOffsetRange(row, 0), grid, { table: o.table });
        row += grid.values.length + 1;
      }
    }
    await context.sync();
  });
  void jolt.storage.set("madeSheets", [...madeSheets]);
  jolt.notify(`Wrote ${outputs.length} result${outputs.length === 1 ? "" : "s"} to the sheets named in the code.`, "success");
}

/** Insert plots as pictures, stacked from `anchor` down. @param {Excel.RequestContext} context @param {Excel.Range} anchor @param {string[]} plots */
async function putPlots(context, anchor, plots) {
  anchor.load("top,left");
  await context.sync();
  let top = anchor.top;
  for (const url of plots) {
    const shape = anchor.worksheet.shapes.addImage(url.slice(url.indexOf(",") + 1));
    shape.lockAspectRatio = true;
    shape.width = PLOT_WIDTH;
    shape.left = anchor.left;
    shape.top = top;
    shape.load("height");
    await context.sync();
    top += shape.height + 12;
  }
}

/** @param {string} plot */
async function insertPlot(plot) {
  await work("Inserting the plot…", async () => {
    await jolt.run(async (context) => {
      await putPlots(context, context.workbook.getSelectedRange().getCell(0, 0), [plot]);
    });
    jolt.notify("Inserted the plot at the selected cell.", "success");
  });
}

/** @param {ConsoleLine[]} lines */
const consoleText = (lines) =>
  lines.map((l) => (l.kind === "error" ? `Error: ${l.text}` : l.kind === "warning" ? `Warning: ${l.text}` : l.text)).join("\n").split("\n");

/** @param {Result} r */
async function consoleToSheet(r) {
  await work("Writing to Excel…", async () => {
    await jolt.run(async (context) => {
      const sheet = await newSheet(context, "R Console");
      putGrid(sheet.getRange("A1"), blocksToGrid([{ title: "R console output", text: consoleText(r.console) }]));
      await context.sync();
    });
    jolt.notify("Wrote the console output to a new sheet.", "success");
  });
}

/** Everything from a run on one new sheet: the outputs, the console and the plots. @param {Result} r */
async function sendAll(r) {
  await work("Writing to Excel…", async () => {
    /** @type {Block[]} */
    const blocks = [{ title: `R output, ${new Date().toLocaleString()}` }];
    for (const o of r.outputs) blocks.push(...(o.blocks[0]?.title || !o.name ? o.blocks : [{ title: o.name }, ...o.blocks]));
    const text = consoleText(r.console);
    if (text.some((t) => t.trim())) blocks.push({ title: "Console", text });
    const grid = blocksToGrid(blocks);
    await jolt.run(async (context) => {
      const sheet = await newSheet(context, "R Output");
      putGrid(sheet.getRange("A1"), grid);
      await context.sync();
      if (r.plots.length) await putPlots(context, sheet.getRange("A1").getOffsetRange(grid.values.length + 1, 0), r.plots);
    });
    jolt.notify("Wrote the results to a new sheet.", "success");
  });
}

// ---- Tabs ------------------------------------------------------------------------------------------------

/** The question for the AI: what's in "Ask your AI", or the description when that's empty. @param {AnalysisTab} t */
const askedQuestion = (t) => t.question.val.trim() || t.description.val.trim();

/** The document a tab is shown in: the task pane's, or its own window's. @param {AnalysisTab} t */
const docOf = (t) => t.element.ownerDocument;

/** "Analysis 1", "Analysis 2"… whichever isn't taken. */
function nextName() {
  const taken = new Set(analyses.val.map((a) => a.name.toLowerCase()));
  for (let i = 1; ; i++) if (!taken.has(`analysis ${i}`)) return `Analysis ${i}`;
}

/** @returns {Analysis} */
const blankAnalysis = (name = nextName()) => ({ id: crypto.randomUUID(), name, description: "", sources: [], question: "", includeSample: true, code: "", explanation: "", interpretation: "" });

/** Make a tab's view and its place in the task pane. @param {Analysis} a */
function createView(a) {
  /** @type {AnalysisTab} */
  const t = /** @type {any} */ ({
    a,
    sources: van.state(a.sources ?? []),
    description: van.state(a.description ?? ""),
    question: van.state(a.question ?? ""),
    explanation: van.state(a.explanation ?? ""),
    interpretation: van.state(a.interpretation ?? ""),
    includeSample: van.state(a.includeSample !== false),
    promptText: van.state(""),
    result: van.state(null),
    editingExplanation: van.state(false),
    editingInterpretation: van.state(false),
  });
  t.element = AnalysisView(t);
  views.set(a.id, t);
  addSlot(a.id, t.element);
  return t;
}

/** The place in the task pane where a tab's view sits, or says it's in a window of its own. @param {string} id @param {HTMLElement} element */
function addSlot(id, element) {
  const slot = div({ class: "tab-slot", hidden: () => activeId.val !== id }, () => (popped.val[id] ? PoppedNote(id) : span()), element);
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
const tabName = (id) => analyses.val.find((a) => a.id === id)?.name ?? "This analysis";

/** Read a tab's sources that haven't been read yet, to show their columns. Problems are reported when the data is next used. @param {AnalysisTab} t */
async function readSources(t) {
  for (const s of t.sources.val) if (!frames.val[s.id]) await readFrame(s).catch(() => {});
}

/** @param {string} id */
async function switchTab(id) {
  if (popped.val[id]) {
    popped.val[id].focus();
    return;
  }
  if (id === activeId.val || busy.val) return;
  activeId.val = id;
  await save();
  const t = views.get(id);
  if (t) await readSources(t);
}

/** Add a tab and show it. @param {Analysis} a */
async function openTab(a) {
  analyses.val = [...analyses.val, a];
  const t = createView(a);
  activeId.val = a.id;
  await save();
  await readSources(t);
}

/** @param {string} id */
async function closeTab(id) {
  const a = analyses.val.find((x) => x.id === id);
  if (!a || analyses.val.length < 2 || busy.val) return;
  const ok = await jolt.confirm(
    `Close "${a.name}"? Its description, data choices, question and R code will be removed from this workbook. To keep a copy, click Cancel and download it first.`,
    { title: "Close analysis", ok: "Close" },
  );
  if (!ok) return;
  popped.val[id]?.close();
  const i = analyses.val.findIndex((x) => x.id === id);
  if (i < 0) return;
  const gone = new Set((views.get(id)?.sources.val ?? a.sources).map((s) => s.id));
  analyses.val = analyses.val.filter((x) => x.id !== id);
  views.delete(id);
  slots.get(id)?.remove();
  slots.delete(id);
  frames.val = Object.fromEntries(Object.entries(frames.val).filter(([k]) => !gone.has(k)));
  if (activeId.val === id) activeId.val = paneTab(analyses.val[Math.min(i, analyses.val.length - 1)].id);
  await save();
}

/** `id` if it's in the task pane, otherwise the first tab that is (or `id` if every tab is in a window). @param {string} id */
function paneTab(id) {
  if (!popped.val[id]) return id;
  return analyses.val.map((a) => a.id).find((x) => !popped.val[x]) ?? id;
}

/** @param {string} id */
async function renameTab(id) {
  const a = analyses.val.find((x) => x.id === id);
  if (!a) return;
  const name = (await jolt.prompt("Name this analysis.", a.name, { title: "Rename analysis", ok: "Rename" }))?.trim();
  if (!name || name === a.name) return;
  // The record is shared with its view, so it's changed in place.
  a.name = name.slice(0, 60);
  analyses.val = [...analyses.val];
  popped.val[id]?.setTitle(a.name);
  await save();
}

/** Move a tab into a window of its own. The task pane shows another tab meanwhile. @param {string} id */
async function popOutTab(id) {
  if (popped.val[id]) return popped.val[id].focus();
  const t = views.get(id);
  if (!t) return;
  const handle = await popOut({ element: t.element, title: t.a.name, name: id, onClose: () => dock(id, t.element) });
  popped.val = { ...popped.val, [id]: handle };
  if (activeId.val === id) activeId.val = paneTab(id);
}

/** Put a tab back in the task pane, after its window closed. @param {string} id @param {HTMLElement} element */
function dock(id, element) {
  const { [id]: _, ...rest } = popped.val;
  popped.val = rest;
  // A tab closed while it was out has no slot any more.
  slots.get(id)?.append(element);
}

/** A tab as an analysis file. @param {AnalysisTab} t */
function analysisJSON(t) {
  capture(t);
  return { json: serializeAnalysis(t.a), file: analysisFileName(t.a.name) };
}

/**
 * Save text as a file on the user's computer. Some Office task panes ignore downloads without telling us,
 * so the message says what to do if nothing arrives.
 * @param {string} file @param {string} text @param {string} type @param {string} fallback the button to use instead
 * @param {Document} doc the document of the button pressed
 */
function downloadFile(file, text, type, fallback, doc) {
  const url = URL.createObjectURL(new Blob([text], { type: `${type};charset=utf-8` }));
  const link = doc.createElement("a");
  link.href = url;
  link.download = file;
  link.style.display = "none";
  /** @type {Node} */ (holder(doc)).appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
  jolt.notify(`Downloading ${file}. If no file appears, use ${fallback} instead.`, "info");
}

/** Ask for a file and return its text, or null if none was chosen. @param {string} accept @param {Document} doc */
function pickFile(accept, doc) {
  return new Promise((resolve) => {
    const picker = doc.createElement("input");
    picker.type = "file";
    picker.accept = accept;
    picker.style.display = "none";
    picker.onchange = async () => {
      const file = picker.files?.[0];
      picker.remove();
      resolve(file ? await file.text() : null);
    };
    /** @type {Node} */ (holder(doc)).appendChild(picker);
    picker.click();
  });
}

/** Open an analysis file in a new tab. @param {string} text */
async function importText(text) {
  await work("Importing…", async () => {
    const saved = parseAnalysis(text);
    const taken = new Set(analyses.val.map((a) => a.name.toLowerCase()));
    let name = saved.name;
    for (let i = 2; taken.has(name.toLowerCase()); i++) name = `${saved.name} (${i})`;
    await openTab({ ...saved, id: crypto.randomUUID(), name, sources: saved.sources.map((s) => ({ ...s, id: crypto.randomUUID() })) });
    jolt.notify(`Opened "${name}" in a new tab.`, "success");
  });
}

/** @param {Document} doc */
async function importFile(doc) {
  const text = await pickFile(".json,.html,.htm,application/json,text/html,text/plain", doc);
  if (text) await importText(text);
}

async function importPasted() {
  const text = await jolt.prompt("Paste the analysis JSON (from Copy as JSON or a downloaded file), or a whole HTML report.", "", { title: "Import analysis", ok: "Import" });
  if (text?.trim()) await importText(text);
}

// ---- Helpers ---------------------------------------------------------------------------------------------

/** Copy a tab's states into its record. In place: the tab strip only shows names, which don't change here. @param {AnalysisTab} t */
function capture(t) {
  const a = t.a;
  a.sources = t.sources.val.map(({ id, name, kind, table, sheet, address, headers }) => ({ id, name, kind, table, sheet, address, headers }));
  a.description = t.description.val;
  a.question = t.question.val;
  a.includeSample = t.includeSample.val;
  a.explanation = t.explanation.val;
  a.interpretation = t.interpretation.val;
  if (t.editor) a.code = t.editor.value;
}

/** Save every tab in the workbook. */
async function save() {
  for (const t of views.values()) capture(t);
  await jolt.storage.set("analyses", { tabs: analyses.val, active: activeId.val });
}

/** @param {unknown} e */
const message = (e) => (e instanceof Error ? e.message : String(e));

/**
 * Run a step with a status message, and show any error to the user.
 * @param {string} status @param {() => Promise<void>} fn
 */
async function work(status, fn) {
  if (busy.val) return;
  busy.val = status || "…";
  try {
    await fn();
  } catch (e) {
    jolt.notify(message(e), "error");
  } finally {
    busy.val = "";
  }
}

/** A cell value for the small previews. @param {unknown} v */
function show(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "number") return Number.isInteger(v) ? v.toLocaleString() : String(Number(v.toPrecision(5)));
  return String(v);
}

// ---- A tab -----------------------------------------------------------------------------------------------

const off = () => !!busy.val;

/** Where a source's data is: "Table Sales" or "Sheet1!A1:D51". @param {Source} s */
const sourceWhere = (s) => (s.kind === "table" ? `Table ${s.table}` : `${s.sheet}!${s.address}`);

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

/** @param {AnalysisTab} t @param {Source} s */
const SourceRow = (t, s) => {
  const f = frames.val[s.id];
  const where = sourceWhere(s);
  return li(
    { class: "source" },
    div(
      { class: "source-head" },
      input({
        class: "rname",
        value: s.name,
        title: "The name of this data frame in R",
        spellcheck: false,
        onchange: (/** @type {Event} */ e) => {
          const el = /** @type {HTMLInputElement} */ (e.target);
          const others = t.sources.val.filter((x) => x.id !== s.id).map((x) => x.name);
          const name = uniqueNames([...others, rName(el.value, "data")]).at(-1) ?? s.name;
          el.value = name;
          void updateSource(t, s.id, { name });
        },
      }),
      button({ class: "link", title: "Remove", onclick: () => removeSource(t, s.id), disabled: off }, "✕"),
    ),
    small(
      { class: "muted" },
      where,
      f ? ` · ${f.rows.toLocaleString()} rows × ${f.columns.length} columns` : "",
      s.kind === "range"
        ? label(
            { class: "inline" },
            " · ",
            input({ type: "checkbox", checked: s.headers, onchange: (/** @type {Event} */ e) => updateSource(t, s.id, { headers: /** @type {HTMLInputElement} */ (e.target).checked }) }),
            " headers",
          )
        : "",
    ),
    f ? small({ class: "columns" }, f.columns.map((c) => `${c.name} (${c.type})`).join(", ")) : null,
  );
};

/** @param {AnalysisTab} t */
const DataPanel = (t) =>
  details(
    { class: "panel", open: true },
    summary(h2("1. Data")),
    p({ class: "muted" }, "Choose the data R should see. Each becomes a data frame in R, read again from the workbook each time you run."),
    () => (t.sources.val.length ? ul({ class: "sources" }, ...t.sources.val.map((s) => SourceRow(t, s))) : p({ class: "muted" }, "No data yet.")),
    div(
      { class: "toolbar" },
      button({ onclick: () => addSelection(t), disabled: off }, "Add selected data"),
      () =>
        tables.val.length
          ? select(
              {
                disabled: off,
                onchange: (/** @type {Event} */ e) => {
                  const el = /** @type {HTMLSelectElement} */ (e.target);
                  if (el.value) void addTable(t, el.value);
                  el.value = "";
                },
              },
              option({ value: "" }, "Add a table…"),
              ...tables.val.map((name) => option({ value: name }, name)),
            )
          : span(),
    ),
  );

/** @param {AnalysisTab} t */
const PromptPanel = (t) =>
  details(
    { class: "panel", open: true },
    summary(h2("2. Ask your AI")),
    p({ class: "muted" }, "Describe what you want to find out. The prompt tells your AI assistant about the data and how this R works."),
    boundText(t.question, {
      class: "question",
      rows: 3,
      placeholder: () =>
        t.description.val.trim()
          ? `Leave blank to ask the description: ${t.description.val.trim()}`
          : "For example: Does advertising spend predict sales? Is the difference between regions significant?",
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
        " Include 5 sample rows",
      ),
    ),
    () =>
      t.promptText.val
        ? details({ class: "prompt-preview" }, summary(small("Show the prompt")), textarea({ class: "prompt-text", readonly: true, rows: 10, value: t.promptText.val }))
        : span(),
  );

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
    div(
      { class: "markdown-head" },
      h3(title),
      () => (showBox.val ? span() : button({ class: "link", onclick: edit, title: "Edit the Markdown" }, "Edit")),
    ),
    box,
    div({ class: "markdown", hidden: showBox, innerHTML: () => markdownToHtml(text.val), ondblclick: edit }),
  );
};

/** The AI's explanation, under the code. @param {AnalysisTab} t */
const ExplanationBox = (t) =>
  MarkdownBox({
    text: t.explanation,
    editing: t.editingExplanation,
    title: "Why this analysis",
    placeholder: `Paste the AI's "Why this analysis" part here. It's written in Markdown and is shown formatted once you paste it or click away.`,
    // Pasted the whole reply: keep only the explanation part.
    extract: (text) => splitReply(text).explanation || text,
  });

/** @param {AnalysisTab} t */
const CodePanel = (t) => {
  const editor = textarea({
    class: "code",
    rows: 14,
    spellcheck: false,
    placeholder: "Paste the R code from your AI here, then click Run (or press Ctrl+Enter).",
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
      // A whole AI reply pasted in: keep just the code, and put its explanation in the box below.
      const text = e.clipboardData?.getData("text") ?? "";
      const reply = splitReply(text);
      if (!text.includes("```") && !reply.explanation) return;
      e.preventDefault();
      editor.setRangeText(reply.code, editor.selectionStart, editor.selectionEnd, "end");
      if (reply.explanation) {
        t.explanation.val = reply.explanation;
        t.editingExplanation.val = false;
        jolt.notify("Put the code in the box, and the AI's explanation below it.", "success");
      }
      void save();
    },
    oninput: () => void save(),
  });
  editor.value = t.a.code ?? "";
  t.editor = editor;
  return details(
    { class: "panel", open: true },
    summary(h2("3. Run R code")),
    editor,
    div(
      { class: "toolbar" },
      button({ class: "primary", onclick: () => run(t), disabled: off }, "Run"),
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
      button({ class: "link", onclick: restart, disabled: off, title: "Start a fresh R session, clearing every variable" }, "Restart R"),
    ),
    ExplanationBox(t),
  );
};

/** @param {Output} o */
const OutputCard = (o) => {
  const grid = outputGrid(o);
  const rows = grid.values.slice(0, 12);
  return li(
    { class: "output" },
    div({ class: "output-head" }, span({ class: "output-name" }, o.name || "Result"), o.sheet ? small({ class: "muted" }, ` → ${o.sheet}${o.cell ? "!" + o.cell : ""}`) : ""),
    div(
      { class: "preview" },
      table(
        ...rows.map((r, i) => {
          const isHeader = grid.marks.some((m) => m.kind === "header" && m.row === i);
          return tr(...r.map((v) => (isHeader ? th(show(v)) : td({ class: typeof v === "number" ? "num" : "" }, show(v)))));
        }),
      ),
      grid.values.length > rows.length ? small({ class: "muted" }, `…${(grid.values.length - rows.length).toLocaleString()} more rows`) : null,
    ),
    div(
      { class: "toolbar" },
      button({ onclick: () => writeOutput(o, "sheet"), disabled: off }, "New sheet"),
      button({ onclick: () => writeOutput(o, "selection"), disabled: off }, "At selected cell"),
    ),
  );
};

/** @param {AnalysisTab} t */
const Results = (t) => () => {
  const r = t.result.val;
  if (!r) return div();
  const shown = r.console.filter((l) => l.text !== "" || l.kind === "out");
  return details(
    { class: "panel results", open: true },
    summary(h2("4. Results"), small({ class: "muted" }, ` · ${(r.ms / 1000).toFixed(1)} s`)),
    r.error
      ? div(
          { class: "error-box" },
          p(span({ class: "error-label" }, "Error: "), r.error),
          button({ class: "primary", onclick: () => copyFixPrompt(t), disabled: off }, "Copy a prompt to fix it"),
        )
      : null,
    shown.length ? pre({ class: "console" }, ...shown.map((l) => span({ class: `line ${l.kind}` }, l.kind === "warning" ? `Warning: ${l.text}\n` : l.kind === "error" ? `Error: ${l.text}\n` : `${l.text}\n`))) : null,
    r.plots.length
      ? div({ class: "plots" }, ...r.plots.map((url) => div({ class: "plot" }, img({ src: url, alt: "R plot" }), button({ onclick: () => insertPlot(url), disabled: off }, "Insert into Excel"))))
      : null,
    r.outputs.length ? ul({ class: "outputs" }, ...r.outputs.map(OutputCard)) : null,
    div(
      { class: "toolbar" },
      button({ class: "primary", onclick: () => sendAll(r), disabled: off }, "Send everything to a new sheet"),
      shown.length ? button({ onclick: () => consoleToSheet(r), disabled: off }, "Console to sheet") : null,
    ),
    !r.outputs.length && !r.error
      ? small({ class: "muted" }, "Tip: call excel_out(x, \"Title\") in your code to send a table or model result to Excel.")
      : null,
  );
};

/** The whole analysis as one document. @param {AnalysisTab} t */
const ReportPanel = (t) =>
  details(
    { class: "panel", open: true },
    summary(h2("6. Report")),
    p(
      { class: "muted" },
      "The whole analysis in one document: the question, the data, the R code and why it fits, the results and the interpretation.",
    ),
    div(
      { class: "toolbar" },
      button({ class: "primary", onclick: () => copyReport(t), disabled: off }, "Copy report"),
      button({ onclick: () => downloadReport(t), disabled: off, title: "A web page with the plots in it" }, "Download .html"),
    ),
    small(
      { class: "muted" },
      "For Word: open the .html file in Word, then Save As a Word document. For PDF: open it in a web browser, then Print and choose Save as PDF. Copy report gives the text without the plots.",
    ),
  );

/** Shown once there are results: a prompt for the AI to interpret them, and a place for its answer. @param {AnalysisTab} t */
const InterpretationPanel = (t) =>
  details(
    { class: "panel", open: true },
    summary(h2("5. Interpretation")),
    p(
      { class: "muted" },
      "Copy a prompt containing R's output, and paste it into the same AI conversation that wrote the R code, so the AI already knows your data and question. Then paste its answer below.",
    ),
    div({ class: "toolbar" }, button({ class: "primary", onclick: () => copyInterpretPrompt(t), disabled: off }, "Copy interpretation prompt")),
    MarkdownBox({
      text: t.interpretation,
      editing: t.editingInterpretation,
      title: "The AI's interpretation",
      placeholder: "Paste the AI's interpretation here. It's shown formatted once you paste it or click away.",
      extract: (text) => text,
    }),
  );

/** Rename, download, copy and import, at the top of each tab. @param {AnalysisTab} t */
const AnalysisTools = (t) =>
  div(
    { class: "toolbar tab-tools" },
    button({ class: "link", onclick: () => renameTab(t.a.id), disabled: off }, "Rename"),
    button(
      {
        class: "link",
        onclick: () => {
          const { json, file } = analysisJSON(t);
          downloadFile(file, json, "application/json", "Copy as JSON", docOf(t));
        },
        disabled: off,
        title: "Save this analysis's setup as a .json file",
      },
      "Download",
    ),
    button(
      {
        class: "link",
        onclick: () => offerText(t, analysisJSON(t).json, "Copied as JSON. Save it in a text file, or paste it into Import in another workbook."),
        disabled: off,
        title: "Copy this analysis's setup as JSON text",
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
          if (v === "paste") await importPasted();
        },
      },
      option({ value: "" }, "Import…"),
      option({ value: "file" }, "From a file…"),
      option({ value: "paste" }, "From pasted JSON…"),
    ),
  );

/** @param {AnalysisTab} t */
function AnalysisView(t) {
  /** The report section shows once there are results and an interpretation. Changes only when that flips, not on every keystroke. */
  const showReport = van.derive(() => !!t.result.val && !!t.interpretation.val.trim());
  return div(
    { class: "analysis-view" },
    AnalysisTools(t),
    boundText(t.description, {
      class: "description",
      rows: 2,
      "aria-label": "Description of this analysis",
      placeholder: "Description of this analysis: the question you're investigating. For example: Do sales differ between regions? (Used as the question for your AI if you leave that box blank.)",
    }),
    DataPanel(t),
    PromptPanel(t),
    CodePanel(t),
    () => (busy.val ? p({ class: "status" }, busy.val) : span()),
    Results(t),
    () => (t.result.val ? InterpretationPanel(t) : span()),
    () => (showReport.val ? ReportPanel(t) : span()),
  );
}

// ---- The page --------------------------------------------------------------------------------------------

/** One tab in the strip: its name, a button to move it to its own window, and close. @param {Analysis} a */
const Tab = (a) =>
  div(
    { class: () => `tab${activeId.val === a.id ? " active" : ""}${popped.val[a.id] ? " popped" : ""}` },
    button(
      {
        class: "tab-name",
        role: "tab",
        "aria-selected": () => String(activeId.val === a.id),
        title: () => (popped.val[a.id] ? "Open in its own window: click to show it" : "Double-click to rename"),
        disabled: off,
        onclick: () => switchTab(a.id),
        ondblclick: () => renameTab(a.id),
      },
      a.name,
    ),
    button(
      {
        class: "tab-pop",
        title: () => (popped.val[a.id] ? "Put it back in the panel" : "Open in its own window"),
        "aria-label": () => (popped.val[a.id] ? `Put ${a.name} back in the panel` : `Open ${a.name} in its own window`),
        onclick: () => (popped.val[a.id] ? popped.val[a.id].close() : popOutTab(a.id)),
      },
      () => (popped.val[a.id] ? "⇲" : "⧉"),
    ),
    analyses.val.length > 1 ? button({ class: "tab-close", title: `Close ${a.name}`, disabled: off, onclick: () => closeTab(a.id) }, "✕") : null,
  );

const TabStrip = () =>
  div(
    { class: "tabs" },
    () =>
      div(
        { class: "tab-list", role: "tablist" },
        ...analyses.val.map(Tab),
        button({ class: "tab-add", title: "New analysis", disabled: off, onclick: () => openTab(blankAnalysis()) }, "+"),
      ),
  );

const App = () => {
  tabBody = div({ class: "tab-body" });
  return main(
    { class: "app" },
    header(
      h1("R for Excel"),
      p({ class: "muted" }, "Run R on your workbook's data. Your AI assistant writes the code, and the results go back into Excel."),
      () => p({ class: `r-status ${rStatus.val.state}` }, rStatus.val.text, rStatus.val.state === "failed" ? button({ class: "link", onclick: bootR }, " Try again") : ""),
    ),
    TabStrip(),
    tabBody,
  );
};

async function refreshTables() {
  const names = await readTables().then((ts) => ts.map((t) => t.name), () => []);
  if (names.join("\n") !== tables.val.join("\n")) tables.val = names;
}

/** Workbooks saved before tabs kept their one analysis under these keys. */
const OLD_KEYS = ["sources", "question", "includeSample", "code"];

export async function autoRun() {
  const stored = /** @type {{ tabs?: Analysis[], active?: string } | undefined} */ (jolt.storage.get("analyses"));
  const migrate = !stored?.tabs?.length;
  if (stored?.tabs?.length) {
    analyses.val = stored.tabs;
  } else {
    const old = Object.fromEntries(OLD_KEYS.map((k) => [k, jolt.storage.get(k)]));
    const a = blankAnalysis("Analysis 1");
    if (Array.isArray(old.sources)) a.sources = old.sources;
    if (typeof old.question === "string") a.question = old.question;
    if (typeof old.includeSample === "boolean") a.includeSample = old.includeSample;
    if (typeof old.code === "string") a.code = old.code;
    analyses.val = [a];
  }
  activeId.val = (analyses.val.find((a) => a.id === stored?.active) ?? analyses.val[0]).id;
  const made = jolt.storage.get("madeSheets");
  if (Array.isArray(made)) for (const m of made) madeSheets.add(String(m));
  van.add(/** @type {Element} */ (jolt.$("#app")), App());
  for (const a of analyses.val) createView(a);
  if (migrate) {
    await save();
    for (const k of OLD_KEYS) if (jolt.storage.get(k) !== undefined) await jolt.storage.remove(k);
  }
  // Start R straight away: it takes a while the first time.
  void bootR();
  await refreshTables();
  // Every tab's, so a tab moved to its own window shows its columns too.
  for (const t of views.values()) await readSources(t);
}
