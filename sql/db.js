// @ts-check
import { handle as mainThreadHandle, errorInfo } from "./vendor/pglite-worker.js";
import { splitStatements } from "./data.js";

/**
 * The database: PostgreSQL compiled to WebAssembly (PGlite), shared by every tab.
 *
 * It runs in a web worker made from vendor/pglite-worker.js, so a long query doesn't freeze the panel and
 * Stop can end it by ending the worker. Installed JOLT apps can't load scripts from other sites, so the
 * bundle is part of the app; it downloads PostgreSQL itself (about 5 MB the first time, cached after that)
 * from cdn.jsdelivr.net. If the task pane won't make a worker, the same code runs on the main thread,
 * and then a query can't be stopped.
 *
 * The data lives in memory. Stopping, or closing the panel, loses it; the data model's tables are then
 * imported again the next time they're needed (see modelview.js).
 */

/**
 * @typedef {import("./data.js").Field} Field
 * @typedef {{ message: string, position?: number, code?: string, detail?: string, hint?: string }} DBError
 * @typedef {{ fields: Field[], rows: unknown[][], command: string, affectedRows: number, notices: string[] }} QueryResult
 * @typedef {QueryResult & { sql: string, ms: number }} StatementResult
 * @typedef {{ statements: StatementResult[], error: (DBError & { statement: number, sql: string, at?: number }) | null, ms: number }} RunResult
 *   at: where the error is in the whole SQL text, 0-based
 */

/** @type {Worker | null} */
let worker = null;
/** True when PostgreSQL runs on the main thread, because a worker couldn't be made. */
let inline = false;
/** @type {Promise<string> | null} */
let starting = null;
let nextId = 0;
/** @type {Map<number, { resolve: (v: any) => void, reject: (e: any) => void }>} */
const waiting = new Map();

/**
 * Tables imported into this session, by model table id. Cleared whenever the session ends.
 * @type {Map<string, { name: string, fingerprint: string }>}
 */
export const loaded = new Map();

/** @param {any} msg */
function call(msg) {
  if (inline) return mainThreadHandle(msg).catch((e) => Promise.reject(errorInfo(e)));
  const w = worker;
  if (!w) return Promise.reject({ message: "PostgreSQL isn't running." });
  return new Promise((resolve, reject) => {
    const id = ++nextId;
    waiting.set(id, { resolve, reject });
    w.postMessage({ id, ...msg });
  });
}

/** @param {any} why */
function failAll(why) {
  for (const p of waiting.values()) p.reject(why);
  waiting.clear();
}

/** Make the worker and start PostgreSQL in it. @param {string} source the bundle's text */
async function startWorker(source) {
  const url = URL.createObjectURL(new Blob([source], { type: "text/javascript" }));
  try {
    const w = new Worker(url, { type: "module", name: "PostgreSQL" });
    worker = w;
    w.onmessage = (e) => {
      const p = waiting.get(e.data?.id);
      if (!p) return;
      waiting.delete(e.data.id);
      if (e.data.ok) p.resolve(e.data.result);
      else p.reject(e.data.error);
    };
    w.onerror = (e) => {
      e.preventDefault?.();
      failAll({ message: e.message || "The PostgreSQL worker stopped." });
    };
    const { version } = await call({ op: "init" });
    return version;
  } finally {
    // The worker has loaded the script by the time it answers (or failed to).
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}

/**
 * Start PostgreSQL (once). Resolves to its version, like "18.3".
 * @param {{ source?: () => Promise<string> }} [options] where to get the bundle's text; JOLT's file reader by default
 */
export function startDB(options = {}) {
  starting ??= (async () => {
    const read = options.source ?? (() => jolt.files.read("vendor/pglite-worker.js"));
    try {
      return await startWorker(await read());
    } catch (e) {
      // No worker (blocked, or it failed to start): run on the main thread instead.
      worker?.terminate();
      worker = null;
      failAll(e);
      console.warn("SQL for Excel: running PostgreSQL on the main thread, so queries can't be stopped.", e);
      inline = true;
      const { version } = await call({ op: "init" });
      return version;
    }
  })();
  starting.catch(() => (starting = null));
  return starting;
}

/** Can a running query be stopped? Not when PostgreSQL runs on the main thread. */
export const canStop = () => !inline;

/**
 * End the session, stopping whatever is running. Every imported table is gone; the next startDB() starts afresh.
 * Returns false if it can't be stopped (main-thread mode).
 */
export function stopDB() {
  if (inline) return false;
  worker?.terminate();
  worker = null;
  starting = null;
  loaded.clear();
  failAll({ message: "Stopped. The database was restarted, so the data will be imported again." });
  return true;
}

/**
 * Run one statement. Pass csv for COPY … FROM '/dev/blob'.
 * @param {string} sql @param {string} [csv]
 * @returns {Promise<QueryResult>} rejects with a DBError
 */
export function query(sql, csv) {
  return call({ op: "query", sql, csv });
}

/**
 * Run SQL that may hold several statements, one at a time, keeping each one's result. Stops at the first
 * error, keeping the results before it.
 * @param {string} sql
 * @returns {Promise<RunResult>}
 */
export async function runSQL(sql) {
  const started = performance.now();
  /** @type {StatementResult[]} */
  const statements = [];
  const parts = splitStatements(sql);
  for (const [i, part] of parts.entries()) {
    const t = performance.now();
    try {
      const r = await query(part.text);
      statements.push({ ...r, sql: part.text, ms: Math.round(performance.now() - t) });
    } catch (e) {
      const err = /** @type {DBError} */ (e && typeof e === "object" ? e : { message: String(e) });
      const at = err.position ? part.start + err.position - 1 : undefined;
      return { statements, error: { ...err, message: err.message ?? String(e), statement: i, sql: part.text, at }, ms: Math.round(performance.now() - started) };
    }
  }
  return { statements, error: null, ms: Math.round(performance.now() - started) };
}

/** Statements that only read, so EXPLAIN ANALYZE can run them safely. @param {string} sql */
const readsOnly = (sql) => /^\s*(\(\s*)*(select|with|values|table)\b/i.test(sql) && !/\b(insert|update|delete|merge)\b/i.test(sql.replace(/'[^']*'/g, ""));

/**
 * PostgreSQL's plan for the last statement, with what actually happened when it ran (EXPLAIN ANALYZE) if
 * it only reads data. Statements before it are run first, since the last one may need them.
 * @param {string} sql
 * @returns {Promise<{ sql: string, plan: string[], analyzed: boolean }>} rejects with a DBError
 */
export async function explain(sql) {
  const parts = splitStatements(sql);
  const last = parts.at(-1);
  if (!last) throw { message: "There's no SQL to explain." };
  for (const p of parts.slice(0, -1)) await query(p.text);
  const analyzed = readsOnly(last.text);
  const r = await query(`EXPLAIN (${analyzed ? "ANALYZE, BUFFERS OFF, " : ""}COSTS OFF) ${last.text}`);
  return { sql: last.text, plan: r.rows.map((row) => String(row[0])), analyzed };
}

/**
 * The whole database as a .tar.gz of PostgreSQL's data folder: an exact copy, which only PGlite can open.
 * @returns {Promise<Blob>}
 */
export async function snapshotDB() {
  return /** @type {Blob} */ (await call({ op: "dump" }));
}

/**
 * Replace the database with one saved by snapshotDB. Every table imported before is gone. Resolves to
 * PostgreSQL's version; rejects (leaving an empty database) if the file isn't a snapshot PGlite can open.
 * @param {Blob} blob
 * @returns {Promise<string>}
 */
export async function restoreDB(blob) {
  loaded.clear();
  const { version } = await call({ op: "restore", blob });
  return version;
}
