// @ts-nocheck
/**
 * Source of vendor/pglite-worker.js: PGlite (PostgreSQL in WebAssembly) plus a small message handler.
 * It isn't loaded by the app; the bundle built from it is. See HANDOFF.md for the build command, which
 * sets import.meta.url to PGlite's folder on jsDelivr, so PGlite downloads its .wasm and .data files
 * from there (a worker made from a Blob URL has no folder of its own to load them from).
 *
 * Messages in: { id, op: "init" }, { id, op: "query", sql, csv? }, { id, op: "dump" } (the database as a
 * .tar.gz Blob) or { id, op: "restore", blob } (start again from one). Replies: { id, ok, result } or
 * { id, ok: false, error: { message, position, code, detail, hint } }.
 * The same handler is exported for running on the main thread when a worker can't be made.
 */
import { PGlite, types } from "@electric-sql/pglite";

/** @type {PGlite | null} */
let db = null;

/** Numbers come back as numbers, and dates and times as the text Postgres writes, so they cross postMessage unchanged. */
const PARSERS = {
  [types.INT8]: (v) => Number(v),
  [types.NUMERIC]: (v) => Number(v),
  [types.DATE]: (v) => v,
  [types.TIMESTAMP]: (v) => v,
  [types.TIMESTAMPTZ]: (v) => v,
  [types.TIME]: (v) => v,
  [types.INTERVAL]: (v) => v,
  [types.JSON]: (v) => v,
  [types.JSONB]: (v) => v,
  [types.BYTEA]: (v) => v,
};

/** @param {{ op: string, sql?: string, csv?: string }} msg */
export async function handle(msg) {
  if (msg.op === "init") {
    db ??= new PGlite({ parsers: PARSERS });
    await db.waitReady;
    const r = await db.query("show server_version");
    return { version: String(r.rows[0]?.server_version ?? "") };
  }
  if (msg.op === "dump") {
    if (!db) throw new Error("PostgreSQL hasn't started yet.");
    // The data folder as a .tar.gz: an exact copy of the database.
    return await db.dumpDataDir("gzip");
  }
  if (msg.op === "restore") {
    // Start again from a data folder saved by "dump". If it can't be read, start an empty database instead.
    await db?.close().catch(() => {});
    try {
      db = new PGlite({ parsers: PARSERS, loadDataDir: msg.blob });
      await db.waitReady;
    } catch (e) {
      db = new PGlite({ parsers: PARSERS });
      await db.waitReady;
      throw e;
    }
    const r = await db.query("show server_version");
    return { version: String(r.rows[0]?.server_version ?? "") };
  }
  if (msg.op === "query") {
    if (!db) throw new Error("PostgreSQL hasn't started yet.");
    const notices = [];
    const options = { rowMode: "array", onNotice: (n) => notices.push(n.message) };
    if (msg.csv !== undefined) options.blob = new Blob([msg.csv], { type: "text/csv" });
    const r = await db.query(msg.sql ?? "", [], options);
    return { fields: r.fields, rows: r.rows, command: r.command ?? "", affectedRows: r.affectedRows ?? 0, notices };
  }
  throw new Error(`Unknown operation ${msg.op}`);
}

/** @param {any} e */
export function errorInfo(e) {
  return {
    message: e?.message ?? String(e),
    position: e?.position ? Number(e.position) : undefined,
    code: e?.code,
    detail: e?.detail,
    hint: e?.hint,
  };
}

if (typeof WorkerGlobalScope !== "undefined" && self instanceof WorkerGlobalScope) {
  self.onmessage = async (event) => {
    const { id } = event.data;
    try {
      self.postMessage({ id, ok: true, result: await handle(event.data) });
    } catch (e) {
      self.postMessage({ id, ok: false, error: errorInfo(e) });
    }
  };
}
