// @ts-check
import van from "van";

const { div, span, small, p, h2, form, input, label, button } = van.tags;

/**
 * Small things both tabs' UIs use: the busy status, running a step with error reporting, the clipboard,
 * and downloading files.
 */

/** What the app is doing ("Running…"), or "" when it's idle. Buttons are disabled while it's set. */
export const busy = van.state("");
/** For `disabled:` on buttons. */
export const off = () => !!busy.val;

/** How far through its tables a step is, for the progress bar, or null when there's no count to show. */
export const progress = van.state(/** @type {{ done: number, total: number, unit: string } | null} */ (null));

/** "Reading orders… 40,000 of 200,000 rows", for big tables read or written a batch at a time. @param {string} what @param {number} done @param {number} total */
export const rowsText = (what, done, total) => `${what}… ${done.toLocaleString()} of ${total.toLocaleString()} rows`;

/**
 * What the app is doing, while it's busy: a spinner, the status, and a progress bar when there's a count
 * ("Table 2 of 5"). It sits at the bottom of the panel, so it's in view however far the tab is scrolled.
 */
export const BusyBar = () => () => {
  if (!busy.val) return span();
  const p = progress.val;
  return div(
    { class: "busy", role: "status", "aria-live": "polite" },
    span({ class: "spinner", "aria-hidden": "true" }),
    div(
      { class: "busy-body" },
      div({ class: "busy-text" }, busy.val),
      p && p.total > 1
        ? div(
            { class: "busy-progress" },
            div({ class: "busy-track" }, div({ class: "busy-fill", style: `width: ${Math.round((100 * Math.min(p.done, p.total)) / p.total)}%` })),
            small(`${p.unit} ${Math.min(p.done + 1, p.total)} of ${p.total}`),
          )
        : null,
    ),
  );
};

/** Text the user has to copy by hand, because the task pane blocked the clipboard. Shown above the tabs. */
export const manualCopy = van.state("");

/** @param {unknown} e */
export const message = (e) => (e instanceof Error ? e.message : e && typeof e === "object" && "message" in e ? String(e.message) : String(e));

// ---- Dialogs ---------------------------------------------------------------------------------------------

/**
 * A dialog drawn in a window of its own (a tab popped out of the task pane), as JOLT draws its own: JOLT's
 * open in the task pane, away from the tab that asked. It goes in the window's .app, so it has its colours.
 * @param {Document} doc
 * @param {{ title?: string, message: string, ok?: string, cancel?: string, input?: string | null }} o input: the
 *   text box's starting text, or null for no text box
 * @returns {Promise<string | null>} the text (or "" without a text box) on OK, null on Cancel or Escape
 */
function dialogIn(doc, { title, message, ok = "OK", cancel = "Cancel", input: initial = null }) {
  return new Promise((resolve) => {
    const field = initial === null ? null : input({ class: "dialog-input", value: initial });
    /** @param {string | null} value */
    const close = (value) => {
      overlay.remove();
      resolve(value);
    };
    const overlay = div(
      { class: "dialog-overlay", onkeydown: (/** @type {KeyboardEvent} */ e) => e.key === "Escape" && close(null) },
      form(
        {
          class: "dialog",
          role: "dialog",
          "aria-modal": "true",
          onsubmit: (/** @type {Event} */ e) => {
            e.preventDefault();
            close(field ? field.value : "");
          },
        },
        title ? h2(title) : null,
        ...message.split("\n\n").map((para) => p(para)),
        field,
        div({ class: "dialog-buttons" }, button({ type: "button", onclick: () => close(null) }, cancel), button({ type: "submit", class: "primary" }, ok)),
      ),
    );
    (doc.querySelector(".app") ?? doc.body).append(overlay);
    if (field) {
      field.focus();
      field.select();
    } else /** @type {HTMLElement | null} */ (overlay.querySelector("button[type=submit]"))?.focus();
  });
}

/**
 * Ask for some text, over the pane that asked: JOLT's prompt in the task pane, or a dialog in the window a
 * popped-out tab is in. Null if cancelled.
 * @param {Document} doc the document of what asked (see docOf in main.js) @param {string} message @param {string} [initial]
 * @param {{ title?: string, ok?: string }} [o]
 * @returns {Promise<string | null>}
 */
export async function promptIn(doc, message, initial = "", o = {}) {
  if (doc === document) return (await jolt.prompt(message, initial, o)) ?? null;
  return dialogIn(doc, { ...o, message, input: initial });
}

/**
 * Ask OK or Cancel, over the pane that asked (as promptIn). True for OK.
 * @param {Document} doc @param {string} message @param {{ title?: string, ok?: string, cancel?: string }} [o]
 * @returns {Promise<boolean>}
 */
export async function confirmIn(doc, message, o = {}) {
  if (doc === document) return !!(await jolt.confirm(message, o));
  return (await dialogIn(doc, { ...o, message })) !== null;
}

/**
 * Ask the user to pick one of some buttons, with a checkbox under the message if `check` labels one. Drawn
 * by the app even in the task pane, as JOLT's own dialogs have no checkbox.
 * @template {string} T
 * @param {Document} doc
 * @param {{ title?: string, message: string, choices: { value: T, label: string }[], check?: string }} o
 *   choices: the buttons, left to right; the last is the default
 * @returns {Promise<{ choice: T, checked: boolean } | null>} null on Escape
 */
export function chooseIn(doc, { title, message, choices, check }) {
  return new Promise((resolve) => {
    const box = check ? input({ type: "checkbox" }) : null;
    /** @param {T | null} choice */
    const close = (choice) => {
      overlay.remove();
      resolve(choice === null ? null : { choice, checked: !!box?.checked });
    };
    const last = choices.length - 1;
    const overlay = div(
      { class: "dialog-overlay", onkeydown: (/** @type {KeyboardEvent} */ e) => e.key === "Escape" && close(null) },
      div(
        { class: "dialog", role: "dialog", "aria-modal": "true" },
        title ? h2(title) : null,
        ...message.split("\n\n").map((para) => p(para)),
        box ? label({ class: "dialog-check" }, box, ` ${check}`) : null,
        div({ class: "dialog-buttons" }, ...choices.map((c, i) => button({ type: "button", class: i === last ? "primary" : "", onclick: () => close(c.value) }, c.label))),
      ),
    );
    (doc.querySelector(".app") ?? doc.body).append(overlay);
    /** @type {HTMLElement | null} */ (overlay.querySelector(".dialog-buttons .primary"))?.focus();
  });
}

/**
 * Run a step with a status message, and show any error to the user.
 * @param {string} status @param {() => Promise<void>} fn
 */
export async function work(status, fn) {
  if (busy.val) return;
  busy.val = status || "…";
  try {
    await fn();
  } catch (e) {
    jolt.notify(message(e), "error");
  } finally {
    busy.val = "";
    progress.val = null;
  }
}

/**
 * Copy text to the clipboard. If the task pane won't allow it, show the text to copy by hand.
 * @param {string} text @param {string} done @param {Document} [doc] the document of the button pressed, which may be a popped-out window's
 */
export async function offerText(text, done, doc = document) {
  if (await copyText(text, doc)) {
    manualCopy.val = "";
    jolt.notify(done, "success");
    return;
  }
  manualCopy.val = text;
  setTimeout(() => {
    const box = /** @type {HTMLTextAreaElement | null} */ (jolt.$(".manual-copy textarea"));
    box?.focus();
    box?.select();
  });
  jolt.notify("Couldn't reach the clipboard. The text is selected at the top of the panel: press Ctrl+C (⌘C on a Mac).", "info");
}

/** @param {string} text @param {Document} [doc] */
export async function copyText(text, doc = document) {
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

/**
 * Save text as a file on the user's computer. Some Office task panes ignore downloads without telling us,
 * so the message says what to do if nothing arrives.
 * @param {string} file @param {string | Blob} content text, or a Blob for binary files like a .zip
 * @param {string} type @param {string} [fallback] the button to use instead, if there is one @param {Document} [doc]
 */
export function downloadFile(file, content, type, fallback = "", doc = document) {
  const url = URL.createObjectURL(typeof content === "string" ? new Blob([content], { type: `${type};charset=utf-8` }) : content);
  const link = doc.createElement("a");
  link.href = url;
  link.download = file;
  link.style.display = "none";
  /** @type {Node} */ (holder(doc)).appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
  jolt.notify(`Downloading ${file}.${fallback ? ` If no file appears, use ${fallback} instead.` : ""}`, "info");
}

/** Ask for a file and return its text, or null if none was chosen. @param {string} accept @param {Document} [doc] */
export async function pickFile(accept, doc = document) {
  return (await pickNamedFile(accept, doc))?.text ?? null;
}

/**
 * Ask for one or more files and return them (empty if none was chosen).
 * @param {string} accept @param {Document} [doc]
 * @returns {Promise<File[]>}
 */
export function pickFiles(accept, doc = document) {
  return new Promise((resolve) => {
    const picker = doc.createElement("input");
    picker.type = "file";
    picker.accept = accept;
    picker.multiple = true;
    picker.style.display = "none";
    picker.onchange = () => {
      const files = [...(picker.files ?? [])];
      picker.remove();
      resolve(files);
    };
    /** @type {Node} */ (holder(doc)).appendChild(picker);
    picker.click();
  });
}

/**
 * Ask for a file and return its name and text, or null if none was chosen.
 * @param {string} accept @param {Document} [doc]
 * @returns {Promise<{ name: string, text: string } | null>}
 */
export function pickNamedFile(accept, doc = document) {
  return new Promise((resolve) => {
    const picker = doc.createElement("input");
    picker.type = "file";
    picker.accept = accept;
    picker.style.display = "none";
    picker.onchange = async () => {
      const file = picker.files?.[0];
      picker.remove();
      resolve(file ? { name: file.name, text: await file.text() } : null);
    };
    /** @type {Node} */ (holder(doc)).appendChild(picker);
    picker.click();
  });
}

/** A value for the small previews. @param {unknown} v */
export function show(v) {
  if (v === null || v === undefined) return "NULL";
  if (typeof v === "number") return Number.isInteger(v) ? v.toLocaleString() : String(Number(v.toPrecision(6)));
  if (typeof v === "object") return JSON.stringify(v);
  return String(v);
}

/** "1 row", "2 rows". @param {number} n @param {string} word */
export const plural = (n, word) => `${n.toLocaleString()} ${word}${n === 1 ? "" : "s"}`;
