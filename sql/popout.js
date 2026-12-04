// @ts-check

/**
 * Moving a tab into a window of its own, and back.
 *
 * The tab's element is moved, not copied, into a new browser window. Its event handlers and VanJS
 * bindings keep working, because they run in this window: the new one is only somewhere else to draw.
 * The window gets this page's styles and theme colours.
 *
 * Some hosts won't open a window an add-in can draw in: window.open returns nothing, or a window on another
 * site. Then the tab floats in a panel over the task pane instead, which can be moved, resized and docked.
 */

/** The colours styles.css uses, copied as they are in the task pane, so a window looks the same in dark mode. */
const THEME = ["--fg", "--muted", "--line", "--soft", "--bg", "--accent", "--ok", "--bad", "--warn", "--mono"];

/**
 * @typedef {{ kind: "window" | "panel", focus: () => void, close: () => void, setTitle: (title: string) => void }} Popped
 */

/** This page's style sheets as text: those in the document, those in JOLT's shadow root if it has one, and styles.css. */
async function styleText() {
  /** @type {(Document | ShadowRoot)[]} */
  const roots = [document];
  const root = jolt.root?.getRootNode?.();
  if (root && root !== document && "adoptedStyleSheets" in root) roots.push(/** @type {ShadowRoot} */ (root));
  const parts = [];
  for (const r of roots) {
    for (const sheet of [...r.styleSheets, ...(r.adoptedStyleSheets ?? [])]) {
      try {
        parts.push([...sheet.cssRules].map((rule) => rule.cssText).join("\n"));
      } catch {
        // A style sheet from another site can't be read; skip it.
      }
    }
  }
  // styles.css itself, in case the host keeps it where the loops above can't see it.
  // jolt.files.read may not return a real Promise, so it's awaited rather than given .catch().
  try {
    parts.push(String((await jolt.files.read("styles.css")) ?? ""));
  } catch {
    // Without it, the styles copied above still apply.
  }
  return parts.join("\n");
}

/**
 * Open `element` in a window of its own (or a floating panel, if windows aren't available).
 * @param {{ element: HTMLElement, title: string, name: string, onClose: () => void }} o
 *   name: identifies the window, so opening the same tab again reuses it. onClose: called once, after the
 *   element has been taken out of the window; the caller puts it back in the task pane.
 * @returns {Promise<Popped>}
 */
export async function popOut(o) {
  const app = /** @type {HTMLElement} */ (o.element.closest(".app") ?? jolt.$(".app"));
  const theme = getComputedStyle(app);
  const vars = THEME.map((v) => `${v}: ${theme.getPropertyValue(v).trim()}`).filter((s) => !s.endsWith(": ")).join("; ");
  /** @type {Window | null} */
  let win = null;
  try {
    win = window.open("", `sql-for-excel-${o.name}`, `popup=yes,width=${Math.min(1200, screen.availWidth - 80)},height=${Math.min(850, screen.availHeight - 80)}`);
    // Reading the document throws if the host opened a window we can't draw in.
    if (win && !win.document.body) throw new Error("No document");
  } catch {
    try {
      win?.close();
    } catch {
      // Not ours to close.
    }
    win = null;
  }
  if (!win) return floatPanel(o, app);

  const doc = win.document;
  const css = await styleText();
  doc.open();
  doc.write("<!doctype html><html><head><meta charset='utf-8'><title></title></head><body></body></html>");
  doc.close();
  doc.title = `${o.title} · SQL for Excel`;
  const style = doc.createElement("style");
  // The task pane's page styles may size the page for the pane; a window uses all its width.
  style.textContent = `${css}\nhtml, body { width: auto !important; min-width: 0 !important; max-width: none !important; height: auto !important; margin: 0 !important; }`;
  doc.head.append(style);
  doc.body.style.cssText = `margin: 0; background: ${theme.getPropertyValue("--bg")}; color-scheme: ${getComputedStyle(document.documentElement).colorScheme || "normal"}`;
  const shell = doc.createElement("main");
  shell.className = "app popout";
  shell.style.cssText = vars;
  const head = doc.createElement("div");
  head.className = "popout-head";
  const h = doc.createElement("h1");
  h.textContent = o.title;
  const back = doc.createElement("button");
  back.textContent = "Put back in the panel";
  back.title = "Close this window and show the tab in the task pane again";
  head.append(h, back);
  shell.append(head, o.element);
  doc.body.append(shell);

  let done = false;
  const w = win;
  const finish = () => {
    if (done) return;
    done = true;
    clearInterval(watch);
    window.removeEventListener("pagehide", close);
    o.onClose();
  };
  const close = () => {
    finish();
    if (!w.closed) w.close();
  };
  back.onclick = close;
  // Closing the window puts the tab back. pagehide is the event; the check every second is in case it's missed.
  w.addEventListener("pagehide", finish);
  const watch = setInterval(() => w.closed && finish(), 1000);
  // Closing the task pane closes the windows too.
  window.addEventListener("pagehide", close);
  w.focus();
  return {
    kind: "window",
    focus: () => w.focus(),
    close,
    setTitle: (title) => {
      h.textContent = title;
      doc.title = `${title} · SQL for Excel`;
    },
  };
}

/** The stacking order of floating panels: the last one clicked is on top. */
let topZ = 1000;

/**
 * The fallback: a panel floating over the task pane, which can be dragged by its title bar, resized from its
 * corner, and docked again.
 * @param {{ element: HTMLElement, title: string, onClose: () => void }} o @param {HTMLElement} app
 * @returns {Popped}
 */
function floatPanel(o, app) {
  const panel = document.createElement("section");
  panel.className = "float-win";
  panel.setAttribute("role", "dialog");
  panel.setAttribute("aria-label", o.title);
  const head = document.createElement("div");
  head.className = "float-head";
  const title = document.createElement("span");
  title.className = "float-title";
  title.textContent = o.title;
  const back = document.createElement("button");
  back.className = "link";
  back.textContent = "Dock";
  back.title = "Put this tab back in the task pane";
  head.append(title, back);
  const body = document.createElement("div");
  body.className = "float-body";
  body.append(o.element);
  panel.append(head, body);
  app.append(panel);

  // Drag by the title bar.
  head.addEventListener("pointerdown", (e) => {
    if (e.target === back) return;
    head.setPointerCapture(e.pointerId);
    const r = panel.getBoundingClientRect();
    const dx = e.clientX - r.left;
    const dy = e.clientY - r.top;
    /** @param {PointerEvent} ev */
    const move = (ev) => {
      panel.style.left = `${Math.max(0, Math.min(window.innerWidth - 60, ev.clientX - dx))}px`;
      panel.style.top = `${Math.max(0, Math.min(window.innerHeight - 30, ev.clientY - dy))}px`;
    };
    const up = () => {
      head.removeEventListener("pointermove", /** @type {EventListener} */ (move));
      head.removeEventListener("pointerup", up);
    };
    head.addEventListener("pointermove", /** @type {EventListener} */ (move));
    head.addEventListener("pointerup", up);
  });
  // Clicking a panel brings it in front of the others.
  const front = () => (panel.style.zIndex = String(++topZ));
  front();
  panel.addEventListener("pointerdown", front, true);

  let done = false;
  const close = () => {
    if (done) return;
    done = true;
    panel.remove();
    o.onClose();
  };
  back.onclick = close;
  jolt.notify("This task pane can't open a separate window, so the tab floats over the panel instead. Drag its title to move it, its corner to resize it, and click Dock to put it back.", "info");
  return {
    kind: "panel",
    focus: front,
    close,
    setTitle: (t) => {
      title.textContent = t;
      panel.setAttribute("aria-label", t);
    },
  };
}
