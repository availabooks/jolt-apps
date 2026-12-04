// @ts-check
import van from "van";
import { COMPARISONS, conditionSql } from "./builder.js";

const { div, p, h2, form, label, input, select, option, optgroup, textarea, button, code } = van.tags;

/**
 * The builder's WHERE dialog: how a clicked column should be compared (see Condition in builder.js), with
 * the SQL it makes shown as it's chosen. Drawn by the app in the task pane too, as JOLT's own prompt has
 * only a text box.
 *
 * @typedef {import("./builder.js").Ref} Ref
 * @typedef {import("./builder.js").Op} Op
 * @typedef {import("./builder.js").Condition} Condition
 */

/** The choices, grouped as the list shows them. @type {[string, [Op, string][]][]} */
const OPS = [
  [
    "Compare",
    [
      ["=", "equals"],
      ["<>", "doesn't equal"],
      ["<", "is less than"],
      ["<=", "is at most"],
      [">", "is greater than"],
      [">=", "is at least"],
    ],
  ],
  [
    "Range and list",
    [
      ["between", "is between"],
      ["in", "is one of"],
    ],
  ],
  [
    "Text",
    [
      ["contains", "contains"],
      ["starts", "starts with"],
      ["ends", "ends with"],
      ["like", "matches the pattern (LIKE)"],
    ],
  ],
  ["Missing", [["null", "is empty (NULL)"]]],
];

/**
 * Ask how to compare a column in a WHERE condition: with a value, two (between), a list (in), text to look
 * for, a LIKE pattern, another column, or for being empty, and whether to turn it round with NOT.
 * @param {Document} doc the document of what asked (see docOf in main.js)
 * @param {{ target: Ref & { bare: boolean }, tables: string[], columns: Ref[] }} o target: the clicked column;
 *   tables: the tables the query will have; columns: theirs, to compare with
 * @returns {Promise<Condition | null>} null if cancelled
 */
export function askWhere(doc, o) {
  return new Promise((resolve) => {
    const op = van.state(/** @type {Op} */ ("="));
    const not = van.state(false);
    const byColumn = van.state(false);
    const first = van.state("");
    const second = van.state("");
    const list = van.state("");
    const other = van.state("0");
    const others = o.columns.filter((c) => !(c.table === o.target.table && c.column === o.target.column));
    const many = o.tables.length > 1;
    const colName = (/** @type {Ref} */ c) => (many ? `${c.table}.${c.column}` : c.column);

    /** What's chosen so far, or null while it's missing something it needs. @returns {Condition | null} */
    const chosen = () => {
      const k = op.val;
      const base = { op: k, column: null, not: not.val };
      if (k === "null") return { ...base, values: [] };
      if (COMPARISONS.has(k) && byColumn.val) {
        const c = others[Number(other.val)];
        return c ? { ...base, values: [], column: c } : null;
      }
      if (k === "between") return first.val.trim() && second.val.trim() ? { ...base, values: [first.val, second.val] } : null;
      if (k === "in") {
        const values = list.val.split("\n").map((s) => s.trim()).filter(Boolean);
        return values.length ? { ...base, values } : null;
      }
      if (k === "contains" || k === "starts" || k === "ends") return first.val ? { ...base, values: [first.val] } : null;
      return { ...base, values: [first.val] };
    };

    /** @param {Condition | null} value */
    const close = (value) => {
      overlay.remove();
      resolve(value);
    };
    /** @param {{ val: string }} s @param {string} placeholder */
    const box = (s, placeholder) =>
      input({ class: "dialog-input", value: s, placeholder, oninput: (/** @type {Event} */ e) => (s.val = /** @type {HTMLInputElement} */ (e.target).value) });
    const comparing = () => COMPARISONS.has(op.val);
    const one = () => op.val !== "null" && op.val !== "between" && op.val !== "in" && !(comparing() && byColumn.val);
    const firstBox = box(first, "Value");

    const overlay = div(
      { class: "dialog-overlay", onkeydown: (/** @type {KeyboardEvent} */ e) => e.key === "Escape" && close(null) },
      form(
        {
          class: "dialog where-dialog",
          role: "dialog",
          "aria-modal": "true",
          onsubmit: (/** @type {Event} */ e) => {
            e.preventDefault();
            const c = chosen();
            if (c) close(c);
          },
        },
        h2("Add to WHERE"),
        p(`Keep the rows where ${o.target.table}.${o.target.column}…`),
        div(
          { class: "where-row" },
          select(
            {
              class: "dialog-input",
              "aria-label": "How to compare it",
              onchange: (/** @type {Event} */ e) => (op.val = /** @type {Op} */ (/** @type {HTMLSelectElement} */ (e.target).value)),
            },
            ...OPS.map(([group, ops]) => optgroup({ label: group }, ...ops.map(([value, text]) => option({ value }, text)))),
          ),
        ),
        div(
          { class: "where-row", hidden: () => !comparing() },
          label(input({ type: "radio", name: "against", checked: () => !byColumn.val, onchange: () => (byColumn.val = false) }), " a value"),
          label(
            { title: others.length ? "" : "There are no other columns in the query to compare with" },
            input({ type: "radio", name: "against", disabled: !others.length, checked: () => byColumn.val, onchange: () => (byColumn.val = true) }),
            " another column",
          ),
        ),
        div({ class: "where-row", hidden: () => !one() }, firstBox),
        div({ class: "where-row", hidden: () => op.val !== "between" }, box(first, "From"), " and ", box(second, "To")),
        div(
          { class: "where-row", hidden: () => op.val !== "in" },
          textarea({
            class: "dialog-input",
            rows: 4,
            placeholder: "One value on each line",
            value: list,
            oninput: (/** @type {Event} */ e) => (list.val = /** @type {HTMLTextAreaElement} */ (e.target).value),
          }),
        ),
        div(
          { class: "where-row", hidden: () => !(comparing() && byColumn.val) },
          select(
            { class: "dialog-input", "aria-label": "Column to compare with", onchange: (/** @type {Event} */ e) => (other.val = /** @type {HTMLSelectElement} */ (e.target).value) },
            ...others.map((c, n) => option({ value: String(n) }, colName(c))),
          ),
        ),
        p({ class: "muted", hidden: () => op.val !== "like" }, "In a pattern, % matches any run of characters and _ any one character. Upper and lower case differ."),
        p({ class: "muted", hidden: () => !["contains", "starts", "ends"].includes(op.val) }, "Upper and lower case don't matter."),
        label({ class: "dialog-check", title: "Keep the rows where the condition isn't true instead" }, input({ type: "checkbox", checked: not, onchange: (/** @type {Event} */ e) => (not.val = /** @type {HTMLInputElement} */ (e.target).checked) }), " Not (the opposite)"),
        p({ class: "where-preview" }, code(() => {
          const c = chosen();
          return c ? conditionSql(o.tables, o.target, c, o.target.bare) : "…";
        })),
        div(
          { class: "dialog-buttons" },
          button({ type: "button", onclick: () => close(null) }, "Cancel"),
          button({ type: "submit", class: "primary", disabled: () => !chosen() }, "Add"),
        ),
      ),
    );
    (doc.querySelector(".app") ?? doc.body).append(overlay);
    firstBox.focus();
  });
}
