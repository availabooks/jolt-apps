// @ts-check

/**
 * HTML in query results: telling which columns hold it, and drawing it safely. The task pane can reach
 * the workbook, so a result's HTML is never put on the page as it is. It's parsed into an inert document,
 * and only allowed tags and attributes are copied into new elements: no scripts, event handlers, styles,
 * frames or forms. Text stays text.
 */

/** Tags that are drawn, with their contents. */
const TAGS = new Set(
  (
    "b strong i em u s del ins mark small sub sup br hr p div span h1 h2 h3 h4 h5 h6 ul ol li dl dt dd " +
    "blockquote pre code table thead tbody tfoot tr th td caption a img"
  ).split(" "),
);
/** Tags that are dropped along with everything in them. Any other tag is left out but its contents kept. */
const DROP = new Set(
  "script style iframe frame frameset object embed form input button textarea select option link meta base svg math template noscript audio video canvas".split(" "),
);
/** Tags with no closing tag. */
const VOID = new Set(["br", "hr", "img"]);
/** The attributes kept, and on which tags (every tag when the list is empty). */
const ATTRS = /** @type {Record<string, string[]>} */ ({ title: [], alt: [], colspan: ["td", "th"], rowspan: ["td", "th"], href: ["a"], src: ["img"], width: ["img"], height: ["img"] });

/** @param {string} url */
const safeHref = (url) => /^(https?:|mailto:)/i.test(url.trim());
/** @param {string} url */
const safeSrc = (url) => /^(https?:|data:image\/)/i.test(url.trim());

/**
 * The HTML as elements of `doc` (the document the result is shown in, which may be a popped-out window's),
 * keeping only what's safe to draw. Links open in the browser, not in the task pane.
 * @param {string} html @param {Document} doc
 * @returns {DocumentFragment}
 */
export function safeHtml(html, doc) {
  const parsed = new DOMParser().parseFromString(html, "text/html");
  const out = doc.createDocumentFragment();
  /** @param {Node} from @param {Node} to */
  const copy = (from, to) => {
    for (const node of from.childNodes) {
      if (node.nodeType === Node.TEXT_NODE) {
        to.appendChild(doc.createTextNode(node.textContent ?? ""));
        continue;
      }
      if (node.nodeType !== Node.ELEMENT_NODE) continue;
      const src = /** @type {Element} */ (node);
      const tag = src.localName;
      if (DROP.has(tag)) continue;
      if (!TAGS.has(tag)) {
        copy(src, to);
        continue;
      }
      const el = doc.createElement(tag);
      for (const { name, value } of src.attributes) {
        const on = ATTRS[name];
        if (!on || (on.length && !on.includes(tag))) continue;
        if (name === "href" && !safeHref(value)) continue;
        if (name === "src" && !safeSrc(value)) continue;
        if ((name === "colspan" || name === "rowspan" || name === "width" || name === "height") && !/^\d{1,4}$/.test(value.trim())) continue;
        el.setAttribute(name, value);
      }
      if (tag === "a") {
        el.setAttribute("target", "_blank");
        el.setAttribute("rel", "noopener noreferrer");
      }
      if (!VOID.has(tag)) copy(src, el);
      to.appendChild(el);
    }
  };
  copy(parsed.body, out);
  return out;
}

/**
 * Does the text hold HTML: a tag the results can draw, either closed (<p>…</p>) or one that needs no
 * closing (<br>, <img …>)? So <none> or a < b don't count.
 * @param {string} text
 */
export function hasHtml(text) {
  for (const m of text.matchAll(/<([a-z][a-z0-9]*)\b[^<>]*>/gi)) {
    const tag = m[1].toLowerCase();
    if (!TAGS.has(tag)) continue;
    if (VOID.has(tag) || new RegExp(`</${tag}\\s*>`, "i").test(text)) return true;
  }
  return false;
}

/**
 * Does a column look like HTML: at least half of its text values (in the rows shown) hold some?
 * @param {unknown[]} values
 */
export function looksLikeHtml(values) {
  const texts = values.filter((v) => typeof v === "string" && v.trim());
  return texts.length > 0 && texts.filter((v) => hasHtml(/** @type {string} */ (v))).length * 2 >= texts.length;
}

/** Is the column named to be shown as HTML (body AS body_html)? @param {string} name */
export const htmlByName = (name) => /_html$/i.test(name);
