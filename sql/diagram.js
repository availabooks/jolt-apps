// @ts-check
import { BOX, boxHeight } from "./model.js";

/**
 * The data model as a diagram: a box for each table, listing its columns, and a line from each foreign
 * key to the primary key it refers to. The lines don't show cardinality.
 *
 * Each line touches its own point on the edge of its field, comes straight out of it for a short stub,
 * then runs diagonally to the other end's stub (or through the user's corners). A composite key's end has
 * a straight line out of each of its fields to an upright bar, and the line leaves the middle of the bar.
 *
 * The user can zoom (Ctrl+wheel, pinch or the buttons), pan (wheel, or drag the background), move tables
 * (drag the header, or the arrow keys when one is selected, further with Shift), add corners to a selected line (click it), move corners (drag them), remove a corner
 * (double-click it, or select it and press Delete), make a stub longer or shorter (drag its bar or joint,
 * which only moves along the stub), move it to the other side of its field (drag it across) or above or
 * below the other lines on the same field (drag it up or down), and draw a new relationship (drag from a
 * column to a key column of another table).
 *
 * This module draws and handles the pointer; it never changes the model itself. Changes are reported
 * through the callbacks, and the owner calls render() with the new state. No Excel calls.
 *
 * @typedef {{ key: string, name: string, type: string, pk: boolean, fk: boolean }} DColumn
 * @typedef {{ id: string, name: string, x: number, y: number, missing: boolean, columns: DColumn[] }} DTable
 *   columns in display order: key columns first
 * @typedef {{ x: number, y: number }} Point
 * @typedef {{ from?: number, to?: number }} Stubs  lengths of each end's straight stub, when the user changed them
 * @typedef {{ from?: 1 | -1, to?: 1 | -1 }} Sides  which side of its field each end leaves from (1 right, −1 left), when the user chose
 * @typedef {{ from?: number, to?: number }} Order  where each end sits among the lines on the same side of its field (lower is higher up), when the user moved it
 * @typedef {{ id: string, from: { table: string, columns: string[] }, to: { table: string, columns: string[] }, corners: Point[], stubs?: Stubs, sides?: Sides, order?: Order }} DRelationship
 * @typedef {{ kind: "table" | "relationship", id: string } | null} Selection
 * @typedef {{
 *   data: () => { tables: DTable[], relationships: DRelationship[] },
 *   selected: () => Selection,
 *   onSelect: (s: Selection) => void,
 *   onMoveTable: (id: string, x: number, y: number) => void,
 *   onCorners: (id: string, corners: Point[]) => void,
 *   onEnds: (id: string, stubs: Stubs, sides: Sides, order: Order) => void,
 *   onConnect: (from: { table: string, column: string }, to: { table: string, column: string }) => void,
 *   readOnly?: boolean,
 *   onClick?: (target: Clicked, e: { ctrlKey: boolean }) => void,
 *   inQuery?: () => { tables: Map<string, number | null>, relationships: Map<string, number | null> },
 * }} DiagramOptions
 *   readOnly: tables can still be selected and moved (dragged by their header or any column, or with the
 *   arrow keys), but lines can't be changed and no new relationships can be drawn. onCorners, onEnds and
 *   onConnect are then never called.
 *   onClick: told of a click (not a drag) on a table's header, one of its columns (only when readOnly, where
 *   a column isn't the start of a new relationship) or a line, after it's selected.
 *   inQuery: the tables and lines a query uses, which glow (see styles.css), by id: each with how many ms
 *   ago it was added while it's still pulsing, otherwise null.
 * @typedef {{ kind: "table", id: string } | { kind: "column", id: string, column: string } | { kind: "relationship", id: string }} Clicked
 */


const SVG = "http://www.w3.org/2000/svg";
const MIN_ZOOM = 0.25;
const MAX_ZOOM = 3;
/** How far a pointer moves before a press becomes a drag, in screen pixels. */
const DRAG_START = 4;
/** The width of a link line. styles.css draws .rel-line with the same width. */
export const LINE = 2;
/** Centre to centre of lines that meet the same field: a gap as wide as a line between them. */
const PITCH = LINE * 2;
/** How far a line comes straight out of its field before it heads for the other end, unless the user changed it. */
export const STUB = 16;
/** How round a line's bends are, at most: a bend between short segments is rounded less. */
export const ROUND = 10;
const MIN_STUB = 4;
const MAX_STUB = 800;
/** How far an arrow key moves the selected table: one unit, or this many with Shift. */
const BIG_STEP = 20;
/** Each arrow key's direction. */
const ARROWS = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };

/**
 * @template {keyof SVGElementTagNameMap} K
 * @param {K} tag @param {Record<string, string | number>} [attrs] @param {(SVGElement | string)[]} [children]
 * @returns {SVGElementTagNameMap[K]}
 */
function el(tag, attrs = {}, children = []) {
  const e = document.createElementNS(SVG, tag);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, String(v));
  for (const c of children) e.append(c);
  return e;
}

/** Shorten text to about `max` characters. @param {string} s @param {number} max */
const clip = (s, max) => (s.length > max ? s.slice(0, max - 1) + "…" : s);

/** The y of a column's row (its middle). @param {DTable} t @param {number} i */
const rowY = (t, i) => t.y + BOX.head + BOX.pad + i * BOX.row + BOX.row / 2;

/** @param {DTable} t */
const height = (t) => boxHeight(t.columns.length);

/** @param {DTable} t */
const middle = (t) => t.x + BOX.width / 2;

/**
 * One end of a line: where it touches its field's edge, which way it leaves (1 = right, −1 = left), and
 * the joint at the end of its straight stub. place is where it sits among the lines on the same side of its
 * field (0 = top), and keys the sort key of each of those lines, top to bottom. rim is the x of the box's
 * edge it leaves from.
 *
 * An end on several columns (a composite key) forks: a short straight line comes out of each of its fields
 * (at the heights in `tines`) to an upright bar `stub` away from the box, and the line itself leaves the
 * middle of that bar at a right angle. Its edge is then the middle of the bar, and its joint a little
 * beyond. It can't be moved above or below other lines.
 * @typedef {{ edge: Point, dir: 1 | -1, joint: Point, stub: number, place: number, keys: number[], rim: number, tines?: number[] }} End
 */

/** How far a composite key's line comes straight out of the middle of its bar before it heads off. */
const TAIL = 10;
/**
 * How far a composite key's bar is from its box, unless the user changed it: short of where other lines'
 * stubs end (STUB), so a line from a field inside the fork crosses the bar instead of seeming to join it.
 */
const FORK_STUB = 12;

/**
 * Where every line meets its boxes. Each line touches the edge of its own field, at its own point: lines
 * that meet the same field on the same side are spread out, a line's width apart, in the order of where
 * their other ends are, so they don't cross near the box, unless the user moved one above or below the
 * others. From the edge, each line comes straight out by its stub length, which the user can change. A
 * composite key's end touches each of its fields this way, and forks (see End).
 * @param {Map<string, DTable>} byId @param {DRelationship[]} relationships
 * @returns {Map<string, { from: End, to: End }>} by relationship id
 */
export function lineEnds(byId, relationships) {
  /** @type {{ id: string, end: "from" | "to", table: DTable, rows: number[], dir: 1 | -1, other: number, order?: number }[]} */
  const ends = [];
  /** The rows of a table's columns, each once. @param {DTable} t @param {string[]} keys */
  const rowsOf = (t, keys) => [...new Set(keys.map((k) => Math.max(0, t.columns.findIndex((c) => c.key === k))))];
  /** The middle height of some rows. @param {DTable} t @param {number[]} rows */
  const midY = (t, rows) => rows.reduce((s, i) => s + rowY(t, i), 0) / rows.length;
  for (const r of relationships) {
    const from = byId.get(r.from.table);
    const to = byId.get(r.to.table);
    if (!from || !to) continue;
    const fromRows = rowsOf(from, r.from.columns);
    const toRows = rowsOf(to, r.to.columns);
    /** @type {[1 | -1, 1 | -1]} */
    let sides;
    if (r.corners.length) {
      // Face the nearest corner.
      sides = [r.corners[0].x >= middle(from) ? 1 : -1, /** @type {Point} */ (r.corners.at(-1)).x >= middle(to) ? 1 : -1];
    } else if (to.x >= from.x + BOX.width) sides = [1, -1];
    else if (to.x + BOX.width <= from.x) sides = [-1, 1];
    // One above the other: leave from the same side, so the line doesn't cut through either box.
    else sides = middle(to) >= middle(from) ? [1, 1] : [-1, -1];
    // A side the user dragged an end to wins.
    sides = [r.sides?.from ?? sides[0], r.sides?.to ?? sides[1]];
    ends.push({ id: r.id, end: "from", table: from, rows: fromRows, dir: sides[0], other: midY(to, toRows), order: r.order?.from });
    ends.push({ id: r.id, end: "to", table: to, rows: toRows, dir: sides[1], other: midY(from, fromRows), order: r.order?.to });
  }
  // Each end meets each of its fields (one, or several for a composite key) as a member of that field's group.
  /** @type {Map<string, { e: (typeof ends)[number], row: number }[]>} */
  const groups = new Map();
  for (const e of ends) {
    for (const row of e.rows) {
      const k = `${e.table.id}:${row}:${e.dir}`;
      groups.set(k, [...(groups.get(k) ?? []), { e, row }]);
    }
  }
  /** Where each end meets each of its fields, and its place among the lines there. @type {Map<(typeof ends)[number], { y: number, place: number, keys: number[] }[]>} */
  const placed = new Map();
  for (const group of groups.values()) {
    group.sort((a, b) => a.e.other - b.e.other || (a.e.id < b.e.id ? -1 : 1));
    // An end the user moved sorts by its own key; the rest keep their places (the sort is stable on ties).
    const key = new Map(group.map((m, i) => [m, (m.e.rows.length === 1 ? m.e.order : undefined) ?? i]));
    group.sort((a, b) => /** @type {number} */ (key.get(a)) - /** @type {number} */ (key.get(b)));
    const keys = group.map((m) => /** @type {number} */ (key.get(m)));
    group.forEach((m, i) => {
      const y = rowY(m.e.table, m.row) + (i - (group.length - 1) / 2) * PITCH;
      placed.set(m.e, [...(placed.get(m.e) ?? []), { y, place: i, keys }]);
    });
  }
  const stubs = new Map(relationships.map((r) => [r.id, r.stubs ?? {}]));
  /** @type {Map<string, { from: End, to: End }>} */
  const out = new Map();
  for (const e of ends) {
    const at = placed.get(e) ?? [];
    const rim = e.dir > 0 ? e.table.x + BOX.width : e.table.x;
    const stub = clampStub(stubs.get(e.id)?.[e.end] ?? (at.length > 1 ? FORK_STUB : STUB));
    /** @type {End} */
    let end;
    if (at.length === 1) {
      const { y, place, keys } = at[0];
      end = { edge: { x: rim, y }, dir: e.dir, joint: { x: rim + e.dir * stub, y }, stub, place, keys, rim };
    } else {
      // A composite key: the fields' lines meet an upright bar, and the line leaves its middle.
      const tines = at.map((a) => a.y).sort((a, b) => a - b);
      const mid = (tines[0] + tines[tines.length - 1]) / 2;
      const bar = rim + e.dir * stub;
      end = { edge: { x: bar, y: mid }, dir: e.dir, joint: { x: bar + e.dir * TAIL, y: mid }, stub, place: 0, keys: [0], rim, tines };
    }
    out.set(e.id, { ...(out.get(e.id) ?? /** @type {any} */ ({})), [e.end]: end });
  }
  return out;
}

/**
 * The drawing of a composite key's fork: a straight line from each field to the bar, and the bar. Empty for
 * an end on one column. @param {End} end
 */
const forkPath = (end) =>
  end.tines
    ? // The bar runs half a line past the outer fields' lines, so its corners are square (lines have flat ends).
      `${end.tines.map((y) => `M${end.rim},${y} H${end.edge.x}`).join(" ")} M${end.edge.x},${end.tines[0] - LINE / 2} V${end.tines[end.tines.length - 1] + LINE / 2}`
    : "";

/** @param {number} n */
const clampStub = (n) => Math.round(Math.min(MAX_STUB, Math.max(MIN_STUB, n)));

/**
 * The sort key that moves the end at place `from` to place `to` among the lines on its side of its field:
 * between the keys of its new neighbours, or past the first or last.
 * @param {number[]} keys top to bottom @param {number} from @param {number} to
 */
export function orderKey(keys, from, to) {
  const rest = keys.filter((_, i) => i !== from);
  if (to <= 0) return rest[0] - 1;
  if (to >= rest.length) return rest[rest.length - 1] + 1;
  return (rest[to - 1] + rest[to]) / 2;
}

/**
 * The points a line goes through: out of its field, along its stub to the joint, through the user's
 * corners (a straight diagonal from joint to joint when there are none), and into the other field.
 * @param {{ from: End, to: End }} ends @param {Point[]} corners
 * @returns {Point[]}
 */
export const routePoints = (ends, corners) => [ends.from.edge, ends.from.joint, ...corners, ends.to.joint, ends.to.edge];

/**
 * The SVG path through some points, each bend rounded: a curve that leaves the straight line up to `r`
 * before the corner and rejoins it as far after, using no more than half of either segment, so bends
 * next to each other never overlap. The corner itself is the curve's control point. Straight-through
 * points stay sharp (there's nothing to round).
 * @param {Point[]} points @param {number} [r]
 */
export function roundedPath(points, r = ROUND) {
  const n = (/** @type {number} */ v) => Math.round(v * 100) / 100;
  const at = (/** @type {Point} */ p) => `${n(p.x)},${n(p.y)}`;
  if (!points.length) return "";
  let d = `M${at(points[0])}`;
  for (let i = 1; i < points.length - 1; i++) {
    const [a, v, b] = [points[i - 1], points[i], points[i + 1]];
    const la = Math.hypot(a.x - v.x, a.y - v.y);
    const lb = Math.hypot(b.x - v.x, b.y - v.y);
    const k = Math.min(r, la / 2, lb / 2);
    const cross = (a.x - v.x) * (b.y - v.y) - (a.y - v.y) * (b.x - v.x);
    if (k < 0.5 || Math.abs(cross) < 1e-6 * la * lb) {
      d += ` L${at(v)}`;
      continue;
    }
    const into = { x: v.x + ((a.x - v.x) / la) * k, y: v.y + ((a.y - v.y) / la) * k };
    const out = { x: v.x + ((b.x - v.x) / lb) * k, y: v.y + ((b.y - v.y) / lb) * k };
    d += ` L${at(into)} Q${at(v)} ${at(out)}`;
  }
  if (points.length > 1) d += ` L${at(points[points.length - 1])}`;
  return d;
}

/**
 * p moved so the segment from `anchor` to it is horizontal, vertical or at 45°, whichever is nearest,
 * keeping as much of its length along that direction as it had.
 * @param {Point} anchor @param {Point} p
 */
export function snap45(anchor, p) {
  const dx = p.x - anchor.x;
  const dy = p.y - anchor.y;
  const angle = Math.round(Math.atan2(dy, dx) / (Math.PI / 4)) * (Math.PI / 4);
  const ux = Math.round(Math.cos(angle) * 1e9) / 1e9;
  const uy = Math.round(Math.sin(angle) * 1e9) / 1e9;
  const along = Math.max(0, dx * ux + dy * uy);
  return { x: anchor.x + ux * along, y: anchor.y + uy * along };
}

/** Directions a snapped segment can take: level, upright and the two diagonals. */
const SNAP_DIRS = [
  [1, 0],
  [0, 1],
  [Math.SQRT1_2, Math.SQRT1_2],
  [Math.SQRT1_2, -Math.SQRT1_2],
];

/**
 * The point nearest p from which the segments to both `a` and `b` are level, upright or at 45°: where a
 * line through `a` in one of those directions crosses one through `b`. If a and b already lie on one such
 * line, any point along it will do, so it's p moved onto that line.
 * @param {Point} a @param {Point} b @param {Point} p
 */
export function snapBoth(a, b, p) {
  /** @type {Point[]} */
  const candidates = [];
  for (const [ax, ay] of SNAP_DIRS) {
    for (const [bx, by] of SNAP_DIRS) {
      const det = bx * ay - ax * by;
      if (Math.abs(det) < 1e-9) {
        // Parallel: only useful if b is on a's line, and then the corner can be anywhere along it.
        const cross = (b.x - a.x) * ay - (b.y - a.y) * ax;
        if (Math.abs(cross) < 1e-6 && ax === bx && ay === by) {
          const along = (p.x - a.x) * ax + (p.y - a.y) * ay;
          candidates.push({ x: a.x + ax * along, y: a.y + ay * along });
        }
        continue;
      }
      const t = (bx * (b.y - a.y) - by * (b.x - a.x)) / det;
      candidates.push({ x: a.x + ax * t, y: a.y + ay * t });
    }
  }
  let best = p;
  let bestD = Infinity;
  for (const c of candidates) {
    const dist = Math.hypot(c.x - p.x, c.y - p.y);
    if (dist < bestD) {
      bestD = dist;
      best = c;
    }
  }
  return best;
}

/** Distance from p to the segment a–b. @param {Point} p @param {Point} a @param {Point} b */
function segmentDistance(p, a, b) {
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  const len = dx * dx + dy * dy;
  const t = len ? Math.max(0, Math.min(1, ((p.x - a.x) * dx + (p.y - a.y) * dy) / len)) : 0;
  return Math.hypot(p.x - (a.x + t * dx), p.y - (a.y + t * dy));
}

/**
 * The corners after adding one at p, in the segment of the line nearest to it. A click on a stub adds the
 * corner next to that stub's joint.
 * @param {Point[]} points the whole route (from routePoints) @param {Point[]} corners @param {Point} p
 */
export function addCorner(points, corners, p) {
  let best = 0;
  let bestD = Infinity;
  for (let i = 0; i < points.length - 1; i++) {
    const d = segmentDistance(p, points[i], points[i + 1]);
    if (d < bestD) {
      bestD = d;
      best = i;
    }
  }
  // Segment 0 is the first stub, segment 1 runs from its joint to corner 0, and so on.
  const at = Math.max(0, Math.min(corners.length, best - 1));
  const next = corners.map((c) => ({ ...c }));
  next.splice(at, 0, { x: Math.round(p.x), y: Math.round(p.y) });
  return next;
}

/** @param {DiagramOptions} o */
export function createDiagram(o) {
  let zoom = 1;
  let panX = 20;
  let panY = 20;
  /** The corner that's selected, for Delete: [relationship id, corner index]. @type {[string, number] | null} */
  let cornerSel = null;
  /** Live positions while dragging, so the drawing follows the pointer before the owner saves. @type {Map<string, Point>} */
  const moving = new Map();
  /** @type {{ id: string, corners: Point[] } | null} */
  let liveCorners = null;
  /** @type {{ id: string, stubs: Stubs, sides: Sides, order: Order } | null} */
  let liveEnds = null;
  /** Where each line met its boxes when last drawn, for snapping a corner to its neighbours. @type {Map<string, { from: End, to: End }>} */
  let lastEnds = new Map();
  /** @type {{ from: Point, to: Point } | null} */
  let rubber = null;

  const viewport = el("g", { class: "viewport" });
  const svg = el("svg", { class: "diagram-svg", tabindex: 0, role: "img", "aria-label": "Diagram of the data model" }, [viewport]);

  const applyView = () => viewport.setAttribute("transform", `translate(${panX} ${panY}) scale(${zoom})`);

  /** Pointer position in diagram units. @param {{ clientX: number, clientY: number }} e */
  const toDiagram = (e) => {
    const r = svg.getBoundingClientRect();
    return { x: (e.clientX - r.left - panX) / zoom, y: (e.clientY - r.top - panY) / zoom };
  };

  /** The tables with live drag positions applied. */
  const tables = () =>
    o.data().tables.map((t) => {
      const m = moving.get(t.id);
      return m ? { ...t, x: m.x, y: m.y } : t;
    });

  function render() {
    const { relationships } = o.data();
    const ts = tables();
    const byId = new Map(ts.map((t) => [t.id, t]));
    const sel = o.selected();
    const inQuery = o.inQuery?.();
    /**
     * Mark a table's or line's group as in the query. One still pulsing starts its pulse that far in, so
     * redrawing it (each step of a drag) doesn't start it again.
     * @param {Element} g @param {Map<string, number | null> | undefined} used @param {string} id
     */
    const markUsed = (g, used, id) => {
      if (!used?.has(id)) return;
      g.classList.add("in-query");
      const age = used.get(id);
      if (age == null) return;
      g.classList.add("just-added");
      g.setAttribute("style", `--pulse-delay: ${-Math.round(age)}ms`);
    };
    viewport.replaceChildren();
    const lines = el("g", { class: "lines" });
    const boxes = el("g", { class: "boxes" });
    const handles = el("g", { class: "handles" });
    viewport.append(lines, boxes, handles);

    // Drags in progress are drawn before the owner has saved them.
    const rels = relationships.map((r) => ({
      ...r,
      ...(liveCorners?.id === r.id ? { corners: liveCorners.corners } : {}),
      ...(liveEnds?.id === r.id ? { stubs: liveEnds.stubs, sides: liveEnds.sides, order: liveEnds.order } : {}),
    }));
    const allEnds = lineEnds(byId, rels);
    lastEnds = allEnds;
    for (const rel of rels) {
      const r = /** @type {DRelationship} */ (relationships.find((x) => x.id === rel.id));
      const from = byId.get(r.from.table);
      const to = byId.get(r.to.table);
      const ends = allEnds.get(r.id);
      if (!from || !to || !ends?.from || !ends.to) continue;
      const points = routePoints(ends, rel.corners);
      const d = [roundedPath(points), forkPath(ends.from), forkPath(ends.to)].filter(Boolean).join(" ");
      const selected = sel?.kind === "relationship" && sel.id === r.id;
      const g = el("g", { class: selected ? "rel selected" : "rel", "data-rel": r.id });
      markUsed(g, inQuery?.relationships, r.id);
      const title = el("title");
      title.textContent = `${from.name}.${r.from.columns.map((k) => from.columns.find((c) => c.key === k)?.name ?? k).join(", ")} → ${to.name}.${r.to.columns.map((k) => to.columns.find((c) => c.key === k)?.name ?? k).join(", ")}.${o.onClick ? " Click to add the join to the query." : o.readOnly ? "" : " Click to add a corner."}`;
      g.append(el("path", { class: "rel-hit", d }), el("path", { class: "rel-line", d }), title);
      g.addEventListener("pointerdown", (e) => linePress(e, r, points));
      lines.append(g);
      if (selected && !o.readOnly) {
        // Each end's bar and joint: drag along the bar to make it longer or shorter, across the field to move it to the other side, or up or down past the other lines on the field.
        for (const which of /** @type {const} */ (["from", "to"])) {
          const end = ends[which];
          const upDown = end.keys.length > 1 ? " Drag up or down to move it above or below the other lines on this field." : "";
          const bar = el("line", { class: "stub-hit", x1: end.edge.x, y1: end.edge.y, x2: end.joint.x, y2: end.joint.y });
          const barTip = el("title");
          barTip.textContent = `Drag along to make this end longer or shorter, or across the table to move it to the other side.${upDown}`;
          bar.append(barTip);
          bar.addEventListener("pointerdown", (e) => jointPress(e, r, which, end));
          handles.append(bar);
          const size = 7 / Math.min(1, zoom);
          const h = el("rect", { class: "joint", x: end.joint.x - size / 2, y: end.joint.y - size / 2, width: size, height: size, rx: 1.5 });
          const tip = el("title");
          tip.textContent = `Drag to make this end's straight part longer or shorter, or across the table to move it to the other side.${upDown}`;
          h.append(tip);
          h.addEventListener("pointerdown", (e) => jointPress(e, r, which, end));
          handles.append(h);
        }
        rel.corners.forEach((c, i) => {
          const isSel = cornerSel?.[0] === r.id && cornerSel[1] === i;
          const h = el("circle", { class: isSel ? "corner selected" : "corner", cx: c.x, cy: c.y, r: 5 / Math.min(1, zoom) });
          const tip = el("title");
          tip.textContent = "Drag to move this corner. Double-click to remove it.";
          h.append(tip);
          h.addEventListener("pointerdown", (e) => cornerPress(e, r, i));
          handles.append(h);
        });
      }
    }

    for (const t of ts) {
      const selected = sel?.kind === "table" && sel.id === t.id;
      const h = height(t);
      const g = el("g", { class: `table${selected ? " selected" : ""}${t.missing ? " missing" : ""}`, "data-table": t.id });
      markUsed(g, inQuery?.tables, t.id);
      g.append(el("rect", { class: "box", x: t.x, y: t.y, width: BOX.width, height: h, rx: 5 }));
      const head = el("g", { class: "head" });
      head.append(
        el("path", { class: "head-bg", d: `M${t.x},${t.y + BOX.head} v${-(BOX.head - 5)} a5,5 0 0 1 5,-5 h${BOX.width - 10} a5,5 0 0 1 5,5 v${BOX.head - 5} z` }),
        text(clip(t.name, 24), { class: "head-text", x: t.x + 8, y: t.y + BOX.head / 2 + 4 }),
      );
      const headTip = el("title");
      headTip.textContent = t.missing ? `${t.name}: this table is no longer in the workbook.` : `${t.name}.${o.onClick ? " Click to add it to the query." : ""} Drag to move.`;
      head.append(headTip);
      head.addEventListener("pointerdown", (e) => tablePress(e, t));
      g.append(head);
      t.columns.forEach((c, i) => {
        const y = rowY(t, i);
        const row = el("g", { class: "col" });
        row.append(el("rect", { class: "col-hit", x: t.x + 1, y: y - BOX.row / 2, width: BOX.width - 2, height: BOX.row }));
        const mark = c.pk ? "🔑" : c.fk ? "🔗" : "";
        if (mark) row.append(text(mark, { class: "col-mark", x: t.x + 6, y: y + 4 }));
        row.append(text(clip(c.name, 19), { class: c.pk ? "col-name pk" : "col-name", x: t.x + 24, y: y + 4 }));
        row.append(text(shortType(c.type), { class: "col-type", x: t.x + BOX.width - 8, y: y + 4, "text-anchor": "end" }));
        const tip = el("title");
        tip.textContent = `${t.name}.${c.name} (${c.type})${c.pk ? ", primary key" : ""}${c.fk ? ", refers to another table" : ""}.${o.readOnly ? `${o.onClick ? " Click to add it to the query." : ""} Drag to move the table.` : " Drag onto a key column of another table to relate them."}`;
        row.append(tip);
        row.addEventListener("pointerdown", (e) => columnPress(e, t, c));
        g.append(row);
      });
      boxes.append(g);
    }
    if (rubber) viewport.append(el("path", { class: "rubber", d: `M${rubber.from.x},${rubber.from.y} L${rubber.to.x},${rubber.to.y}` }));
    applyView();
  }

  /** @param {string} s @param {Record<string, string | number>} attrs */
  function text(s, attrs) {
    const t = el("text", attrs);
    t.textContent = s;
    return t;
  }

  /**
   * Follow a press: `move` gets the pointer's movement in diagram units once it has moved far enough to be
   * a drag; `click` is called if it never did.
   * @param {PointerEvent} e @param {{ move?: (dx: number, dy: number, ev: PointerEvent) => void, end?: (dragged: boolean, ev: PointerEvent) => void }} h
   */
  function follow(e, h) {
    e.stopPropagation();
    e.preventDefault();
    svg.focus({ preventScroll: true });
    // Capture on the svg: the pressed element is replaced each time the diagram is drawn during the drag.
    const target = svg;
    try {
      target.setPointerCapture(e.pointerId);
    } catch {
      // The pointer is already gone (a very quick tap): the drag still works while it's over the diagram.
    }
    const x0 = e.clientX;
    const y0 = e.clientY;
    let dragged = false;
    /** @param {PointerEvent} ev */
    const onMove = (ev) => {
      if (ev.pointerId !== e.pointerId) return;
      if (!dragged && Math.hypot(ev.clientX - x0, ev.clientY - y0) < DRAG_START) return;
      dragged = true;
      h.move?.((ev.clientX - x0) / zoom, (ev.clientY - y0) / zoom, ev);
    };
    /** @param {PointerEvent} ev */
    const onUp = (ev) => {
      if (ev.pointerId !== e.pointerId) return;
      target.removeEventListener("pointermove", /** @type {EventListener} */ (onMove));
      target.removeEventListener("pointerup", /** @type {EventListener} */ (onUp));
      target.removeEventListener("pointercancel", /** @type {EventListener} */ (onUp));
      h.end?.(dragged, ev);
    };
    target.addEventListener("pointermove", /** @type {EventListener} */ (onMove));
    target.addEventListener("pointerup", /** @type {EventListener} */ (onUp));
    target.addEventListener("pointercancel", /** @type {EventListener} */ (onUp));
  }

  /**
   * What a dragged table snaps against, one point per line attached to it. As table t moves, the segment
   * from its joint to the next point along the line (a corner, or the other end's joint) swings. The point
   * returned is where t's position would be if its joint sat on that next point, so a table position at a
   * level, upright or 45° offset from it puts the segment at that angle.
   * @param {DTable} t @param {Point} at where t is being dragged to
   * @returns {Point[]}
   */
  function tableAnchors(t, at) {
    const ts = tables().map((x) => (x.id === t.id ? { ...x, x: at.x, y: at.y } : x));
    const { relationships } = o.data();
    const ends = lineEnds(new Map(ts.map((x) => [x.id, x])), relationships);
    /** @type {Point[]} */
    const anchors = [];
    for (const r of relationships) {
      const e = ends.get(r.id);
      // A line from the table to itself moves with it, so it has nothing to snap against.
      if (!e?.from || !e.to || r.from.table === r.to.table) continue;
      for (const which of /** @type {const} */ (["from", "to"])) {
        if (r[which].table !== t.id) continue;
        const joint = e[which].joint;
        const next = which === "from" ? (r.corners[0] ?? e.to.joint) : (r.corners.at(-1) ?? e.from.joint);
        anchors.push({ x: next.x - (joint.x - at.x), y: next.y - (joint.y - at.y) });
      }
    }
    return anchors;
  }

  /**
   * Drag a table by its header; a click selects it. With Shift held, the segment of one attached line that
   * swings as the table moves snaps to level, upright or 45°: at first the line that needs the smallest jump,
   * then, with each new press of Shift during the drag, the next one. With Ctrl (or ⌘), two lines snap at once.
   * A press on a column (where it can't start a relationship) is a press on its table, but its click is the column's.
   * @param {PointerEvent} e @param {DTable} t @param {DColumn} [column]
   */
  function tablePress(e, t, column) {
    let shift = e.shiftKey;
    let both = e.ctrlKey || e.metaKey;
    /** The order Shift goes through the lines (nearest first, fixed when Shift is first used), and which one is snapped. */
    /** @type {number[] | null} */
    let order = null;
    let pick = 0;
    let snapped = false;
    /** @type {Point | null} */
    let raw = null;
    const dist = (/** @type {Point} */ a, /** @type {Point} */ b) => Math.hypot(a.x - b.x, a.y - b.y);
    const place = () => {
      if (!raw) return;
      let p = { x: Math.round(raw.x), y: Math.round(raw.y) };
      if (shift || both) {
        const anchors = tableAnchors(t, raw);
        /** @type {Point[]} */
        let options = [];
        if (both && anchors.length > 1) {
          for (let a = 0; a < anchors.length; a++) for (let b = a + 1; b < anchors.length; b++) options.push(snapBoth(anchors[a], anchors[b], raw));
        } else if (anchors.length) {
          const here = /** @type {Point} */ (raw);
          const each = anchors.map((a) => snap45(a, here));
          if (both) options = each;
          else {
            // One line: the nearest first, then the others in turn as Shift is pressed again.
            if (!order || order.length !== each.length) order = each.map((_, i) => i).sort((a, b) => dist(each[a], here) - dist(each[b], here));
            options = [each[order[pick % order.length]]];
          }
        }
        const best = options.sort((a, b) => dist(a, /** @type {Point} */ (raw)) - dist(b, /** @type {Point} */ (raw)))[0];
        if (best) p = { x: Math.round(best.x * 100) / 100, y: Math.round(best.y * 100) / 100 };
        if (shift && !both) snapped = true;
      }
      moving.set(t.id, p);
      render();
    };
    const win = svg.ownerDocument.defaultView ?? window;
    /** @param {KeyboardEvent} ev */
    const keys = (ev) => {
      if (ev.key === "Control" || ev.key === "Meta") both = ev.type === "keydown";
      else if (ev.key === "Shift") {
        if (ev.type === "keyup") shift = false;
        else if (!ev.repeat) {
          // Pressing Shift again during the same drag moves on to the next line.
          if (snapped) pick++;
          shift = true;
        }
      } else return;
      place();
    };
    win.addEventListener("keydown", keys);
    win.addEventListener("keyup", keys);
    follow(e, {
      move: (dx, dy, ev) => {
        raw = { x: t.x + dx, y: t.y + dy };
        shift = ev.shiftKey;
        both = ev.ctrlKey || ev.metaKey;
        place();
      },
      end: (dragged, ev) => {
        win.removeEventListener("keydown", keys);
        win.removeEventListener("keyup", keys);
        const p = moving.get(t.id);
        moving.delete(t.id);
        if (dragged && p) return o.onMoveTable(t.id, p.x, p.y);
        o.onSelect({ kind: "table", id: t.id });
        o.onClick?.(column ? { kind: "column", id: t.id, column: column.key } : { kind: "table", id: t.id }, { ctrlKey: ev.ctrlKey || ev.metaKey });
      },
    });
  }

  /** Drag from a column to another table's key column to relate them; a click selects the table. @param {PointerEvent} e @param {DTable} t @param {DColumn} c */
  function columnPress(e, t, c) {
    // Where no relationships can be drawn, a column is just more of the table to drag it by.
    if (o.readOnly) return tablePress(e, t, c);
    const i = t.columns.indexOf(c);
    const start = { x: t.x + BOX.width, y: rowY(t, i) };
    follow(e, {
      move: (_dx, _dy, ev) => {
        rubber = { from: start, to: toDiagram(ev) };
        render();
      },
      end: (dragged, ev) => {
        rubber = null;
        if (!dragged) {
          render();
          o.onSelect({ kind: "table", id: t.id });
          return;
        }
        const hit = columnAt(toDiagram(ev));
        render();
        if (hit && hit.table.id !== t.id) o.onConnect({ table: t.id, column: c.key }, { table: hit.table.id, column: hit.column.key });
      },
    });
  }

  /** The table column under a point, if any. @param {Point} p */
  function columnAt(p) {
    for (const t of tables()) {
      if (p.x < t.x || p.x > t.x + BOX.width) continue;
      const i = Math.floor((p.y - t.y - BOX.head - BOX.pad) / BOX.row);
      if (i >= 0 && i < t.columns.length) return { table: t, column: t.columns[i] };
    }
    return null;
  }

  /** A click on a line selects it and adds a corner there; a click on a selected line adds a corner. @param {PointerEvent} e @param {DRelationship} r @param {Point[]} points */
  function linePress(e, r, points) {
    follow(e, {
      end: (dragged, ev) => {
        if (dragged) return;
        const sel = o.selected();
        const already = sel?.kind === "relationship" && sel.id === r.id;
        o.onSelect({ kind: "relationship", id: r.id });
        o.onClick?.({ kind: "relationship", id: r.id }, { ctrlKey: ev.ctrlKey || ev.metaKey });
        if (already && !o.readOnly) {
          const corners = addCorner(points, r.corners, toDiagram(ev));
          cornerSel = null;
          o.onCorners(r.id, corners);
        }
      },
    });
  }

  /**
   * Drag an end's bar or joint. Along the bar, it only grows or shrinks. Dragged across the field past its
   * middle, the end moves to the other side of the field, and grows out from there. Dragged up or down (when
   * more lines meet the field on that side), it moves above or below them instead; which it does is settled
   * by the way the drag starts.
   * @param {PointerEvent} e @param {DRelationship} r @param {"from" | "to"} which @param {End} end
   */
  function jointPress(e, r, which, end) {
    // The field's box, from the edge the end leaves now.
    const left = end.dir > 0 ? end.rim - BOX.width : end.rim;
    // A composite key's joint is past its bar, which is where its stub ends.
    const tail = end.tines ? TAIL : 0;
    // Where on the bar it was grabbed, so the bar doesn't jump to the pointer.
    const grab = toDiagram(e).x - end.joint.x;
    const grabY = toDiagram(e).y - end.edge.y;
    // Where the top line on this side of the field meets it.
    const top = end.edge.y - end.place * PITCH;
    /** @type {"length" | "order" | null} */
    let mode = null;
    follow(e, {
      move: (dx, dy, ev) => {
        mode ??= end.keys.length > 1 && Math.abs(dy) > Math.abs(dx) ? "order" : "length";
        if (mode === "order") {
          const place = Math.max(0, Math.min(end.keys.length - 1, Math.round((toDiagram(ev).y - grabY - top) / PITCH)));
          liveEnds = {
            id: r.id,
            stubs: r.stubs ?? {},
            sides: r.sides ?? {},
            order: place === end.place ? (r.order ?? {}) : { ...(r.order ?? {}), [which]: orderKey(end.keys, end.place, place) },
          };
        } else {
          const x = toDiagram(ev).x - grab;
          const dir = x >= left + BOX.width / 2 ? 1 : -1;
          const edge = dir > 0 ? left + BOX.width : left;
          // On the other side, the end joins other lines, so the place it had among these doesn't apply.
          const { [which]: _, ...otherOrder } = r.order ?? {};
          liveEnds = {
            id: r.id,
            stubs: { ...(r.stubs ?? {}), [which]: clampStub((x - edge) * dir - tail) },
            sides: { ...(r.sides ?? {}), [which]: dir },
            order: dir === end.dir ? (r.order ?? {}) : otherOrder,
          };
        }
        render();
      },
      end: (dragged) => {
        const live = liveEnds;
        liveEnds = null;
        if (dragged && live) o.onEnds(r.id, live.stubs, live.sides, live.order);
        else render();
      },
    });
  }

  /** The last press on a corner, to spot a double-click (the element is redrawn between the clicks, so dblclick doesn't fire). */
  let lastCornerPress = { key: "", at: 0 };

  /** Drag a corner; a double-click removes it. @param {PointerEvent} e @param {DRelationship} r @param {number} i */
  function cornerPress(e, r, i) {
    const c0 = r.corners[i];
    const key = `${r.id}:${i}`;
    if (lastCornerPress.key === key && e.timeStamp - lastCornerPress.at < 450) {
      e.stopPropagation();
      e.preventDefault();
      lastCornerPress = { key: "", at: 0 };
      cornerSel = null;
      o.onCorners(r.id, r.corners.filter((_, j) => j !== i));
      return;
    }
    lastCornerPress = { key, at: e.timeStamp };
    cornerSel = [r.id, i];
    // With Shift held, one of the corner's two segments snaps to a multiple of 45°: 0 the one before it,
    // 1 the one after. Each new press of Shift during the drag switches to the other segment. With Ctrl
    // (or ⌘, since Ctrl-click is a right-click on a Mac) held, both segments snap.
    let side = 0;
    let snapped = false;
    let shift = e.shiftKey;
    let both = e.ctrlKey || e.metaKey;
    /** @type {Point} */
    let raw = c0;
    const place = () => {
      // Whole units, except when snapped: rounding then would bend the snapped angle slightly.
      let p = { x: Math.round(raw.x), y: Math.round(raw.y) };
      if (shift || both) {
        const ends = lastEnds.get(r.id);
        const before = i === 0 ? ends?.from.joint : r.corners[i - 1];
        const after = i === r.corners.length - 1 ? ends?.to.joint : r.corners[i + 1];
        const anchor = side === 0 ? before : after;
        const s = both && before && after ? snapBoth(before, after, raw) : anchor ? snap45(anchor, raw) : raw;
        p = { x: Math.round(s.x * 100) / 100, y: Math.round(s.y * 100) / 100 };
        if (shift && !both) snapped = true;
      }
      const corners = r.corners.map((c, j) => (j === i ? p : c));
      liveCorners = { id: r.id, corners };
      render();
    };
    const win = svg.ownerDocument.defaultView ?? window;
    /** @param {KeyboardEvent} ev */
    const keys = (ev) => {
      if (ev.key === "Control" || ev.key === "Meta") {
        both = ev.type === "keydown";
        if (liveCorners) place();
        return;
      }
      if (ev.key !== "Shift") return;
      if (ev.type === "keydown") {
        if (ev.repeat) return;
        // Pressing Shift again during the same drag switches to the other segment.
        if (snapped) side = 1 - side;
        shift = true;
      } else shift = false;
      if (liveCorners) place();
    };
    win.addEventListener("keydown", keys);
    win.addEventListener("keyup", keys);
    follow(e, {
      move: (dx, dy, ev) => {
        raw = { x: c0.x + dx, y: c0.y + dy };
        shift = ev.shiftKey;
        both = ev.ctrlKey || ev.metaKey;
        place();
      },
      end: (dragged) => {
        win.removeEventListener("keydown", keys);
        win.removeEventListener("keyup", keys);
        const live = liveCorners;
        liveCorners = null;
        if (dragged && live) o.onCorners(r.id, live.corners);
        else render();
      },
    });
  }

  // ---- Pan and zoom --------------------------------------------------------------------------------------

  /** Pointers down on the background, for panning with one and pinching with two. @type {Map<number, Point>} */
  const touches = new Map();
  let pinchStart = 0;
  let zoomStart = 1;

  svg.addEventListener("pointerdown", (e) => {
    if (e.button !== 0 && e.pointerType === "mouse") return;
    svg.focus({ preventScroll: true });
    try {
      svg.setPointerCapture(e.pointerId);
    } catch {
      // Already released.
    }
    touches.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (touches.size === 2) {
      const [a, b] = [...touches.values()];
      pinchStart = Math.hypot(a.x - b.x, a.y - b.y);
      zoomStart = zoom;
    }
    svg.classList.add("panning");
    if (o.selected()) {
      cornerSel = null;
      o.onSelect(null);
    }
  });
  svg.addEventListener("pointermove", (e) => {
    const last = touches.get(e.pointerId);
    if (!last) return;
    if (touches.size === 1) {
      panX += e.clientX - last.x;
      panY += e.clientY - last.y;
      touches.set(e.pointerId, { x: e.clientX, y: e.clientY });
      applyView();
    } else if (touches.size === 2) {
      touches.set(e.pointerId, { x: e.clientX, y: e.clientY });
      const [a, b] = [...touches.values()];
      const r = svg.getBoundingClientRect();
      if (pinchStart) zoomAt(zoomStart * (Math.hypot(a.x - b.x, a.y - b.y) / pinchStart) / zoom, (a.x + b.x) / 2 - r.left, (a.y + b.y) / 2 - r.top);
    }
  });
  /** @param {PointerEvent} e */
  const release = (e) => {
    touches.delete(e.pointerId);
    if (!touches.size) svg.classList.remove("panning");
  };
  svg.addEventListener("pointerup", release);
  svg.addEventListener("pointercancel", release);

  // The wheel scrolls the diagram (Shift: sideways); Ctrl+wheel zooms, which is also what a trackpad pinch sends.
  svg.addEventListener(
    "wheel",
    (e) => {
      e.preventDefault();
      const lines = e.deltaMode === 1 ? 16 : 1;
      if (e.ctrlKey || e.metaKey) {
        const r = svg.getBoundingClientRect();
        zoomAt(Math.exp(-e.deltaY * lines * 0.0025), e.clientX - r.left, e.clientY - r.top);
        return;
      }
      panX -= (e.shiftKey ? e.deltaY : e.deltaX) * lines;
      panY -= (e.shiftKey ? 0 : e.deltaY) * lines;
      applyView();
    },
    { passive: false },
  );

  // Ctrl-click is a right-click on a Mac; in the diagram it starts a snapped drag, not a menu.
  svg.addEventListener("contextmenu", (e) => e.preventDefault());

  svg.addEventListener("keydown", (e) => {
    if ((e.key === "Delete" || e.key === "Backspace") && cornerSel) {
      const [id, i] = cornerSel;
      const r = o.data().relationships.find((x) => x.id === id);
      if (r) o.onCorners(id, r.corners.filter((_, j) => j !== i));
      cornerSel = null;
      e.preventDefault();
    } else if (e.key in ARROWS && o.selected()?.kind === "table") {
      // The arrow keys move the selected table: a unit at a time, or further with Shift.
      const id = /** @type {{ id: string }} */ (o.selected()).id;
      const t = o.data().tables.find((x) => x.id === id);
      if (!t) return;
      const [dx, dy] = ARROWS[/** @type {keyof typeof ARROWS} */ (e.key)];
      const step = e.shiftKey ? BIG_STEP : 1;
      o.onMoveTable(id, Math.round(t.x) + dx * step, Math.round(t.y) + dy * step);
      e.preventDefault();
    } else if (e.key === "+" || e.key === "=") zoomBy(1.2);
    else if (e.key === "-") zoomBy(1 / 1.2);
    else if (e.key === "Escape") o.onSelect(null);
  });

  /** Zoom by `factor`, keeping the point (sx, sy) on screen still. @param {number} factor @param {number} sx @param {number} sy */
  function zoomAt(factor, sx, sy) {
    const next = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, zoom * factor));
    panX = sx - ((sx - panX) * next) / zoom;
    panY = sy - ((sy - panY) * next) / zoom;
    zoom = next;
    render();
    onZoom?.(zoom);
  }

  /** Zoom around the middle of the view. @param {number} factor */
  function zoomBy(factor) {
    const r = svg.getBoundingClientRect();
    zoomAt(factor, r.width / 2, r.height / 2);
  }

  /** The area the tables and corners cover, with room for lines that loop out to the right. */
  function extent() {
    const { tables: ts, relationships } = o.data();
    const xs = [...ts.flatMap((t) => [t.x - STUB, t.x + BOX.width + STUB]), ...relationships.flatMap((r) => r.corners.map((c) => c.x))];
    const ys = [...ts.flatMap((t) => [t.y, t.y + height(t)]), ...relationships.flatMap((r) => r.corners.map((c) => c.y))];
    return { x0: Math.min(...xs), x1: Math.max(...xs), y0: Math.min(...ys), y1: Math.max(...ys) };
  }

  /** Room left at the top for the zoom buttons, in screen pixels. */
  const TOP = 40;

  /**
   * Zoom and pan so every table (and corner) is in view. With `widthOnly`, fit the width (up to 100%) and
   * show the top, which suits a tall diagram in a narrow pane: the rest is a scroll away.
   */
  function fit(widthOnly = false) {
    if (!o.data().tables.length) return;
    const { x0, x1, y0, y1 } = extent();
    const r = svg.getBoundingClientRect();
    const w = r.width || 320;
    const h = r.height || 360;
    const margin = 12;
    const byWidth = (w - margin * 2) / (x1 - x0);
    zoom = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, widthOnly ? Math.min(byWidth, 1) : Math.min(byWidth, (h - TOP - margin) / (y1 - y0), 1.25)));
    panX = (w - (x1 - x0) * zoom) / 2 - x0 * zoom;
    panY = widthOnly ? TOP - y0 * zoom : TOP + (h - TOP - margin - (y1 - y0) * zoom) / 2 - y0 * zoom;
    render();
    onZoom?.(zoom);
  }

  /** Back to 100%, keeping the middle of the view still. */
  const actualSize = () => zoomBy(1 / zoom);

  /** @type {((zoom: number) => void) | undefined} */
  let onZoom;

  return {
    element: svg,
    render,
    fit,
    zoomBy,
    actualSize,
    /** @param {(zoom: number) => void} fn */
    onZoom: (fn) => (onZoom = fn),
    /** Scroll so a table is in view, without changing the zoom. @param {string} id */
    reveal(id) {
      const t = tables().find((x) => x.id === id);
      if (!t) return;
      const r = svg.getBoundingClientRect();
      const left = t.x * zoom + panX;
      const top = t.y * zoom + panY;
      if (left < 0 || top < 0 || left + BOX.width * zoom > r.width || top + height(t) * zoom > r.height) {
        panX = r.width / 2 - (t.x + BOX.width / 2) * zoom;
        panY = Math.max(10, r.height / 2 - (t.y + height(t) / 2) * zoom);
        render();
      }
    },
  };
}

/** Short type names for the boxes. @param {string} type */
const shortType = (type) => {
  const t = type
    .replace(/^character varying/, "varchar")
    .replace(/^character\b/, "char")
    .replace(/ without time zone$/, "")
    .replace(/^timestamp with time zone$/, "timestamptz")
    .replace(/^time with time zone$/, "timetz");
  const short = /** @type {Record<string, string>} */ ({ "double precision": "double", integer: "int", boolean: "bool" })[t] ?? t;
  return clip(short, 14);
};
