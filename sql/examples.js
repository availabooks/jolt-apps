// @ts-check

/**
 * Starter queries. Each one uses the data model's own tables and columns when they suit it (numbers to
 * add up, text to group by, a relationship to join along, a date to order by), and small made-up data
 * from a VALUES list otherwise, so every example runs.
 *
 * @typedef {import("./prompt.js").PromptModel} PromptModel
 * @typedef {import("./prompt.js").PromptTable} PromptTable
 * @typedef {{ title: string, sql: (m: PromptModel) => string }} Example
 */

const NUMERIC = ["integer", "bigint", "numeric", "double precision"];

/** A table with a column of numbers that isn't a key or a reference, and maybe a column of text to group by. @param {PromptModel} m */
function measureTable(m) {
  for (const t of m.tables) {
    const num = t.columns.find((c) => NUMERIC.includes(c.type) && !c.key && !c.refs && !/_id$/.test(c.name));
    if (num) return { t, num: num.name, group: t.columns.find((c) => c.type === "text" && !c.key)?.name ?? null };
  }
  return null;
}

const DEMO = `-- Made-up sales, for trying SQL before your tables are in the data model
WITH sales (region, product, amount) AS (
  VALUES ('North', 'Apples', 120.50), ('North', 'Pears', 80.00), ('South', 'Apples', 200.25),
         ('South', 'Pears', 45.75), ('West', 'Apples', 99.99)
)`;

/** @type {Example[]} */
export const EXAMPLES = [
  {
    title: "Rows in each table",
    sql: (m) =>
      m.tables.length
        ? `-- How many rows each table in the data model has\n${m.tables.map((t) => `SELECT '${t.name}' AS table_name, count(*) AS row_count FROM ${t.name}`).join("\nUNION ALL\n")}\nORDER BY row_count DESC;\n`
        : `${DEMO}\nSELECT count(*) AS row_count FROM sales;\n`,
  },
  {
    title: "Top 10 rows",
    sql: (m) => {
      const p = measureTable(m);
      return p
        ? `-- The 10 rows of ${p.t.name} with the largest ${p.num}\nSELECT *\nFROM ${p.t.name}\nORDER BY ${p.num} DESC NULLS LAST\nLIMIT 10;\n`
        : `${DEMO}\nSELECT *\nFROM sales\nORDER BY amount DESC\nLIMIT 10;\n`;
    },
  },
  {
    title: "Totals by group (GROUP BY)",
    sql: (m) => {
      const p = measureTable(m);
      if (!p?.group) {
        return `${DEMO}\n-- One row per region: how many sales, their total and their average\nSELECT region,\n       count(*) AS sales,\n       sum(amount) AS total_amount,\n       round(avg(amount), 2) AS average_amount\nFROM sales\nGROUP BY region\nORDER BY total_amount DESC;\n`;
      }
      return `-- One row per ${p.group}: how many rows, and the total and average ${p.num}
SELECT ${p.group},
       count(*) AS row_count,
       round(sum(${p.num})::numeric, 2) AS total_${p.num},
       round(avg(${p.num})::numeric, 2) AS average_${p.num}
FROM ${p.t.name}
GROUP BY ${p.group}
ORDER BY total_${p.num} DESC NULLS LAST;
`;
    },
  },
  {
    title: "Join two related tables",
    sql: (m) => {
      for (const child of m.tables) {
        const fk = child.columns.find((c) => c.refs);
        if (!fk) continue;
        const [parentName, parentKey] = fk.refs.split(".");
        const parent = m.tables.find((t) => t.name === parentName);
        if (!parent) continue;
        const label = parent.columns.find((c) => c.type === "text" && !c.key)?.name;
        const shown = [`p.${parentKey}`, ...(label ? [`p.${label}`] : [])];
        return `-- Each ${parent.name} row with how many ${child.name} rows refer to it.
-- LEFT JOIN keeps ${parent.name} rows that have none (they count 0).
SELECT ${shown.join(", ")},
       count(c.${fk.name}) AS ${child.name}_count
FROM ${parent.name} AS p
LEFT JOIN ${child.name} AS c ON c.${fk.name} = p.${parentKey}
GROUP BY ${shown.join(", ")}
ORDER BY ${child.name}_count DESC;
`;
      }
      return `-- No relationships in the data model yet, so this joins two made-up tables
WITH regions (region_id, region) AS (VALUES (1, 'North'), (2, 'South'), (3, 'West')),
     sales (sale_id, region_id, amount) AS (VALUES (1, 1, 120.50), (2, 1, 80.00), (3, 2, 200.25))
SELECT r.region, count(s.sale_id) AS sales, coalesce(sum(s.amount), 0) AS total_amount
FROM regions AS r
LEFT JOIN sales AS s ON s.region_id = r.region_id
GROUP BY r.region
ORDER BY total_amount DESC;
`;
    },
  },
  {
    title: "Running total (window function)",
    sql: (m) => {
      for (const t of m.tables) {
        const date = t.columns.find((c) => c.type === "date" || c.type === "timestamp");
        const num = t.columns.find((c) => NUMERIC.includes(c.type) && !c.key && !c.refs && !/_id$/.test(c.name));
        if (!date || !num) continue;
        return `-- ${num.name} added up over time, in order of ${date.name}
SELECT ${date.name},
       ${num.name},
       sum(${num.name}) OVER (ORDER BY ${date.name} ROWS UNBOUNDED PRECEDING) AS running_total
FROM ${t.name}
WHERE ${date.name} IS NOT NULL
ORDER BY ${date.name};
`;
      }
      return `-- Made-up daily sales, added up over time
WITH daily (day, amount) AS (
  VALUES (DATE '2024-01-01', 100), (DATE '2024-01-02', 150), (DATE '2024-01-03', 80), (DATE '2024-01-04', 220)
)
SELECT day, amount,
       sum(amount) OVER (ORDER BY day) AS running_total
FROM daily
ORDER BY day;
`;
    },
  },
];
