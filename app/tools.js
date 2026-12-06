// DataClerk web app – the everyday data tools, on the device. A table = {name, columns: [..], rows: [{col: value}]}.
// Plain functions (no screen code) so they can be tested on their own.

export const MAX_ROWS = 200000;

// ------------------------------------------------------------------ values
export function toNumber(v) {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "number") return isFinite(v) ? v : null;
  if (v instanceof Date) return null;
  let t = String(v).trim().replace(/GH[S¢₵]|GHS|cedis?|,|\s/gi, "");
  let sign = 1;
  if (/^\(.*\)$/.test(t)) { sign = -1; t = t.slice(1, -1); }
  if (/(DR|CR)$/i.test(t)) { if (/DR$/i.test(t)) sign = -sign; t = t.slice(0, -2); }
  if (t.endsWith("-")) { sign = -sign; t = t.slice(0, -1); }
  if (!/^[-+]?\d*\.?\d+(e[-+]?\d+)?$/i.test(t)) return null;
  return sign * parseFloat(t);
}

const MONTHS = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11 };
export function toDate(v) {
  if (v === null || v === undefined || v === "") return null;
  if (v instanceof Date) return isNaN(v) ? null : v;
  if (typeof v === "number") {                        // an Excel day number
    if (v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 864e5));
    return null;
  }
  const t = String(v).trim();
  let m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return utc(+m[1], +m[2] - 1, +m[3]);
  m = t.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})/);                     // day first, as in Ghana
  if (m) return utc(year(+m[3]), +m[2] - 1, +m[1]);
  m = t.match(/^(\d{1,2})[\s\-]([A-Za-z]{3,9})[\s\-,]*(\d{2,4})/);
  if (m) { const mon = MONTHS[m[2].toLowerCase().slice(0, 3)]; if (mon !== undefined) return utc(year(+m[3]), mon, +m[1]); }
  m = t.match(/^([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(\d{4})/);
  if (m) { const mon = MONTHS[m[1].toLowerCase().slice(0, 3)]; if (mon !== undefined) return utc(+m[3], mon, +m[2]); }
  return null;
}
const year = (y) => (y < 100 ? 2000 + y : y);
const utc = (y, mo, d) => { const x = new Date(Date.UTC(y, mo, d)); return x.getUTCMonth() === mo ? x : null; };
export const iso = (d) => (d ? d.toISOString().slice(0, 10) : "");
export const text = (v) => (v === null || v === undefined ? "" : v instanceof Date ? iso(v) : String(v)).trim();
export const blank = (v) => text(v) === "";
const norm = (v) => text(v).toLowerCase().replace(/\s+/g, " ");
export const r2 = (x) => Math.round((x + Number.EPSILON) * 100) / 100;

// ------------------------------------------------------------------ guessing columns
const is = (re) => (c) => re.test(c);
export function guess(columns, kind) {
  const tests = {
    date: is(/date|^day$|posted|value\s*date|trans.*date|time/i),
    amount: is(/^amount|amount$|value|^amt|total|ghs|cedi|sum/i),
    in: (c) => /money\s*in|credit|^cr$|deposit|receipt|paid\s*in|inflow/i.test(c) && !/no\.?$|number|\bid$|date/i.test(c),
    out: (c) => /money\s*out|debit|^dr$|withdraw|payment|paid\s*out|outflow/i.test(c) && !/no\.?$|number|\bid$|date/i.test(c),
    ref: is(/ref|cheque|chq|transaction\s*id|trans.*id|receipt\s*no|voucher|^id$|financial\s*transaction/i),
    text: is(/desc|narration|details|particular|memo|remark|name|from|to\b/i),
    balance: is(/balance|bal\b/i),
    key: is(/id$|code|no\.?$|number|account|staff|customer|item|line|name/i),
    status: is(/status|state/i),
    fee: is(/fee|charge|e-?levy|levy|tax/i),
    phone: is(/phone|mobile|tel|msisdn|momo/i),
    email: is(/e-?mail/i),
    card: is(/ghana\s*card|national\s*id|nia|card\s*(no|number)|^gha/i),
  };
  return columns.find(tests[kind]) || "";
}

// ------------------------------------------------------------------ Check & Fix
export const GHANA_CARD = /^GHA-\d{9}-\d$/;
export function fixPhone(v) {
  let t = text(v).replace(/[\s\-().]/g, "");
  if (!t) return "";
  if (/^\+?233\d{9}$/.test(t)) t = "0" + t.replace(/^\+?233/, "");
  if (/^\d{9}$/.test(t) && /^[2-5]/.test(t)) t = "0" + t;
  return t;
}
export const phoneOk = (v) => /^0[2-5]\d{8}$/.test(fixPhone(v));
export const emailOk = (v) => /^[^\s@,;]+@[^\s@,;]+\.[A-Za-z]{2,}$/.test(text(v));
export function fixCard(v) {
  const t = text(v).toUpperCase().replace(/\s+/g, "");
  const m = t.match(/^GHA-?(\d{9})-?(\d)$/);
  return m ? `GHA-${m[1]}-${m[2]}` : t;
}
const properCase = (v) => text(v).toLowerCase().replace(/(^|[\s'\-])(\p{L})/gu, (_m, a, b) => a + b.toUpperCase());

export function columnKind(table, column) {
  if (/e-?mail/i.test(column)) return "email";
  if (/phone|mobile|tel\b|msisdn|contact\s*(no|number)/i.test(column)) return "phone";
  if (/ghana\s*card|national\s*id|^nia|^gha/i.test(column)) return "card";
  if (/date|dob|birth|joined|expiry|start|end/i.test(column)) return "date";
  if (/name$|^name|surname|first\s*name|other\s*names/i.test(column)) return "name";
  const values = table.rows.map((r) => r[column]).filter((v) => !blank(v)).slice(0, 300);
  if (values.length && values.filter((v) => toNumber(v) !== null).length / values.length > 0.9) return "number";
  return "text";
}

/** Look at every column; with fixes, return a cleaned copy. */
export function checkAndFix(table, fixes = {}) {
  const kinds = Object.fromEntries(table.columns.map((c) => [c, columnKind(table, c)]));
  const report = table.columns.map((c) => ({ column: c, kind: kinds[c], blank: 0, wrong: 0, fixed: 0, examples: [] }));
  const byColumn = Object.fromEntries(report.map((r) => [r.column, r]));
  const seen = new Map();
  let duplicates = 0, emptyRows = 0;
  const out = [];
  for (const [i, original] of table.rows.entries()) {
    const row = { ...original };
    if (table.columns.every((c) => blank(row[c]))) { emptyRows++; if (fixes.dropEmpty) continue; }
    const problems = [];
    for (const c of table.columns) {
      const info = byColumn[c];
      let v = row[c];
      if (fixes.trim && typeof v === "string") {
        const t = v.replace(/\s+/g, " ").trim();
        if (t !== v) { info.fixed++; v = t; }
      }
      if (blank(v)) { info.blank++; row[c] = v; continue; }
      let ok = true;
      if (info.kind === "phone") {
        if (fixes.phones) { const f = fixPhone(v); if (f !== text(v)) { info.fixed++; v = f; } }
        ok = phoneOk(v);
      } else if (info.kind === "email") {
        if (fixes.trim) { const f = text(v).toLowerCase(); if (f !== v) { v = f; } }
        ok = emailOk(v);
      } else if (info.kind === "card") {
        if (fixes.cards) { const f = fixCard(v); if (f !== text(v)) { info.fixed++; v = f; } }
        ok = GHANA_CARD.test(text(v).toUpperCase());
      } else if (info.kind === "date") {
        const d = toDate(v);
        ok = !!d;
        if (d && fixes.dates && !(v instanceof Date) && iso(d) !== text(v)) { info.fixed++; v = iso(d); }
      } else if (info.kind === "number") {
        ok = toNumber(v) !== null;
      } else if (info.kind === "name" && fixes.names) {
        const f = properCase(v);
        if (f !== text(v)) { info.fixed++; v = f; }
      }
      if (!ok) {
        info.wrong++;
        if (info.examples.length < 3) info.examples.push(text(v));
        problems.push(`${c}: ${info.kind === "card" ? "not a Ghana Card number" : info.kind === "phone" ? "not a Ghana phone number" : "not a valid " + info.kind}`);
      }
      row[c] = v;
    }
    const key = table.columns.map((c) => norm(row[c])).join("\u0001");
    if (seen.has(key)) {
      duplicates++;
      if (fixes.dropDuplicates) continue;
      problems.push(`Same as row ${seen.get(key)}`);
    } else seen.set(key, i + 2);
    row["Problems"] = problems.join("; ");
    out.push(row);
  }
  const cells = table.rows.length * table.columns.length || 1;
  const wrong = report.reduce((t, r) => t + r.wrong, 0), blanks = report.reduce((t, r) => t + r.blank, 0);
  const score = Math.max(0, Math.round(100 - (wrong * 100 / cells) * 3 - (blanks * 100 / cells) - (duplicates * 100 / (table.rows.length || 1))));
  return { report, duplicates, emptyRows, score, rowsWithProblems: out.filter((r) => r.Problems).length,
           table: { name: table.name + " - checked", columns: [...table.columns, "Problems"], rows: out } };
}

// ------------------------------------------------------------------ Find Duplicates
function similarity(a, b) {                       // Jaro-Winkler
  if (a === b) return 1;
  const range = Math.max(Math.floor(Math.max(a.length, b.length) / 2) - 1, 0);
  const am = new Array(a.length).fill(false), bm = new Array(b.length).fill(false);
  let matches = 0;
  for (let i = 0; i < a.length; i++) {
    for (let j = Math.max(0, i - range); j < Math.min(b.length, i + range + 1); j++) {
      if (!bm[j] && a[i] === b[j]) { am[i] = bm[j] = true; matches++; break; }
    }
  }
  if (!matches) return 0;
  let t = 0, k = 0;
  for (let i = 0; i < a.length; i++) if (am[i]) { while (!bm[k]) k++; if (a[i] !== b[k]) t++; k++; }
  const jaro = (matches / a.length + matches / b.length + (matches - t / 2) / matches) / 3;
  let prefix = 0;
  while (prefix < 4 && a[prefix] === b[prefix]) prefix++;
  return jaro + prefix * 0.1 * (1 - jaro);
}
const nameKey = (v) => norm(v).replace(/[^\p{L}\p{N} ]/gu, "").split(" ").filter(Boolean).sort().join(" ");

export function findDuplicates(table, columns, similar = false, threshold = 0.92) {
  if (!columns.length) throw new Error("Choose the column(s) that should be the same, e.g. Ghana Card or Name.");
  const keyOf = (row) => columns.map((c) => {
    const k = columnKind(table, c);
    return k === "phone" ? fixPhone(row[c]) : k === "card" ? fixCard(row[c]) : similar ? nameKey(row[c]) : norm(row[c]);
  });
  const parent = table.rows.map((_r, i) => i);
  const find = (i) => (parent[i] === i ? i : (parent[i] = find(parent[i])));
  const union = (a, b) => { parent[find(a)] = find(b); };
  const keys = table.rows.map(keyOf);
  const exact = new Map();
  keys.forEach((k, i) => {
    if (k.every((x) => !x)) return;
    const joined = k.join("\u0001");
    if (exact.has(joined)) union(i, exact.get(joined)); else exact.set(joined, i);
  });
  if (similar) {
    const blocks = new Map();                               // compare only within the same first letters
    [...exact.values()].forEach((i) => {
      const block = keys[i].map((x) => x.slice(0, 1)).join("|");
      (blocks.get(block) || blocks.set(block, []).get(block)).push(i);
    });
    for (const members of blocks.values()) {
      if (members.length > 3000) continue;
      for (let a = 0; a < members.length; a++) for (let b = a + 1; b < members.length; b++) {
        const x = keys[members[a]], y = keys[members[b]];
        if (x.every((v, n) => v && y[n] && similarity(v, y[n]) >= threshold)) union(members[a], members[b]);
      }
    }
  }
  const groups = new Map();
  table.rows.forEach((_r, i) => { const g = find(i); (groups.get(g) || groups.set(g, []).get(g)).push(i); });
  const real = [...groups.values()].filter((g) => g.length > 1).sort((a, b) => a[0] - b[0]);
  const rows = [];
  real.forEach((g, n) => g.forEach((i) => rows.push({ "Duplicate Group": n + 1, "Row in File": i + 2, ...table.rows[i] })));
  return { groups: real.length, extra: real.reduce((t, g) => t + g.length - 1, 0),
           table: { name: table.name + " - duplicates", columns: ["Duplicate Group", "Row in File", ...table.columns], rows },
           keep: { name: table.name + " - one of each", columns: table.columns,
                   rows: table.rows.filter((_r, i) => { const g = groups.get(find(i)); return g[0] === i; }) } };
}

// ------------------------------------------------------------------ Filter, Summarise
export const OPS = [["is", "is"], ["not", "is not"], ["contains", "contains"], ["gt", "more than"], ["lt", "less than"],
  ["between", "between"], ["blank", "is blank"], ["filled", "is not blank"], ["after", "after (date)"], ["before", "before (date)"]];
export function filterRows(table, conditions, any = false) {
  const test = (row, { column, op, value, value2 }) => {
    const v = row[column];
    switch (op) {
      case "is": return norm(v) === norm(value);
      case "not": return norm(v) !== norm(value);
      case "contains": return norm(v).includes(norm(value));
      case "gt": return toNumber(v) !== null && toNumber(v) > toNumber(value);
      case "lt": return toNumber(v) !== null && toNumber(v) < toNumber(value);
      case "between": { const n = toNumber(v); return n !== null && n >= toNumber(value) && n <= toNumber(value2); }
      case "blank": return blank(v);
      case "filled": return !blank(v);
      case "after": { const d = toDate(v), x = toDate(value); return !!(d && x && d > x); }
      case "before": { const d = toDate(v), x = toDate(value); return !!(d && x && d < x); }
      default: return true;
    }
  };
  const used = conditions.filter((c) => c.column && c.op);
  const rows = table.rows.filter((r) => (any ? used.some((c) => test(r, c)) : used.every((c) => test(r, c))));
  return { name: table.name + " - filtered", columns: table.columns, rows };
}

export const CALCS = [["sum", "Total"], ["mean", "Average"], ["count", "Count"], ["max", "Largest"], ["min", "Smallest"]];
export const PERIODS = [["", "—"], ["month", "Month"], ["quarter", "Quarter"], ["year", "Year"]];
export function summarise(table, { by = [], value = "", calc = "sum", dateColumn = "", period = "" }) {
  const groups = new Map();
  for (const row of table.rows) {
    const parts = by.map((c) => text(row[c]) || "(blank)");
    if (period && dateColumn) {
      const d = toDate(row[dateColumn]);
      parts.push(!d ? "(no date)" : period === "year" ? String(d.getUTCFullYear())
        : period === "quarter" ? `${d.getUTCFullYear()}-Q${Math.floor(d.getUTCMonth() / 3) + 1}` : iso(d).slice(0, 7));
    }
    const key = parts.join("\u0001");
    const g = groups.get(key) || groups.set(key, { parts, values: [], count: 0 }).get(key);
    g.count++;
    const n = toNumber(row[value]);
    if (n !== null) g.values.push(n);
  }
  const label = (CALCS.find(([k]) => k === calc) || ["", "Total"])[1] + (value && calc !== "count" ? " " + value : "");
  const columns = [...by, ...(period && dateColumn ? [period[0].toUpperCase() + period.slice(1)] : []), ...(calc === "count" || !value ? [] : [label]), "Rows"];
  const rows = [...groups.values()].map((g) => {
    const row = {};
    columns.slice(0, g.parts.length).forEach((c, i) => (row[c] = g.parts[i]));
    if (value && calc !== "count") {
      const v = g.values;
      row[label] = !v.length ? null : calc === "sum" ? r2(v.reduce((a, b) => a + b, 0)) : calc === "mean" ? r2(v.reduce((a, b) => a + b, 0) / v.length)
        : calc === "max" ? Math.max(...v) : Math.min(...v);
    }
    row.Rows = g.count;
    return row;
  });
  const measure = value && calc !== "count" ? label : "Rows";
  if (period && dateColumn && !by.length) rows.sort((a, b) => String(a[columns[0]]).localeCompare(String(b[columns[0]])));
  else rows.sort((a, b) => (b[measure] ?? -Infinity) - (a[measure] ?? -Infinity));
  return { name: table.name + " - summary", columns, rows, measure };
}

// ------------------------------------------------------------------ Look Up, Stack, Split, Protect
export function lookUp(main, mainKey, other, otherKey, bring) {
  const index = new Map();
  let repeated = 0;
  for (const r of other.rows) {
    const k = norm(r[otherKey]);
    if (!k) continue;
    if (index.has(k)) repeated++; else index.set(k, r);
  }
  const names = bring.map((c) => (main.columns.includes(c) ? `${c} (looked up)` : c));
  let found = 0;
  const rows = main.rows.map((r) => {
    const hit = index.get(norm(r[mainKey]));
    if (hit) found++;
    const out = { ...r };
    bring.forEach((c, i) => (out[names[i]] = hit ? hit[c] : ""));
    out["Found"] = hit ? "Yes" : "No";
    return out;
  });
  return { found, missing: main.rows.length - found, repeated,
           table: { name: main.name + " - looked up", columns: [...main.columns, ...names, "Found"], rows } };
}

export function stack(tables) {
  const columns = [];
  for (const t of tables) for (const c of t.columns) if (!columns.includes(c)) columns.push(c);
  const rows = tables.flatMap((t) => t.rows.map((r) => ({ Source: t.name, ...r })));
  return { name: "Stacked", columns: ["Source", ...columns], rows };
}

export function split(table, column) {
  const parts = new Map();
  for (const r of table.rows) {
    const k = text(r[column]) || "(blank)";
    (parts.get(k) || parts.set(k, []).get(k)).push(r);
  }
  return [...parts.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([k, rows]) => ({ name: k, columns: table.columns, rows }));
}

export function protect(table, mask = [], remove = []) {
  const keep = table.columns.filter((c) => !remove.includes(c));
  const hide = (v) => { const t = text(v); return t.length <= 3 ? "***" : "*".repeat(Math.min(t.length - 3, 12)) + t.slice(-3); };
  return { name: table.name + " - protected", columns: keep,
           rows: table.rows.map((r) => Object.fromEntries(keep.map((c) => [c, mask.includes(c) && !blank(r[c]) ? hide(r[c]) : r[c]]))) };
}

// ------------------------------------------------------------------ Reconcile Amounts / Budget vs Actual
export function reconcile(a, aKey, aAmount, b, bKey, bAmount, tolerance = 0.01, labels = ["List A", "List B"]) {
  const totals = (t, key, amount) => {
    const m = new Map();
    for (const r of t.rows) {
      const k = text(r[key]);
      if (!k) continue;
      const e = m.get(norm(k)) || m.set(norm(k), { key: k, amount: 0, rows: 0 }).get(norm(k));
      e.amount += toNumber(r[amount]) || 0; e.rows++;
    }
    return m;
  };
  const ma = totals(a, aKey, aAmount), mb = totals(b, bKey, bAmount);
  const keys = [...new Set([...ma.keys(), ...mb.keys()])];
  const [la, lb] = labels;
  const rows = keys.map((k) => {
    const x = ma.get(k), y = mb.get(k);
    const av = x ? r2(x.amount) : null, bv = y ? r2(y.amount) : null;
    const diff = r2((bv ?? 0) - (av ?? 0));
    const status = !x ? `Only in ${lb}` : !y ? `Only in ${la}` : Math.abs(diff) <= tolerance ? "Matched" : diff < 0 ? `${lb} is less` : `${lb} is more`;
    return { Key: (x || y).key, [la]: av, [lb]: bv, Difference: diff,
             "Difference %": av ? r2((diff / Math.abs(av)) * 100) : null, Status: status };
  }).sort((p, q) => (p.Status === "Matched") - (q.Status === "Matched") || Math.abs(q.Difference) - Math.abs(p.Difference));
  const count = (s) => rows.filter((r) => r.Status === s).length;
  return { matched: count("Matched"), different: rows.filter((r) => /less|more/.test(r.Status)).length,
           onlyA: count(`Only in ${la}`), onlyB: count(`Only in ${lb}`),
           totalA: r2([...ma.values()].reduce((t, e) => t + e.amount, 0)), totalB: r2([...mb.values()].reduce((t, e) => t + e.amount, 0)),
           table: { name: "Reconciliation", columns: ["Key", la, lb, "Difference", "Difference %", "Status"], rows } };
}

// ------------------------------------------------------------------ Bank & MoMo reconciliation (basic)
/** side: {table, date, amount | in + out, ref, text, status} → lines with signed amounts (money in +). */
export function lines(side, label, reverse = false) {
  const out = [], failed = [];
  side.table.rows.forEach((r, i) => {
    if (side.status && /fail|pending|reversed|declined|cancel/i.test(text(r[side.status]))) { failed.push({ ...r }); return; }
    const description = side.text ? text(r[side.text]) : "";
    if (/^(balance\s*(b\/?f|brought|c\/?f|carried)|opening\s*balance|closing\s*balance|b\/f|c\/f)/i.test(description)) return;
    let amount = side.amount ? toNumber(r[side.amount]) : (toNumber(r[side.in]) || 0) - Math.abs(toNumber(r[side.out]) || 0);
    if (amount === null || amount === 0) return;
    if (reverse) amount = -amount;
    out.push({ side: label, row: i + 2, date: toDate(r[side.date]), amount: r2(amount), cents: Math.round(amount * 100),
               ref: side.ref ? text(r[side.ref]).replace(/\s+/g, "").toLowerCase() : "", description, matched: null });
  });
  return { lines: out, failed };
}

export function bankRec(book, bank, { window = 7, bookBalance = null, bankBalance = null } = {}) {
  const B = lines(book, "Cash book"), S = lines(bank, "Statement");
  let pairs = 0;
  const pair = (x, y, how) => { x.matched = y.matched = how; x.with = y.row; y.with = x.row; pairs++; };
  // 1: same reference and same amount
  const byRef = new Map();
  S.lines.forEach((s) => { if (s.ref) (byRef.get(s.ref + "|" + s.cents) || byRef.set(s.ref + "|" + s.cents, []).get(s.ref + "|" + s.cents)).push(s); });
  for (const b of B.lines) {
    if (!b.ref) continue;
    const hit = (byRef.get(b.ref + "|" + b.cents) || []).find((s) => !s.matched);
    if (hit) pair(b, hit, "Same reference and amount");
  }
  // 2: same amount, dates close – closest date first
  const byCents = new Map();
  S.lines.forEach((s) => { if (!s.matched) (byCents.get(s.cents) || byCents.set(s.cents, []).get(s.cents)).push(s); });
  const open = B.lines.filter((b) => !b.matched).sort((x, y) => (x.date || 0) - (y.date || 0));
  for (const b of open) {
    const options = (byCents.get(b.cents) || []).filter((s) => !s.matched)
      .map((s) => ({ s, gap: b.date && s.date ? Math.abs(s.date - b.date) / 864e5 : window }))
      .filter((o) => o.gap <= window).sort((p, q) => p.gap - q.gap);
    if (options.length) pair(b, options[0].s, "Same amount, close dates");
  }
  // 3: one line on one side = 2 or 3 lines on the other (a deposit of several receipts, a split payment)
  const grouped = (singles, many, how) => {
    for (const one of singles.filter((x) => !x.matched)) {
      const near = many.filter((m) => !m.matched && Math.sign(m.amount) === Math.sign(one.amount)
        && (!one.date || !m.date || Math.abs(m.date - one.date) / 864e5 <= window))
        .sort((p, q) => Math.abs((p.date || 0) - (one.date || 0)) - Math.abs((q.date || 0) - (one.date || 0))).slice(0, 12);
      let found = null;
      for (let i = 0; i < near.length && !found; i++) for (let j = i + 1; j < near.length && !found; j++) {
        if (near[i].cents + near[j].cents === one.cents) found = [near[i], near[j]];
        for (let k = j + 1; k < near.length && !found; k++)
          if (near[i].cents + near[j].cents + near[k].cents === one.cents) found = [near[i], near[j], near[k]];
      }
      if (found) { one.matched = how; one.with = found.map((f) => f.row).join(", "); found.forEach((f) => { f.matched = how; f.with = one.row; }); pairs++; }
    }
  };
  grouped(S.lines, B.lines, "Several cash book lines = one statement line");
  grouped(B.lines, S.lines, "One cash book line = several statement lines");
  const sum = (xs) => r2(xs.reduce((t, x) => t + x.amount, 0));
  const unBook = B.lines.filter((b) => !b.matched), unBank = S.lines.filter((s) => !s.matched);
  const inTransit = unBook.filter((b) => b.amount > 0), unpresented = unBook.filter((b) => b.amount < 0);
  const bankCredits = unBank.filter((s) => s.amount > 0), bankDebits = unBank.filter((s) => s.amount < 0);
  const statement = { inTransit: sum(inTransit), unpresented: sum(unpresented), bankCredits: sum(bankCredits), bankDebits: sum(bankDebits) };
  if (bookBalance !== null && bankBalance !== null) {
    statement.adjustedBank = r2(bankBalance + statement.inTransit + statement.unpresented);
    statement.adjustedBook = r2(bookBalance + statement.bankCredits + statement.bankDebits);
    statement.unexplained = r2(statement.adjustedBank - statement.adjustedBook);
  }
  const row = (x, category) => ({ Item: category, Date: iso(x.date), Amount: x.amount, Description: x.description, Reference: x.ref,
                                  Side: x.side, "Row in File": x.row });
  const openItems = [...inTransit.map((x) => row(x, "Lodgement not on statement")),
    ...unpresented.map((x) => row(x, "Payment not on statement")),
    ...bankCredits.map((x) => row(x, "Statement only – money in")),
    ...bankDebits.map((x) => row(x, "Statement only – money out"))];
  const matched = B.lines.filter((b) => b.matched).map((b) => ({ "Cash book row": b.row, "Statement row": b.with, Date: iso(b.date),
    Amount: b.amount, Reference: b.ref, Description: b.description, "How": b.matched }));
  return { pairs, bookLines: B.lines.length, bankLines: S.lines.length, failed: [...B.failed, ...S.failed].length, statement,
           open: { name: "Open items", columns: ["Item", "Date", "Amount", "Description", "Reference", "Side", "Row in File"], rows: openItems },
           matched: { name: "Matched", columns: ["Cash book row", "Statement row", "Date", "Amount", "Reference", "Description", "How"], rows: matched } };
}

// ------------------------------------------------------------------ mobile money statements (MTN, Telecel, AT)
export function isMomo(table) {
  const c = table.columns.join(" | ");
  return /transaction\s*(type|id)/i.test(c) && /(from|to)\s*(account|name|number)|fee|e-?levy|momo|wallet/i.test(c);
}
const IN_WORDS = /receiv|deposit|cash\s*in|credit|incoming|refund|reversal\s*in|payment\s*from/i;
const OUT_WORDS = /sent|send|transfer|withdraw|cash\s*out|payment|bill|airtime|purchase|debit|merchant|outgoing/i;

/** A MoMo statement → Date, Transaction ID, Description, Money In, Money Out, Balance (failed ones left out). */
export function fromMomo(table) {
  const col = (re) => table.columns.find((c) => re.test(c)) || "";
  const date = col(/date|time/i), id = col(/transaction\s*id|trans.*id|reference|ref/i), type = col(/transaction\s*type|type|description|details/i);
  const amount = col(/^amount|amount/i), fee = col(/fee|charge/i), levy = col(/e-?levy|levy/i), status = col(/status/i);
  const balance = col(/balance/i), from = col(/from\s*name|sender/i), to = col(/to\s*name|recipient|receiver/i);
  const rows = [], failed = [];
  for (const r of table.rows) {
    if (status && /fail|pending|declin|cancel|revers/i.test(text(r[status]))) { failed.push(r); continue; }
    let value = toNumber(r[amount]);
    if (value === null || value === 0) continue;
    let incoming = value > 0;
    const kind = text(r[type]);
    if (value > 0 && kind) incoming = IN_WORDS.test(kind) ? true : OUT_WORDS.test(kind) ? false : incoming;
    value = Math.abs(value);
    const who = incoming ? text(r[from]) : text(r[to]);
    rows.push({ Date: r[date], "Transaction ID": text(r[id]), Description: [kind, who].filter(Boolean).join(" – "),
                "Money In": incoming ? value : "", "Money Out": incoming ? "" : value, Balance: balance ? r[balance] : "" });
    for (const [c, label] of [[fee, "MoMo fee"], [levy, "E-Levy"]]) {
      const f = c ? toNumber(r[c]) : null;
      if (f) rows.push({ Date: r[date], "Transaction ID": "", Description: `${label} (transaction ${text(r[id])})`,
                         "Money In": "", "Money Out": Math.abs(f), Balance: "" });
    }
  }
  return { failed: failed.length, table: { name: table.name + " (as a statement)",
           columns: ["Date", "Transaction ID", "Description", "Money In", "Money Out", "Balance"], rows } };
}
