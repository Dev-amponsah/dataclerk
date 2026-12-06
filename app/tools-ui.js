// DataClerk web app – the Tools screen: open a file, set a few options, see the result, save or share it.
import * as T from "./tools.js";

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = (t) => String(t ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const fmt = (v) => (v === null || v === undefined ? "" : v instanceof Date ? T.iso(v)
  : typeof v === "number" ? (Number.isInteger(v) ? v.toLocaleString("en-GB") : v.toLocaleString("en-GB", { minimumFractionDigits: 2, maximumFractionDigits: 2 })) : String(v));
const money = (v) => (Number(v) || 0).toLocaleString("en-GB", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

let ctx = null;    // {deliver, canSave, toast, cleanName}

// ------------------------------------------------------------------ reading files
export async function readTables(file) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  const book = window.XLSX.read(bytes, { type: "array", cellDates: true, raw: false, dense: false });
  const stem = file.name.replace(/\.[^.]+$/, "");
  return book.SheetNames.filter((s) => s.toLowerCase() !== "about").map((sheet) => {
    const rows = window.XLSX.utils.sheet_to_json(book.Sheets[sheet], { defval: "", raw: true });
    if (rows.length > T.MAX_ROWS) throw new Error(`${file.name} has ${rows.length.toLocaleString()} rows – too many for a phone. Use the Windows app.`);
    const columns = [];
    rows.forEach((r) => Object.keys(r).forEach((k) => !columns.includes(k) && columns.push(k)));
    return { name: book.SheetNames.length > 1 ? `${stem} [${sheet}]` : stem, file: stem, sheet, columns: columns.filter((c) => !/^__EMPTY/.test(c) || rows.some((r) => !T.blank(r[c]))), rows };
  }).filter((t) => t.rows.length);
}

// ------------------------------------------------------------------ saving
function toBook(tables) {
  const book = window.XLSX.utils.book_new();
  const used = new Set();
  for (const t of tables) {
    const data = t.rows.map((r) => Object.fromEntries(t.columns.map((c) => [c, r[c] instanceof Date ? T.iso(r[c]) : r[c]])));
    let name = String(t.sheetName || t.name).replace(/[\\/?*[\]:]/g, " ").slice(0, 31) || "Sheet";
    while (used.has(name.toLowerCase())) name = name.slice(0, 28) + " " + (used.size + 1);
    used.add(name.toLowerCase());
    const sheet = window.XLSX.utils.json_to_sheet(data, { header: t.columns });
    sheet["!cols"] = t.columns.map((c) => ({ wch: Math.min(Math.max(String(c).length + 2, 10), 40) }));
    window.XLSX.utils.book_append_sheet(book, sheet, name);
  }
  return book;
}
export function excelFile(tables, name) {
  const bytes = window.XLSX.write(toBook(tables), { type: "array", bookType: "xlsx" });
  return { name: ctx.cleanName(name) + ".xlsx", bytes: new Uint8Array(bytes), type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" };
}
export function csvFile(table, name) {
  const sheet = toBook([table]).Sheets[toBook([table]).SheetNames[0]];
  const textOut = "﻿" + window.XLSX.utils.sheet_to_csv(sheet);
  return { name: ctx.cleanName(name) + ".csv", bytes: new TextEncoder().encode(textOut), type: "text/csv" };
}

// ------------------------------------------------------------------ the tools
const ANY = ".xlsx,.xls,.csv,.ods";
const TOOLS = {
  check: { title: "Check & Fix", group: "Check and clean", files: ["Your sheet"], about: "Finds blanks, wrong Ghana phone and Ghana Card numbers, bad emails and dates, and repeated rows – then makes a cleaned copy.",
    options: [["check", "trim", "Remove extra spaces", true], ["check", "phones", "Write phone numbers as 0XXXXXXXXX", true], ["check", "cards", "Write Ghana Cards as GHA-000000000-0", true],
              ["check", "dates", "Write dates the same way (2026-12-06)", true], ["check", "names", "Capital letters for names (Ama Mensah)", false],
              ["check", "dropEmpty", "Leave out empty rows", true], ["check", "dropDuplicates", "Leave out repeated rows", false]] },
  duplicate: { title: "Find Duplicates", group: "Check and clean", files: ["Your sheet"], about: "People or records listed more than once – by Ghana Card, phone, name or any column.",
    options: [["columns", "columns", "Same in these columns", "card|phone|name|id"], ["check", "similar", "Also names spelled a little differently (Ama Mensah = Mensah Ama)", false]] },
  protect: { title: "Hide Personal Details", group: "Check and clean", files: ["Your sheet"], about: "Hide or remove columns like phone numbers and Ghana Cards before you share a sheet.",
    options: [["columns", "mask", "Hide all but the last 3 characters", "phone|card|account|tin|id"], ["columns", "remove", "Leave these columns out", "email|address|salary"]] },
  filter: { title: "Filter Rows", group: "Find and add up", files: ["Your sheet"], about: "Keep only the rows you need – e.g. Branch is Kumasi and Amount more than 5,000.",
    options: [["conditions"]] },
  summarise: { title: "Totals & Chart", group: "Find and add up", files: ["Your sheet"], about: "Totals, averages or counts by branch, person or month – with a chart you can share.",
    options: [["columns", "by", "By", "branch|region|department|category|name"], ["column", "value", "Of", "amount|total|sales|salary|value"], ["choice", "calc", "Work out", T.CALCS],
              ["column", "dateColumn", "Date column (for by month)", "date"], ["choice", "period", "Also by", T.PERIODS]] },
  lookup: { title: "Look Up Columns", group: "Combine", files: ["Your sheet", "Where to look"], about: "Bring columns over from another sheet by a key such as Staff ID – like VLOOKUP.",
    options: [["column", "key", "Key in your sheet", "id|code|no|name"], ["column2", "key2", "Same key in the other sheet", "id|code|no|name"], ["columns2", "bring", "Bring over", ""]] },
  stack: { title: "Stack Files", group: "Combine", files: ["Files to put one under the other"], many: true, about: "Monthly or branch files (or every sheet of a workbook) one under the other, with a Source column." },
  split: { title: "Split a File", group: "Combine", files: ["Your sheet"], about: "One sheet per branch, region or month – in one workbook.",
    options: [["column", "by", "One sheet per", "branch|region|department|month|category"]] },
  bank: { title: "Bank & MoMo Reconciliation", group: "Reconcile", files: ["Cash book", "Bank or MoMo statement (Excel or CSV)"], about: "Matches your cash book with the bank or MTN / Telecel MoMo statement and lists what is still open. Statements as Excel or CSV – PDF statements need the Windows app.",
    options: [["number", "bookBalance", "Cash book closing balance (optional)"], ["number", "bankBalance", "Statement closing balance (optional)"], ["number", "window", "Dates may differ by up to (days)", 7]] },
  reconcile: { title: "Reconcile Amounts", group: "Reconcile", files: ["List A", "List B"], about: "Two lists matched by a key – what matches, what differs and what is missing on either side.",
    options: [["column", "key", "Key in list A", "id|code|no|account|invoice|name"], ["column", "amount", "Amount in list A", "amount|total|value"],
              ["column2", "key2", "Key in list B", "id|code|no|account|invoice|name"], ["column2", "amount2", "Amount in list B", "amount|total|value"], ["number", "tolerance", "Treat as equal within (GHS)", 0.01]] },
  budget: { title: "Budget vs Actual", group: "Reconcile", files: ["Budget", "Actual spending"], about: "Each budget line against what was spent: over, under and not budgeted.",
    options: [["column", "key", "Budget line in the budget", "item|line|code|account|category|description"], ["column", "amount", "Budget amount", "budget|amount|total"],
              ["column2", "key2", "Budget line in the spending", "item|line|code|account|category|description"], ["column2", "amount2", "Amount spent", "actual|spent|amount|total"]] },
};

// ------------------------------------------------------------------ screen
let current = null, loaded = [], lastResult = null;

export function initTools(context) {
  ctx = context;
  const groups = {};
  Object.entries(TOOLS).forEach(([k, t]) => (groups[t.group] ||= []).push([k, t]));
  $("#tool-list").innerHTML = Object.entries(groups).map(([g, items]) => `<h3 class="group">${esc(g)}</h3>` + items.map(([k, t]) =>
    `<button class="toolcard" data-tool="${k}"><b>${esc(t.title)}</b><small>${esc(t.about)}</small></button>`).join("")).join("");
  $$("#tool-list .toolcard").forEach((b) => (b.onclick = () => openTool(b.dataset.tool)));
  $("#tool-back").onclick = closeTool;
}

function closeTool() {
  current = null; loaded = []; lastResult = null;
  $("#tool-panel").hidden = true; $("#tool-list").hidden = false;
  window.scrollTo(0, 0);
}

function openTool(key) {
  current = key; loaded = []; lastResult = null;
  const tool = TOOLS[key];
  $("#tool-list").hidden = true; $("#tool-panel").hidden = false;
  $("#tool-title").textContent = tool.title;
  $("#tool-about").textContent = tool.about;
  $("#tool-files").innerHTML = tool.files.map((label, i) => `<label>${esc(label)}
      <input type="file" accept="${ANY}" data-i="${i}" ${tool.many ? "multiple" : ""}></label>
      <select data-sheet="${i}" hidden></select>`).join("");
  $$("#tool-files input[type=file]").forEach((input) => (input.onchange = () => loadFiles(Number(input.dataset.i), input.files)));
  $("#tool-options").innerHTML = "";
  $("#tool-run").disabled = true;
  $("#tool-result").hidden = true;
  window.scrollTo(0, 0);
}

async function loadFiles(i, files) {
  try {
    const tables = [];
    for (const f of files) tables.push(...(await readTables(f)));
    if (!tables.length) throw new Error("That file has no rows.");
    loaded[i] = { all: tables, table: tables[0] };
    const select = $(`select[data-sheet="${i}"]`);
    if (TOOLS[current].many) { select.hidden = true; }
    else {
      select.innerHTML = tables.map((t, n) => `<option value="${n}">${esc(t.sheet)} – ${t.rows.length.toLocaleString()} rows</option>`).join("");
      select.hidden = tables.length < 2;
      // a bank statement in the second slot: pick the sheet that looks like one
      if (current === "bank" && tables.length > 1) {
        const want = i === 0 ? /cash\s*book|book|ledger/i : /statement|bank|momo|wallet/i;
        const n = tables.findIndex((t) => want.test(t.sheet));
        if (n >= 0) { select.value = String(n); loaded[i].table = tables[n]; }
        if (i === 0 && !loaded[1]) {        // one workbook with both: fill the statement slot too
          const s = tables.findIndex((t) => /statement|bank|momo|wallet/i.test(t.sheet));
          if (s >= 0) { loaded[1] = { all: tables, table: tables[s] }; const sel = $(`select[data-sheet="1"]`);
            sel.innerHTML = select.innerHTML; sel.value = String(s); sel.hidden = false;
            sel.onchange = () => { loaded[1].table = tables[Number(sel.value)]; buildOptions(); };
            ctx.toast(`The statement is taken from the same file (“${tables[s].sheet}”). Choose another file if it is separate.`); }
        }
      }
      if (current !== "bank" && i === 0 && TOOLS[current].files.length === 2 && !loaded[1] && tables.length > 1) {
        loaded[1] = { all: tables, table: tables[1] };          // one workbook with both lists (e.g. Budget and Actuals)
        const sel = $(`select[data-sheet="1"]`);
        sel.innerHTML = select.innerHTML; sel.value = "1"; sel.hidden = false;
        sel.onchange = () => { loaded[1].table = tables[Number(sel.value)]; buildOptions(); };
        ctx.toast(`Using “${tables[0].sheet}” and “${tables[1].sheet}” from ${tables[0].file}. Change them below if needed.`);
      }
      select.onchange = () => { loaded[i].table = tables[Number(select.value)]; buildOptions(); };
    }
    buildOptions();
  } catch (e) {
    ctx.toast(/rows – too many/.test(e.message) ? e.message : "That file could not be read. Use Excel (.xlsx) or CSV.", 6000);
  }
}

const pick = (columns, hint) => (hint ? columns.find((c) => new RegExp(hint, "i").test(c)) : "") || "";
function buildOptions() {
  const tool = TOOLS[current];
  const ready = tool.files.every((_f, i) => loaded[i]);
  $("#tool-run").disabled = !ready;
  if (!ready) return;
  const cols = loaded[0].table.columns, cols2 = loaded[1]?.table.columns || [];
  const html = (tool.options || []).map(([type, key, label, hint]) => {
    const list = /2$/.test(type) ? cols2 : cols;
    if (type === "check") return `<label class="check"><input type="checkbox" name="${key}" ${hint ? "checked" : ""}> ${esc(label)}</label>`;
    if (type === "number") return `<label>${esc(label)}<input name="${key}" inputmode="decimal" value="${hint ?? ""}"></label>`;
    if (type === "choice") return `<label>${esc(label)}<select name="${key}">${hint.map(([v, t]) => `<option value="${v}">${esc(t)}</option>`).join("")}</select></label>`;
    if (type === "column" || type === "column2") {
      const guess = current === "summarise" && key === "value" ? cols.find((c) => T.columnKind(loaded[0].table, c) === "number" && /amount|total|sales|salary|value|price|paid|cost/i.test(c)) || pick(list, hint) : pick(list, hint);
      return `<label>${esc(label)}<select name="${key}"><option value="">—</option>${list.map((c) => `<option ${c === guess ? "selected" : ""}>${esc(c)}</option>`).join("")}</select></label>`;
    }
    if (type === "columns" || type === "columns2") {
      const guessed = hint ? list.filter((c) => new RegExp(hint, "i").test(c)).slice(0, key === "by" ? 1 : 3) : [];
      return `<fieldset><legend>${esc(label)}</legend><div class="chips">${list.map((c) => `<label class="chip"><input type="checkbox" name="${key}" value="${esc(c)}" ${guessed.includes(c) ? "checked" : ""}><span>${esc(c)}</span></label>`).join("")}</div></fieldset>`;
    }
    if (type === "conditions") return conditionsHtml(cols);
    return "";
  }).join("");
  $("#tool-options").innerHTML = html;
  if (current === "filter") wireConditions(cols);
  if (current === "bank") $("#tool-options").insertAdjacentHTML("afterbegin", bankNote());
}

function bankNote() {
  const [a, b] = [loaded[0].table, loaded[1].table];
  const momo = T.isMomo(b) ? "The statement looks like a mobile money statement: amounts are turned into money in and out, fees and E-Levy become their own lines, and failed or pending transactions are left out. " : "";
  return `<p class="note">${momo}Cash book: “${esc(a.sheet)}” (${a.rows.length} rows). Statement: “${esc(b.sheet)}” (${b.rows.length} rows). Columns are found by their names; check the result.</p>`;
}

function conditionsHtml(cols) {
  const row = (n) => `<div class="cond" data-n="${n}">
    <select name="c${n}"><option value="">Column…</option>${cols.map((c) => `<option>${esc(c)}</option>`).join("")}</select>
    <select name="o${n}">${T.OPS.map(([v, t]) => `<option value="${v}">${t}</option>`).join("")}</select>
    <input name="v${n}" placeholder="value"><input name="w${n}" placeholder="and" hidden></div>`;
  return `<fieldset><legend>Keep the rows where</legend>${[0, 1, 2].map(row).join("")}
    <label class="check"><input type="checkbox" name="any"> Any of these (instead of all)</label></fieldset>`;
}
function wireConditions() {
  $$(".cond").forEach((d) => {
    const op = $("select[name^=o]", d), v = $("input[name^=v]", d), w = $("input[name^=w]", d);
    op.onchange = () => { w.hidden = op.value !== "between"; v.hidden = ["blank", "filled"].includes(op.value); };
  });
}

function values() {
  const form = $("#tool-options");
  const out = {};
  $$("input,select", form).forEach((el) => {
    if (el.type === "checkbox" && el.value !== "on") { (out[el.name] ||= []); if (el.checked) out[el.name].push(el.value); }
    else if (el.type === "checkbox") out[el.name] = el.checked;
    else out[el.name] = el.value;
  });
  return out;
}
const num = (v, d = null) => (v === "" || v === undefined ? d : T.toNumber(v) ?? d);

// ------------------------------------------------------------------ run
export async function runTool() {
  const v = values();
  const tool = TOOLS[current];
  const A = loaded[0]?.table, B = loaded[1]?.table;
  let out;
  try {
    if (current === "check") {
      const r = T.checkAndFix(A, v);
      const bad = r.report.filter((x) => x.wrong || x.blank);
      out = { lines: [`Score <b>${r.score} / 100</b> · ${A.rows.length.toLocaleString()} rows · ${r.rowsWithProblems.toLocaleString()} with a problem · ${r.duplicates} repeated · ${r.emptyRows} empty`,
        ...bad.map((x) => `<b>${esc(x.column)}</b>: ${x.wrong ? `${x.wrong} wrong${x.examples.length ? ` (e.g. ${esc(x.examples.join(", "))})` : ""}` : ""}${x.wrong && x.blank ? ", " : ""}${x.blank ? `${x.blank} blank` : ""}${x.fixed ? ` · ${x.fixed} fixed` : ""}`),
        ...r.report.filter((x) => x.fixed && !x.wrong && !x.blank).map((x) => `<b>${esc(x.column)}</b>: ${x.fixed} fixed`)],
        tables: [r.table], file: `${A.name} - checked` };
    } else if (current === "duplicate") {
      const r = T.findDuplicates(A, v.columns || [], v.similar);
      out = { lines: [r.groups ? `<b>${r.groups}</b> groups – <b>${r.extra}</b> extra rows that repeat someone already listed.` : "No duplicates found."],
        tables: r.groups ? [r.table, r.keep] : [], show: r.table, file: `${A.name} - duplicates` };
    } else if (current === "protect") {
      const t = T.protect(A, v.mask || [], v.remove || []);
      out = { lines: [`${(v.mask || []).length} column(s) hidden, ${(v.remove || []).length} left out. Check the copy before you share it.`], tables: [t], file: t.name };
    } else if (current === "filter") {
      const conditions = [0, 1, 2].map((n) => ({ column: v["c" + n], op: v["o" + n], value: v["v" + n], value2: v["w" + n] })).filter((c) => c.column);
      if (!conditions.length) throw new Error("Choose a column and a condition.");
      const t = T.filterRows(A, conditions, v.any);
      out = { lines: [`<b>${t.rows.length.toLocaleString()}</b> of ${A.rows.length.toLocaleString()} rows kept.`], tables: [t], file: t.name };
    } else if (current === "summarise") {
      if (!(v.by || []).length && !(v.dateColumn && v.period)) throw new Error("Choose what to add up by – a column, or a date column and Month.");
      const t = T.summarise(A, { by: v.by || [], value: v.value, calc: v.calc, dateColumn: v.dateColumn, period: v.period });
      out = { lines: [`${t.rows.length} lines.`], tables: [t], file: t.name, chart: t };
    } else if (current === "lookup") {
      if (!v.key || !v.key2 || !(v.bring || []).length) throw new Error("Choose the key in both sheets and what to bring over.");
      const r = T.lookUp(A, v.key, B, v.key2, v.bring);
      out = { lines: [`<b>${r.found.toLocaleString()}</b> found, <b>${r.missing.toLocaleString()}</b> not found${r.repeated ? ` · ${r.repeated} keys appear more than once in the other sheet (the first is used)` : ""}.`], tables: [r.table], file: r.table.name };
    } else if (current === "stack") {
      const t = T.stack(loaded[0].all);
      out = { lines: [`${loaded[0].all.length} sheets, <b>${t.rows.length.toLocaleString()}</b> rows, ${t.columns.length - 1} columns.`], tables: [t], file: "Stacked" };
    } else if (current === "split") {
      if (!v.by) throw new Error("Choose the column to split by.");
      const parts = T.split(A, v.by);
      if (parts.length > 200) throw new Error(`That would make ${parts.length} sheets – choose a column with fewer different values.`);
      out = { lines: [`<b>${parts.length}</b> sheets: ${parts.slice(0, 8).map((p) => `${esc(p.name)} (${p.rows.length})`).join(", ")}${parts.length > 8 ? "…" : ""}`],
        tables: parts.map((p) => ({ ...p, sheetName: p.name })), show: parts[0], file: `${A.name} - split by ${v.by}` };
    } else if (current === "bank") {
      let statement = B, failedNote = "";
      if (T.isMomo(B)) { const m = T.fromMomo(B); statement = m.table; if (m.failed) failedNote = ` ${m.failed} failed or pending MoMo transactions were left out.`; }
      const side = (t) => ({ table: t, date: T.guess(t.columns, "date"), amount: T.guess(t.columns, "in") ? "" : T.guess(t.columns, "amount"),
        in: T.guess(t.columns, "in"), out: T.guess(t.columns, "out"), ref: T.guess(t.columns, "ref"), text: T.guess(t.columns, "text"), status: T.guess(t.columns, "status") });
      const sb = side(A), ss = side(statement);
      if (!sb.date || !(sb.amount || sb.in)) throw new Error("The cash book needs a Date column and an Amount (or Receipts / Payments) column.");
      if (!ss.date || !(ss.amount || ss.in)) throw new Error("The statement needs a Date column and an Amount (or Credit / Debit) column.");
      const lastBalance = (t) => { const c = T.guess(t.columns, "balance"); const r = c ? t.rows.filter((x) => T.toNumber(x[c]) !== null).at(-1) : null; return r ? T.toNumber(r[c]) : null; };
      const bookBalance = num(v.bookBalance, lastBalance(A)), bankBalance = num(v.bankBalance, lastBalance(B));
      const r = T.bankRec(sb, ss, { window: num(v.window, 7), bookBalance, bankBalance });
      const s = r.statement;
      const ok = s.unexplained !== undefined && Math.abs(s.unexplained) < 0.005;
      out = { lines: [
        `<b>${r.pairs}</b> matches · <b>${r.open.rows.length}</b> open items.${failedNote}`,
        `Lodgements not yet on the statement: GHS ${money(s.inTransit)} · payments not yet on it: GHS ${money(-s.unpresented)}`,
        `On the statement only – money in: GHS ${money(s.bankCredits)} · money out (charges?): GHS ${money(-s.bankDebits)}`,
        s.unexplained === undefined ? "Add both closing balances to see whether it reconciles." :
          ok ? `<span class="good">✓ Reconciled</span> – adjusted balances GHS ${money(s.adjustedBank)} on both sides.`
             : `<span class="bad">Not reconciled</span> – GHS ${money(s.unexplained)} is still unexplained (adjusted statement ${money(s.adjustedBank)}, adjusted cash book ${money(s.adjustedBook)}).`],
        tables: [r.open, r.matched], show: r.open, file: `Reconciliation - ${A.file}` };
    } else if (current === "reconcile" || current === "budget") {
      if (!v.key || !v.amount || !v.key2 || !v.amount2) throw new Error("Choose the key and the amount in both lists.");
      const labels = current === "budget" ? ["Budget", "Actual"] : ["List A", "List B"];
      const r = T.reconcile(A, v.key, v.amount, B, v.key2, v.amount2, num(v.tolerance, 0.01), labels);
      const lines = current === "budget"
        ? [`Budget GHS ${money(r.totalA)} · spent GHS ${money(r.totalB)} · <b>${r.totalB > r.totalA ? "over by GHS " + money(r.totalB - r.totalA) : "under by GHS " + money(r.totalA - r.totalB)}</b>`,
           `${r.table.rows.filter((x) => x.Status === "Actual is more").length} lines over budget · ${r.onlyB} spent without a budget line · ${r.onlyA} not spent at all`]
        : [`<b>${r.matched}</b> match · <b>${r.different}</b> differ · ${r.onlyA} only in list A · ${r.onlyB} only in list B`, `Totals: A GHS ${money(r.totalA)} · B GHS ${money(r.totalB)}`];
      if (current === "budget") r.table.rows.forEach((x) => (x.Status = x.Status.replace("Actual is more", "Over budget").replace("Actual is less", "Under budget").replace("Only in Actual", "Not budgeted").replace("Only in Budget", "Not spent").replace("Matched", "On budget")));
      out = { lines, tables: [r.table], file: current === "budget" ? "Budget vs Actual" : "Reconciliation" };
    }
  } catch (e) {
    return ctx.toast(e.message, 6000);
  }
  lastResult = out;
  showResult(out);
}

function showResult(out) {
  const box = $("#tool-result");
  box.hidden = false;
  $("#result-lines").innerHTML = out.lines.map((l) => `<p>${l}</p>`).join("");
  const t = out.show || out.tables[0];
  $("#result-table").innerHTML = t ? previewTable(t) : "";
  $("#result-chart").innerHTML = out.chart ? chartSvg(out.chart) : "";
  $("#result-save").hidden = !out.tables.length;
  $("#result-csv").hidden = !out.tables.length || out.tables.length > 1;
  $("#result-chart-save").hidden = !out.chart;
  box.scrollIntoView({ behavior: "smooth", block: "start" });
}

const moneyLike = (t, c) => /amount|total|ghs|cedi|salary|pay|price|cost|value|balance|budget|actual|spent|difference/i.test(c)
  || t.rows.slice(0, 200).some((r) => typeof r[c] === "number" && !Number.isInteger(r[c]));
const show = (t, c, v) => (typeof v === "number" && moneyLike(t, c) && !/%|rows|row in|group|quantity|qty|count/i.test(c) ? money(v) : fmt(v));

function previewTable(t) {
  const rows = t.rows.slice(0, 50);
  return `<div class="scroll"><table><thead><tr>${t.columns.map((c) => `<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>${
    rows.map((r) => `<tr>${t.columns.map((c) => `<td${typeof r[c] === "number" ? ' class="num"' : ""}>${esc(show(t, c, r[c]))}</td>`).join("")}</tr>`).join("")}</tbody></table></div>
    <p class="note">${t.rows.length > 50 ? `The first 50 of ${t.rows.length.toLocaleString()} rows – save the file to see them all.` : `${t.rows.length} rows.`}</p>`;
}

// bar chart (largest 12) as SVG – also turned into a PNG to share
function chartSvg(t) {
  const label = t.columns[0], measure = t.measure;
  const data = t.rows.filter((r) => typeof r[measure] === "number").slice(0, 12);
  if (!data.length) return "";
  const byTime = /^(Month|Quarter|Year)$/.test(label);
  const max = Math.max(...data.map((d) => Math.abs(d[measure]))) || 1;
  const W = Math.max(Math.min(640, (document.querySelector("#tool-result")?.clientWidth || 640) - 34), 300);
  const left = Math.round(W * 0.34), rowH = 30, H = data.length * rowH + 40;
  const bars = data.map((d, i) => {
    const w = Math.max((Math.abs(d[measure]) / max) * (W - left - 78), 2), y = 30 + i * rowH;
    return `<text x="${left - 8}" y="${y + 17}" text-anchor="end" font-size="13" fill="#2E4542">${esc(String(d[label]).slice(0, Math.floor(left / 7.5)))}</text>
      <rect x="${left}" y="${y + 4}" width="${w}" height="20" rx="4" fill="#0F766E"/>
      <text x="${left + w + 6}" y="${y + 18}" font-size="12.5" fill="#132826">${esc(show(t, measure, d[measure]))}</text>`;
  }).join("");
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="${esc(measure)} by ${esc(label)}" style="font-family:Inter,system-ui,sans-serif">
    <text x="0" y="16" font-size="14" font-weight="700" fill="#132826">${esc(measure)} by ${esc(label)}${byTime ? "" : t.rows.length > 12 ? " – largest 12" : ""}</text>${bars}</svg>`;
}

async function chartPng() {
  const svg = $("#result-chart svg");
  const vb = svg.viewBox.baseVal, scale = 2;
  const img = new Image();
  img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(new XMLSerializer().serializeToString(svg));
  await img.decode();
  const canvas = Object.assign(document.createElement("canvas"), { width: vb.width * scale, height: vb.height * scale });
  const g = canvas.getContext("2d");
  g.fillStyle = "#fff"; g.fillRect(0, 0, canvas.width, canvas.height);
  g.drawImage(img, 0, 0, canvas.width, canvas.height);
  const blob = await new Promise((r) => canvas.toBlob(r, "image/png"));
  return { name: ctx.cleanName(lastResult.file + " - chart") + ".png", bytes: new Uint8Array(await blob.arrayBuffer()), type: "image/png" };
}

export function wireResultButtons() {
  $("#tool-run").onclick = runTool;
  $("#result-save").onclick = () => { if (lastResult && ctx.canSave()) ctx.deliver([excelFile(lastResult.tables, lastResult.file)]); };
  $("#result-csv").onclick = () => { if (lastResult && ctx.canSave()) ctx.deliver([csvFile(lastResult.tables[0], lastResult.file)]); };
  $("#result-chart-save").onclick = async () => { if (lastResult && ctx.canSave()) ctx.deliver([await chartPng()]); };
}
