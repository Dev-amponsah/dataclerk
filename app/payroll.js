// DataClerk web app – Ghana payroll, the same rules as the desktop Payroll Check (core/payroll.py).
// Rates checked 2 December 2026. Keep RATES and COMMON in step with the desktop app.

export const RATES = [
  { from: "2024-01-01", name: "GRA 2024 schedule",
    bands: [[490, 0], [110, 5], [130, 10], [3166.67, 17.5], [16000, 25], [30520, 30], [null, 35]] },
  { from: "2026-09-01", name: "GRA 2026 schedule (Act 1178)",
    bands: [[588, 0], [80, 5], [100, 10], [2900, 17.5], [16000, 25], [30332, 30], [null, 35]] },
];

export const COMMON = {
  non_resident: 25, ssnit_worker: 5.5, ssnit_employer: 13, tier1: 13.5, tier2: 5,
  insurable_min: { 2025: 539.19, 2026: 587.80 }, insurable_max: { 2025: 61000, 2026: 69000 },
  tier3_relief: 16.5, bonus_rate: 5, bonus_share: 15,
  overtime_low: 5, overtime_high: 10, overtime_share: 50, overtime_income_limit: 18000,
};

// Round to 2 places, half to even (as pandas does), so totals match the desktop app to the pesewa.
export function r2(value) {
  // exactly numpy's round(x, 2): rint(x * 100) / 100, ties to even on the binary value
  const y = value * 100;
  const floor = Math.floor(y);
  const diff = y - floor;
  if (diff === 0.5) return (floor % 2 === 0 ? floor : floor + 1) / 100;
  return Math.round(y) / 100;
}

export function scheduleFor(monthIso) {
  let chosen = RATES[0];
  for (const s of [...RATES].sort((a, b) => a.from.localeCompare(b.from))) if (s.from <= monthIso) chosen = s;
  return chosen;
}

export function paye(chargeable, bands) {
  const income = Math.max(chargeable, 0);
  let tax = 0, floor = 0;
  for (const [size, rate] of bands) {
    const top = size === null ? Infinity : floor + size;
    tax += Math.min(Math.max(income - floor, 0), top - floor) * rate / 100;
    floor = top;
  }
  return r2(tax);
}

function yearValue(table, year, fallback) {
  let chosen = fallback;
  for (const y of Object.keys(table).sort()) if (Number(y) <= year) chosen = table[y];
  return chosen;
}

const num = (v) => {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return isFinite(v) ? v : 0;
  let text = String(v).trim().replace(/[,\s]|GH[S¢₵]|GHS|cedis?/gi, "");
  let sign = 1;
  if (/^\(.*\)$/.test(text)) { sign = -1; text = text.slice(1, -1); }
  const n = parseFloat(text);
  return isFinite(n) ? sign * n : 0;
};

/** One person: {name, staffId, basic, allowances, bonus, overtime, tier3, other, resident} → the payslip figures. */
export function calculatePerson(person, monthIso) {
  const year = Number(monthIso.slice(0, 4));
  const c = COMMON;
  const schedule = scheduleFor(monthIso);
  const basic = num(person.basic), allowances = num(person.allowances), bonus = num(person.bonus);
  const overtime = num(person.overtime), tier3 = num(person.tier3), other = num(person.other);
  const nonResident = person.resident === false || /non|^no$|foreign|expat/i.test(String(person.resident ?? ""));
  const low = yearValue(c.insurable_min, year, 587.80), high = yearValue(c.insurable_max, year, 69000);
  const insurable = basic > 0 ? Math.min(Math.max(basic, low), high) : 0;
  const worker = r2(insurable * c.ssnit_worker / 100);
  const employer = r2(insurable * c.ssnit_employer / 100);
  const tier1 = r2(insurable * c.tier1 / 100);
  const tier2 = r2(insurable * c.tier2 / 100);
  const tier3Relief = r2(Math.min(tier3, basic * c.tier3_relief / 100));
  const bonusLow = Math.min(bonus, basic * 12 * c.bonus_share / 100);
  const bonusTax = r2(bonusLow * c.bonus_rate / 100);
  const bonusExcess = bonus - bonusLow;
  const junior = (basic + allowances) * 12 <= c.overtime_income_limit;
  const otLow = Math.min(overtime, basic * c.overtime_share / 100);
  const otTax = junior ? r2(otLow * c.overtime_low / 100 + (overtime - otLow) * c.overtime_high / 100) : 0;
  const otOrdinary = junior ? 0 : overtime;
  const chargeable = r2(Math.max(basic + allowances + bonusExcess + otOrdinary - worker - tier3Relief, 0));
  const tax = nonResident ? r2(chargeable * c.non_resident / 100) : paye(chargeable, schedule.bands);
  const gross = r2(basic + allowances + bonus + overtime);
  const totalTax = r2(tax + bonusTax + otTax);
  const deductions = r2(worker + tier3 + totalTax + other);
  return {
    name: person.name || "", staffId: person.staffId || "", email: person.email || "", phone: person.phone || "",
    basic: r2(basic), allowances: r2(allowances), bonus: r2(bonus), overtime: r2(overtime), gross,
    ssnit: worker, tier3: r2(tier3), chargeable, paye: tax, bonusTax, overtimeTax: otTax, other: r2(other),
    deductions, net: r2(gross - deductions), employerSsnit: employer, tier1, tier2,
    resident: nonResident ? "No (25% flat)" : "Yes", row: person.row || {},
    ...paidCheck(person, { ssnit: worker, paye: totalTax, net: r2(gross - deductions) }),
  };
}

// What payroll actually deducted / paid (when the imported sheet has those columns) against the worked-out figures.
function paidCheck(person, mine) {
  const out = {};
  const problems = [];
  for (const [key, label] of [["ssnit", "SSNIT"], ["paye", "PAYE"], ["net", "Net pay"]]) {
    const paid = person["paid_" + key];
    if (paid === undefined || paid === null || paid === "") continue;
    const value = r2(num(paid));
    out["paid_" + key] = value;
    out["diff_" + key] = r2(value - mine[key]);
    if (Math.abs(value - mine[key]) > 1) problems.push(`${label} ${value > mine[key] ? "+" : ""}${r2(value - mine[key]).toFixed(2)}`);
  }
  if (Object.keys(out).length) out.check = problems.join(", ") || "OK";
  return out;
}

export function calculate(staff, monthIso) {
  const people = staff.filter((p) => num(p.basic) !== 0 || num(p.allowances) !== 0).map((p) => calculatePerson(p, monthIso));
  const sum = (k) => r2(people.reduce((t, p) => t + p[k], 0));
  return {
    people, schedule: scheduleFor(monthIso).name,
    totals: { employees: people.length, gross: sum("gross"), paye: r2(sum("paye") + sum("bonusTax") + sum("overtimeTax")),
              net: sum("net"), ssnitWorker: sum("ssnit"), ssnitEmployer: sum("employerSsnit"), tier1: sum("tier1"),
              tier2: sum("tier2"), employerCost: r2(sum("gross") + sum("employerSsnit")) },
  };
}

// Columns of an imported sheet → staff fields (same patterns as the desktop app).
const ROLES = {
  name: /^(full\s*)?name$|employee\s*name|staff\s*name|^employee$|^name/i,
  staffId: /staff\s*(id|no|number)|employee\s*(id|no|number)|^emp\s*no|payroll\s*(id|no)/i,
  basic: /basic|^(monthly\s*)?salary$|^salary\s*\(gh/i,
  bonus: /^bonus|bonus$|incentive/i,
  overtime: /overtime|o\/?t\b/i,
  tier3: /tier\s*3|provident|tier\s*iii/i,
  email: /e-?mail/i,
  phone: /phone|mobile|momo|contact/i,
  resident: /resid|non[- ]?resident/i,
  paid_ssnit: /ssnit|social\s*security|5\.5/i,
  paid_paye: /paye|income\s*tax|^tax$|tax\s*deducted/i,
  paid_net: /net\s*(pay|salary|amount)?$|take\s*home/i,
};
const ALLOWANCE = /allowance|transport|rent|housing|risk|fuel|responsib|utility|meal|duty/i;
const OTHER = /loan|advance|union|dues|welfare|insurance|other\s*deduction|staff\s*credit|canteen/i;
const PAID = /ssnit|paye|income\s*tax|net|gross|deduct|employer|tier\s*[12]/i;

export function staffFromRows(rows) {
  if (!rows.length) return { staff: [], found: {} };
  const columns = Object.keys(rows[0]);
  const found = {};
  const used = new Set();
  for (const role of ["basic", "bonus", "overtime", "tier3", "name", "staffId", "email", "phone", "resident", "paid_ssnit", "paid_paye", "paid_net"]) {
    const column = columns.find((c) => !used.has(c) && ROLES[role].test(c)
      && !(role === "paid_ssnit" && /employer|13|tier\s*2/i.test(c)) && !(role === "paid_net" && /gross/i.test(c))
      && !(role.startsWith("paid_") && /number|no\.?$|\bid\b|code/i.test(c)));
    if (column) { found[role] = column; used.add(column); }
  }
  found.allowances = columns.filter((c) => !used.has(c) && ALLOWANCE.test(c) && !PAID.test(c));
  found.allowances.forEach((c) => used.add(c));
  found.other = columns.filter((c) => !used.has(c) && OTHER.test(c) && !PAID.test(c));
  const staff = rows.map((row) => ({
    name: String(row[found.name] ?? "").trim(), staffId: String(row[found.staffId] ?? "").trim(),
    email: String(row[found.email] ?? "").trim(), phone: String(row[found.phone] ?? "").trim(),
    basic: num(row[found.basic]), allowances: found.allowances.reduce((t, c) => t + num(row[c]), 0),
    bonus: num(row[found.bonus]), overtime: num(row[found.overtime]), tier3: num(row[found.tier3]),
    other: found.other.reduce((t, c) => t + num(row[c]), 0),
    resident: found.resident ? String(row[found.resident] ?? "") : "",
    row: Object.fromEntries(Object.entries(row).map(([k, v]) => [k, v instanceof Date ? v.toLocaleDateString("en-GB") : String(v ?? "")])),
    ...Object.fromEntries(["paid_ssnit", "paid_paye", "paid_net"].filter((k) => found[k]).map((k) => [k, row[found[k]]])),
  })).filter((p) => p.name || p.staffId || p.basic);
  return { staff, found };
}
