// DataClerk web app – phones, tablets and Mac. Works offline after the first visit; nothing leaves the device.
import { calculate, calculatePerson, staffFromRows, RATES } from "./payroll.js";
import { tools, money, randomText, amountInWords } from "./pdfs.js";
import { fillDocx, templateBlanks } from "./templates.js";
import * as ed from "./lib/ed25519.js";
import * as mail from "./mail.js";
import { initTools, wireResultButtons, readTables, excelFile, csvFile } from "./tools-ui.js";

export const VERSION = "1.4.0";
// What changed, shown once after an update (newest first). Add a line for every new version.
const WHATS_NEW = [
  ["1.4.0", "Payslips look professional: a full A4 layout with your company name, logo, address and colour, net pay in words and signature lines. Or use your company's own payslip template – a Word file with {{Name}} style blanks, or a PDF form."],
  ["1.3.3", "Clearer email messages: if your Microsoft account cannot send email (for example one made with a Gmail address), DataClerk now says so in plain words and tells you what to use instead."],
  ["1.3.2", "Updates now install by themselves the moment you open the app – no button to press, and every tab works straight away."],
  ["1.3.0", "New Tools tab: Check & Fix, Find Duplicates, Totals & Chart, Filter, Look Up, Stack, Split, Bank & MoMo Reconciliation, Reconcile Amounts, Budget vs Actual and Hide Personal Details. Convert can now do Excel ↔ CSV, Excel to PDF, and zip / unzip. Payroll now checks what was actually paid."],
  ["1.2.0", "DataClerk now tells you when a new version is ready – press Update now and it is done in a second."],
  ["1.1.0", "Email each person their own payslip from your Microsoft account – with a test to yourself first, and “Send the rest again” if some do not go."],
];
const PUBLIC_KEY = "vghYp-n1UvszkrNfeQme8sRBJxrfP6zceS4OazdTG08";      // same as the Windows app
const TRIAL_DAYS = 14;
const $ = (s, root = document) => root.querySelector(s);
const $$ = (s, root = document) => [...root.querySelectorAll(s)];
const store = {
  get(k, d = null) { try { const v = localStorage.getItem("dc." + k); return v === null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem("dc." + k, JSON.stringify(v)); } catch (e) { toast("This browser would not keep that – it may be in private mode."); } },
  del(k) { try { localStorage.removeItem("dc." + k); } catch {} },
};
const esc = (t) => String(t ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
let pdf = null;
const pdfTools = () => (pdf ??= tools(window.PDFLib));

// ------------------------------------------------------------------ navigation
const SCREENS = ["payroll", "tools", "convert", "passwords", "more"];
function show(screen) {
  if (!SCREENS.includes(screen)) screen = "payroll";
  $$(".screen").forEach((s) => (s.hidden = s.id !== screen));
  $$(".tabs button").forEach((b) => b.setAttribute("aria-current", b.dataset.go === screen ? "page" : "false"));
  $("#title").textContent = { payroll: "Payroll & payslips", tools: "Tools", convert: "Convert", passwords: "Password Book", more: "More" }[screen];
  if (location.hash !== "#" + screen) history.replaceState(null, "", "#" + screen);
  window.scrollTo(0, 0);
  if (screen === "passwords") renderBook();
  if (screen === "more") renderLicence();
}

export function toast(text, ms = 3600) {
  const box = $("#toast");
  box.textContent = text;
  box.hidden = false;
  clearTimeout(box._t);
  box._t = setTimeout(() => (box.hidden = true), ms);
}

// ------------------------------------------------------------------ licence (same keys as the Windows app)
function b64url(text) {
  const s = text.replace(/-/g, "+").replace(/_/g, "/");
  return Uint8Array.from(atob(s + "=".repeat((4 - (s.length % 4)) % 4)), (c) => c.charCodeAt(0));
}
async function parseKey(key) {
  key = String(key || "").replace(/\s+/g, "");
  if (!/^DCP1-/i.test(key)) throw new Error("This is not a DataClerk licence key (it starts with DCP1-).");
  const [body, sig] = key.slice(5).split(".");
  if (!body || !sig) throw new Error("The key is incomplete. Copy the whole key and try again.");
  const ok = await ed.verifyAsync(b64url(sig), b64url(body), b64url(PUBLIC_KEY)).catch(() => false);
  if (!ok) throw new Error("The licence key is not valid. Copy the whole key and try again.");
  const data = JSON.parse(new TextDecoder().decode(b64url(body)));
  return { ...data, key };
}
function trialDaysLeft() {
  let start = store.get("trialStart");
  if (!start) { start = new Date().toISOString().slice(0, 10); store.set("trialStart", start); }
  const used = Math.floor((Date.now() - Date.parse(start)) / 864e5);
  return Math.max(TRIAL_DAYS - used, 0);
}
function licence() {
  const l = store.get("licence");
  if (!l) return null;
  if (l.expires && l.expires < new Date().toISOString().slice(0, 10)) return { ...l, expired: true };
  return l;
}
function canSave() {
  const l = licence();
  if (l && !l.expired) return true;
  if (trialDaysLeft() > 0) return true;
  toast("Your free trial has ended. Add your licence key under More → Licence to save and share again.", 6000);
  show("more");
  return false;
}
function licenceChip() {
  const l = licence(), chip = $("#chip");
  if (l && !l.expired) { chip.textContent = "Licensed"; chip.dataset.level = "ok"; }
  else { const d = trialDaysLeft(); chip.textContent = d ? `Trial: ${d} day${d === 1 ? "" : "s"}` : "Trial ended"; chip.dataset.level = d ? "trial" : "end"; }
}
function renderLicence() {
  const l = licence();
  $("#licence-status").innerHTML = l && !l.expired
    ? `Licensed to <b>${esc(l.org)}</b> – ${esc(l.kind)} licence${l.expires ? `, until ${esc(l.expires)}` : ", no end date"}.`
    : l?.expired ? `The licence for <b>${esc(l.org)}</b> ended on ${esc(l.expires)}.`
    : trialDaysLeft() ? `Free trial: <b>${trialDaysLeft()} day(s) left</b>. Everything works.`
    : "The free trial has ended: you can still look and calculate, but saving and sharing need a licence.";
  licenceChip();
}

// ------------------------------------------------------------------ files out (share sheet or download)
async function deliver(files) {
  // files: [{name, bytes, type}]
  const asFiles = files.map((f) => new File([f.bytes], f.name, { type: f.type || "application/pdf" }));
  if (navigator.canShare && navigator.canShare({ files: asFiles })) {
    try { await navigator.share({ files: asFiles, title: files.length === 1 ? files[0].name : `${files.length} files` }); return "shared"; }
    catch (e) { if (e.name === "AbortError") return "cancelled"; }
  }
  for (const f of asFiles) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(f);
    a.download = f.name;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
  }
  return "saved";
}
const cleanName = (t) => String(t).replace(/[\\/:*?"<>|#&']+/g, " ").replace(/\s+/g, " ").trim().slice(0, 100) || "file";
const readBytes = (file) => file.arrayBuffer().then((b) => new Uint8Array(b));

function resultList(target, files, note = "") {
  target.innerHTML = (note ? `<p class="note">${esc(note)}</p>` : "") + files.map((f, i) =>
    `<li><span class="file">${esc(f.name)}</span><button class="btn small" data-i="${i}">Share</button></li>`).join("");
  target.hidden = false;
  $$("button", target).forEach((b) => (b.onclick = () => deliver([files[Number(b.dataset.i)]])));
}

// ------------------------------------------------------------------ payroll
let staff = store.get("staff", []);
let lastRun = null;
let slipFiles = [];
let slipsLocked = false;
const monthInput = () => $("#pay-month");
const monthIso = () => (monthInput().value || new Date().toISOString().slice(0, 7)) + "-01";
const monthWords = () => new Date(monthIso() + "T00:00:00").toLocaleDateString("en-GB", { month: "long", year: "numeric" });

function saveStaff() { store.set("staff", staff); renderStaff(); }
function renderStaff() {
  $("#staff-count").textContent = staff.length ? `${staff.length} ${staff.length === 1 ? "person" : "people"}` : "No staff yet";
  $("#staff-list").innerHTML = staff.map((p, i) => `<li><button class="row" data-i="${i}">
      <span><b>${esc(p.name || "(no name)")}</b><small>${esc(p.staffId || "")}</small></span>
      <span class="num">${money(p.basic)}</span></button></li>`).join("");
  $$("#staff-list .row").forEach((b) => (b.onclick = () => editPerson(Number(b.dataset.i))));
  $("#staff-empty").hidden = !!staff.length;
  $("#run-pay").disabled = !staff.length;
  $("#results").hidden = true;
}

const FIELDS = [["name", "Full name", "text"], ["staffId", "Staff ID", "text"], ["basic", "Basic salary (GHS)", "number"],
  ["allowances", "Allowances (GHS)", "number"], ["bonus", "Bonus (GHS)", "number"], ["overtime", "Overtime (GHS)", "number"],
  ["tier3", "Tier 3 / provident fund (GHS)", "number"], ["other", "Other deductions – loans, dues (GHS)", "number"],
  ["email", "Email", "email"], ["phone", "Phone", "tel"]];
function editPerson(index) {
  const p = index === undefined ? {} : staff[index];
  const dialog = $("#person");
  $("#person-title").textContent = index === undefined ? "Add a person" : "Edit";
  $("#person-fields").innerHTML = FIELDS.map(([k, label, type]) => `<label>${label}
      <input name="${k}" type="${type}" ${type === "number" ? 'inputmode="decimal" step="0.01" min="0"' : ""} value="${esc(p[k] ?? "")}"></label>`).join("")
    + `<label class="check"><input type="checkbox" name="nonres" ${p.resident === false || /non/i.test(p.resident || "") ? "checked" : ""}> Non-resident (25% flat tax)</label>`;
  $("#person-remove").hidden = index === undefined;
  dialog.showModal();
  $("#person-form").onsubmit = (e) => {
    e.preventDefault();
    if (e.submitter?.value === "cancel") return dialog.close();
    const data = Object.fromEntries(new FormData(e.target));
    const person = {};
    for (const [k, , type] of FIELDS) person[k] = type === "number" ? Number(data[k] || 0) : String(data[k] || "").trim();
    person.resident = data.nonres ? false : "";
    if (!person.name && !person.staffId) return toast("Type the person's name or Staff ID.");
    if (index === undefined) staff.push(person); else staff[index] = person;
    dialog.close();
    saveStaff();
  };
  $("#person-remove").onclick = () => {
    if (confirm(`Remove ${p.name || "this person"} from the list?`)) { staff.splice(index, 1); dialog.close(); saveStaff(); }
  };
}

async function importStaff(file) {
  try {
    const book = window.XLSX.read(await readBytes(file), { type: "array" });
    let sheet = book.SheetNames[0];
    if (book.SheetNames.length > 1) {
      const pick = prompt(`This workbook has ${book.SheetNames.length} sheets:\n${book.SheetNames.join(", ")}\n\nWhich one holds the staff?`, sheet);
      if (pick === null) return;
      sheet = book.SheetNames.find((s) => s.toLowerCase() === pick.trim().toLowerCase()) || sheet;
    }
    const rows = window.XLSX.utils.sheet_to_json(book.Sheets[sheet], { defval: "" });
    const { staff: found, found: columns } = staffFromRows(rows);
    if (!columns.basic) return toast("No basic salary column was found. Name it “Basic Salary” and try again.", 6000);
    if (staff.length && !confirm(`Replace the ${staff.length} people already here with ${found.length} from ${file.name}?`)) return;
    staff = found;
    saveStaff();
    toast(`${found.length} people read from ${file.name} (basic: “${columns.basic}”${columns.allowances.length ? `, allowances: ${columns.allowances.join(", ")}` : ""}).`, 6000);
  } catch (e) {
    toast("That file could not be read. Use an Excel (.xlsx) or CSV file.", 6000);
  }
}

function runPayroll() {
  lastRun = calculate(staff, monthIso());
  const t = lastRun.totals;
  $("#tiles").innerHTML = [["Net pay to staff", t.net], ["PAYE to GRA", t.paye], ["SSNIT Tier 1 (13.5%)", t.tier1],
    ["Tier 2 trustee (5%)", t.tier2], ["Total cost to employer", t.employerCost]].map(([k, v]) =>
    `<div class="tile"><small>${k}</small><b>GHS ${money(v)}</b></div>`).join("");
  $("#pay-list").innerHTML = lastRun.people.map((p) =>
    `<li><span><b>${esc(p.name || p.staffId)}</b><small>Gross ${money(p.gross)} · SSNIT ${money(p.ssnit)} · PAYE ${money(p.paye + p.bonusTax + p.overtimeTax)}</small></span>
     <span class="net">${money(p.net)}<small>net</small></span></li>`).join("");
  $("#schedule").textContent = `${monthWords()} · ${lastRun.schedule} · ${t.employees} people`;
  const checked = lastRun.people.filter((p) => p.check);
  const off = checked.filter((p) => p.check !== "OK");
  $("#paid-check").hidden = !checked.length;
  $("#paid-check").innerHTML = !checked.length ? "" : off.length
    ? `<b class="bad">${off.length} of ${checked.length} people were not paid what the rules give</b> (difference over GHS 1):<ul>${off.slice(0, 30).map((p) =>
        `<li>${esc(p.name || p.staffId)} – ${esc(p.check)}</li>`).join("")}</ul><p class="note">+ means more was deducted or paid than it should be. Save as Excel to see every figure.</p>`
    : `<b class="good">✓ What was paid matches the rules for all ${checked.length} people</b> (within GHS 1).`;
  $("#results").hidden = false;
  $("#slips").hidden = true;
  slipFiles = [];
  renderMail();
  $("#results").scrollIntoView({ behavior: "smooth", block: "start" });
}

// ------------------------------------------------------------------ how the payslips look (1.4.0)
const DOCX_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

function lookInfo() {
  return { organisation: $("#org").value.trim(), month: monthWords(), logo: store.get("logo"),
           address: store.get("lookAddress", ""), colour: store.get("lookColour", "#0a2a5e"),
           contact: store.get("lookContact", ""), signatory: store.get("lookSignatory", "") };
}

function templateBytes() {
  const t = store.get("template");
  return t ? { name: t.name, kind: t.kind, bytes: Uint8Array.from(atob(t.data), (c) => c.charCodeAt(0)) } : null;
}

/** Every value a company template can ask for: the person's own sheet columns, then the worked-out figures. */
function slipValues(p, info) {
  return { ...(p.row || {}), Name: p.name, "Staff ID": p.staffId, Email: p.email, Phone: p.phone, Organisation: info.organisation,
    "Pay Month": info.month, Period: info.month, "Basic Salary": money(p.basic), Allowances: money(p.allowances),
    Bonus: money(p.bonus), Overtime: money(p.overtime), "Gross Pay": money(p.gross), "SSNIT (5.5%)": money(p.ssnit),
    SSNIT: money(p.ssnit), PAYE: money(p.paye), "Bonus Tax": money(p.bonusTax), "Overtime Tax": money(p.overtimeTax),
    "Tier 3 (employee)": money(p.tier3), "Other Deductions": money(p.other), "Total Deductions": money(p.deductions),
    "Net Pay": money(p.net), "Net Pay in Words": amountInWords(p.net), "Employer SSNIT (13%)": money(p.employerSsnit),
    "Tier 2 (5%)": money(p.tier2), "Chargeable Income": money(p.chargeable), Resident: p.resident,
    Date: new Date().toLocaleDateString("en-GB") };
}

function showTemplate() {
  const t = store.get("template");
  $("#template-remove").hidden = !t;
  if (t) {
    $("#template-note").textContent = `Using your template “${t.name}”` + (t.kind === "docx"
      ? " – each person gets a Word payslip (Word files cannot be locked)." : " – each person gets a PDF payslip.")
      + (t.blanks ? ` ${t.blanks}` : "");
  } else {
    $("#template-note").textContent = "In Word, type your sheet's column names in double curly brackets where the values go – "
      + "{{Name}}, {{Basic Salary}}, {{Net Pay}}. A PDF template needs form fields named the same way. Word templates make "
      + "Word payslips (they cannot be locked); PDF templates make locked PDFs.";
  }
}

async function chooseTemplate(file) {
  if (file.size > 3000000) return toast("Use a template under 3 MB – a smaller logo picture inside it helps.");
  const bytes = new Uint8Array(await file.arrayBuffer());
  const kind = /\.pdf$/i.test(file.name) ? "pdf" : /\.docx$/i.test(file.name) ? "docx" : "";
  if (!kind) return toast("Choose a Word (.docx) or PDF template.");
  let blanks;
  try {
    const names = kind === "docx" ? templateBlanks(bytes) : await pdfTools().pdfFormFields(bytes);
    if (!names.length) return toast(kind === "docx" ? "No {{blanks}} found in that Word file. Type the column names in double "
      + "curly brackets, e.g. {{Name}} and {{Net Pay}}." : "That PDF has no form fields to fill. Add fields named after your columns.", 7000);
    blanks = `It fills ${names.length} blank${names.length === 1 ? "" : "s"}: ${names.slice(0, 6).join(", ")}${names.length > 6 ? "…" : ""}.`;
  } catch (e) {
    return toast("That template could not be read: " + e.message, 6000);
  }
  let text = "";
  for (let i = 0; i < bytes.length; i += 0x8000) text += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  store.set("template", { name: file.name, kind, data: btoa(text), blanks });
  store.set("lookAsked", true);
  if (kind === "docx" && $("#lock-slips").checked) $("#lock-slips").checked = false;
  showTemplate();
  slipFiles = [];
  toast("Your payslip template will be used.");
}

async function makePayslips() {
  if (!lastRun || !canSave()) return;
  if (!store.get("lookAsked")) {
    store.set("lookAsked", true);
    if (confirm("Add your company's logo or own payslip template first?\n\nOK – set it up now\nCancel – use DataClerk's payslip")) {
      $("#look").scrollIntoView({ behavior: "smooth", block: "start" });
      return;
    }
  }
  const template = templateBytes();
  let lock = $("#lock-slips").checked;
  if (template && template.kind === "docx" && lock) {
    return toast("Word payslips cannot be locked. Untick “Lock each payslip”, or use a PDF template or DataClerk's payslip.", 7000);
  }
  if (lock) {
    const missing = lastRun.people.filter((p) => !p.staffId);
    if (missing.length) return toast(`${missing.length} people have no Staff ID, so their payslips cannot be locked. Add it first.`, 6000);
  }
  const button = $("#make-slips");
  button.disabled = true;
  const info = lookInfo();
  const files = [];
  const unfilled = new Set();
  try {
    for (const [i, p] of lastRun.people.entries()) {
      button.textContent = `Making ${i + 1} of ${lastRun.people.length}…`;
      const stem = cleanName(`${p.name || p.staffId} - ${info.month}`);
      if (template && template.kind === "docx") {
        const out = fillDocx(template.bytes, slipValues(p, info));
        out.missing.forEach((m) => unfilled.add(m));
        files.push({ name: stem + ".docx", bytes: out.bytes, person: p, type: DOCX_TYPE });
      } else if (template) {
        const out = await pdfTools().fillPdfForm(template.bytes, slipValues(p, info), lock ? p.staffId : "");
        files.push({ name: stem + ".pdf", bytes: out.bytes, person: p });
      } else {
        const bytes = await pdfTools().payslip(p, info, lock ? p.staffId : "");
        files.push({ name: stem + ".pdf", bytes, person: p });
      }
    }
  } catch (e) {
    toast("The payslips could not be made: " + e.message, 6000);
  } finally {
    button.disabled = false;
    button.textContent = "Make payslips";
  }
  if (unfilled.size) toast(`Left empty (not in your sheet): ${[...unfilled].slice(0, 5).join(", ")}`, 6000);
  if (!files.length) return;
  slipFiles = files;
  slipsLocked = lock;
  resultList($("#slip-list"), files, lock ? "Each payslip opens with that person's Staff ID." : "");
  $("#slips").hidden = false;
  $("#share-all").onclick = async () => {
    if (files.length > 10 || !(navigator.canShare && navigator.canShare({ files: [new File([files[0].bytes], "a.pdf")] }))) {
      const zip = window.fflate.zipSync(Object.fromEntries(files.map((f) => [f.name, f.bytes])), { level: 0 });
      await deliver([{ name: cleanName(`Payslips - ${info.month}`) + ".zip", bytes: zip, type: "application/zip" }]);
    } else await deliver(files);
  };
  toast(`${files.length} payslips made${lock ? ", each locked with the person's Staff ID" : ""}.`);
  return files;
}

// ------------------------------------------------------------------ email the payslips (Microsoft account)
const DEFAULT_SUBJECT = "Your payslip – «Pay Month»";
const defaultBody = () => "Dear «Name»,\n\nPlease find attached your payslip for «Pay Month».\n\nNet pay: GHS «Net Pay»"
  + ($("#lock-slips").checked ? "\n\nThe payslip is locked: its password is your Staff ID." : "") + "\n\nRegards,\n«Organisation»";
let lastOutcomes = [];

function renderMail() {
  if (!lastRun) return;
  const ready = lastRun.people.filter((p) => mail.validEmail(p.email)).length;
  const total = lastRun.people.length;
  $("#mail-who").textContent = ready ? `${ready} of ${total} people have an email address${ready < total ? " – the others are skipped" : ""}.`
    : "Nobody in the staff list has an email address. Add an Email column to the Excel file (or edit each person).";
  const signedIn = mail.signedInAddress();
  $("#mail-out").hidden = !!signedIn;
  $("#mail-in").hidden = !signedIn;
  $("#ms-address").textContent = signedIn + (signedIn && !mail.microsoftMailbox(signedIn)
    ? " – note: Microsoft accounts made with a Gmail or Yahoo address usually have no Outlook mailbox and cannot send. Use an Outlook, Hotmail or work address." : "");
  if (!$("#mail-subject").value) $("#mail-subject").value = store.get("mailSubject", DEFAULT_SUBJECT);
  if (!$("#mail-body").value) $("#mail-body").value = store.get("mailBody", "") || defaultBody();
  $("#mail-send").disabled = !ready;
}

function mailItems(people) {
  const organisation = $("#org").value.trim();
  return people.map((p) => {
    const file = slipFiles.find((f) => f.person === p);
    return { to: p.email, name: p.name, file, values: { name: p.name || p.staffId, "net pay": money(p.net), "pay month": monthWords(),
      "staff id": p.staffId, organisation } };
  });
}

async function sendMails(test) {
  if (!lastRun || !canSave()) return;
  if (!slipFiles.length && !(await makePayslips())) return;
  const subject = $("#mail-subject").value.trim() || DEFAULT_SUBJECT, body = $("#mail-body").value;
  store.set("mailSubject", subject); store.set("mailBody", body);
  let people = lastRun.people.filter((p) => mail.validEmail(p.email));
  if (test) {
    const me = mail.signedInAddress();
    const items = mailItems(people.slice(0, 1)).map((i) => ({ ...i, to: me }));
    if (!items.length) return toast("Nobody has an email address to test with.");
    const [result] = await mail.sendAll(items, "[Test] " + subject, body, () => {}, 0);
    return toast(result.status === "Sent" ? `A test went to ${me} with ${items[0].file.name}. Check it (and spam), then send to everyone.`
      : "The test was not sent: " + result.error, 7000);
  }
  if (!confirm(`Send ${people.length} email${people.length === 1 ? "" : "s"} now from ${mail.signedInAddress()}?\n\nEach person gets only their own payslip. Emails can't be called back.`)) return;
  await runSend(mailItems(people), subject, body);
}

async function runSend(items, subject, body) {
  const progress = $("#mail-progress");
  progress.hidden = false;
  $$("#mail-in button").forEach((b) => (b.disabled = true));
  try {
    const outcomes = await mail.sendAll(items, subject, body, (done, total) => (progress.textContent = `Sending ${done} of ${total}…`));
    const keep = new Map(lastOutcomes.map((o) => [o.to + o.file.name, o]));
    outcomes.forEach((o) => keep.set(o.to + o.file.name, o));
    lastOutcomes = [...keep.values()];
    const sent = lastOutcomes.filter((o) => o.status === "Sent").length, failed = lastOutcomes.filter((o) => o.status !== "Sent");
    progress.textContent = `${sent} sent${failed.length ? `, ${failed.length} not sent` : ""}. The sent emails are in your Sent folder.`;
    $("#mail-log").innerHTML = lastOutcomes.map((o) => `<li><span>${esc(o.name || o.to)}<br><small>${esc(o.to)}</small></span>
      <span class="${o.status === "Sent" ? "ok" : "bad"}">${o.status === "Sent" ? "Sent" : "Not sent – " + esc(o.error)}</span></li>`).join("");
    $("#mail-retry").hidden = !failed.length;
    $("#mail-retry").onclick = () => runSend(failed, subject, body);
  } catch (e) {
    progress.textContent = e.message;
  } finally {
    $$("#mail-in button").forEach((b) => (b.disabled = false));
    renderMail();
  }
}

function saveResults() {
  if (!lastRun || !canSave()) return;
  const rows = lastRun.people.map((p) => ({ Name: p.name, "Staff ID": p.staffId, "Pay Month": monthWords(), "Basic Salary": p.basic,
    Allowances: p.allowances, Bonus: p.bonus, Overtime: p.overtime, "Gross Pay": p.gross, "SSNIT (5.5%)": p.ssnit,
    "Chargeable Income": p.chargeable, PAYE: p.paye, "Bonus Tax": p.bonusTax, "Overtime Tax": p.overtimeTax,
    "Tier 3 (employee)": p.tier3, "Other Deductions": p.other, "Total Deductions": p.deductions, "Net Pay": p.net,
    "Employer SSNIT (13%)": p.employerSsnit, "Tier 1 to SSNIT (13.5%)": p.tier1, "Tier 2 (5%)": p.tier2, Email: p.email, Phone: p.phone,
    ...(p.check ? { "SSNIT Paid": p.paid_ssnit, "SSNIT Difference": p.diff_ssnit, "PAYE Paid": p.paid_paye, "PAYE Difference": p.diff_paye,
                    "Net Paid": p.paid_net, "Net Difference": p.diff_net, Check: p.check } : {}) }));
  const book = window.XLSX.utils.book_new();
  window.XLSX.utils.book_append_sheet(book, window.XLSX.utils.json_to_sheet(rows), "Payroll");
  const t = lastRun.totals;
  window.XLSX.utils.book_append_sheet(book, window.XLSX.utils.aoa_to_sheet([["Pay month", monthWords()], ["Tax table", lastRun.schedule],
    ["Employees", t.employees], ["Gross pay", t.gross], ["PAYE to GRA", t.paye], ["SSNIT Tier 1 (13.5%)", t.tier1],
    ["Tier 2 (5%)", t.tier2], ["Net pay", t.net], ["Cost to employer", t.employerCost], [], ["Made with the DataClerk web app " + VERSION]]), "Totals");
  const bytes = window.XLSX.write(book, { type: "array", bookType: "xlsx" });
  deliver([{ name: cleanName(`Payroll - ${monthWords()}`) + ".xlsx", bytes: new Uint8Array(bytes),
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }]);
}

// ------------------------------------------------------------------ convert
async function convert(kind) {
  if (!canSave()) return;
  const card = $(`#c-${{ tocsv: "excel", toxlsx: "excel", topdf: "excel", zip: "zip", unzip: "zip" }[kind] || kind}`);
  const input = $("input[type=file]", card);
  const files = [...input.files];
  const out = $(".out", card);
  if (!files.length) return toast("Choose the file(s) first.");
  try {
    let made = [];
    const stem = cleanName(files[0].name.replace(/\.[^.]+$/, ""));
    if (kind === "photos") {
      const bytes = await pdfTools().picturesToPdf(await Promise.all(files.map(readBytes)));
      made = [{ name: (files.length > 1 ? `${stem} and ${files.length - 1} more` : stem) + ".pdf", bytes }];
    } else if (kind === "merge") {
      if (files.length < 2) return toast("Choose two or more PDFs to put together.");
      made = [{ name: `${stem} - merged.pdf`, bytes: await pdfTools().mergePdfs(await Promise.all(files.map(readBytes))) }];
    } else if (kind === "split") {
      const parts = await pdfTools().splitPdf(await readBytes(files[0]), $("[name=pages]", card).value);
      made = parts.map((p) => ({ name: `${stem} - pages ${p.pages.length > 1 ? p.pages[0] + "-" + p.pages.at(-1) : p.pages[0]}.pdf`, bytes: p.bytes }));
    } else if (kind === "tocsv" || kind === "toxlsx" || kind === "topdf") {
      const tables = await readTables(files[0]);
      if (!tables.length) return toast("That file has no rows.");
      if (kind === "tocsv") made = tables.map((t) => csvFile(t, tables.length > 1 ? `${stem} - ${t.sheet}` : stem));
      else if (kind === "toxlsx") made = [excelFile(tables, stem)];
      else for (const t of tables) made.push({ name: cleanName(tables.length > 1 ? `${stem} - ${t.sheet}` : stem) + ".pdf",
        bytes: await pdfTools().tablePdf(tables.length > 1 ? `${stem} – ${t.sheet}` : stem, t.columns, t.rows) });
    } else if (kind === "zip") {
      const entries = {};
      for (const f of files) entries[f.name in entries ? `${f.name.replace(/(\.[^.]+)?$/, ` (${Object.keys(entries).length + 1})$1`)}` : f.name] = await readBytes(f);
      made = [{ name: (files.length === 1 ? stem : `${stem} and ${files.length - 1} more`) + ".zip", bytes: window.fflate.zipSync(entries, { level: 6 }), type: "application/zip" }];
    } else if (kind === "unzip") {
      let entries;
      try { entries = window.fflate.unzipSync(await readBytes(files[0])); }
      catch (e) { return toast(/encrypt|password/i.test(String(e)) ? "That zip has a password – open it with the Windows app." : "That is not a zip file this app can open.", 6000); }
      made = Object.entries(entries).filter(([n, b]) => !n.endsWith("/") && !/^__MACOSX\//.test(n) && b.length)
        .map(([n, b]) => ({ name: n.split("/").pop(), bytes: b, type: "application/octet-stream" }));
      if (!made.length) return toast("The zip is empty.");
    } else if (kind === "lock") {
      const password = $("[name=password]", card).value;
      if (password.length < 4) return toast("Type a password of at least 4 characters.");
      made = [{ name: `${stem} - locked.pdf`, bytes: await pdfTools().lockPdf(await readBytes(files[0]), password) }];
      if (bookOpen()) { addToBook(made[0].name, password, "", "Lock PDF"); toast("Locked – and the password is saved in your Password Book."); }
      else toast("Locked with AES-256. Keep the password safe: it cannot be recovered.");
    }
    resultList(out, made);
  } catch (e) {
    const text = /encrypt|password/i.test(e.message) ? "That PDF is already locked with a password. Unlock it first."
      : /parse|header|PDF/i.test(e.message) ? "That file is not a PDF this app can read." : e.message;
    toast(text, 6000);
  }
}

// ------------------------------------------------------------------ password book (AES-GCM, key from the master password)
let book = null, master = null;
const ITER = 310000;
async function keyFrom(password, salt) {
  const base = await crypto.subtle.importKey("raw", new TextEncoder().encode(password), "PBKDF2", false, ["deriveKey"]);
  return crypto.subtle.deriveKey({ name: "PBKDF2", salt, iterations: ITER, hash: "SHA-256" }, base, { name: "AES-GCM", length: 256 }, false, ["encrypt", "decrypt"]);
}
const toB64 = (b) => btoa(String.fromCharCode(...new Uint8Array(b)));
const fromB64 = (t) => Uint8Array.from(atob(t), (c) => c.charCodeAt(0));
async function saveBook() {
  const salt = crypto.getRandomValues(new Uint8Array(16)), iv = crypto.getRandomValues(new Uint8Array(12));
  const data = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, await keyFrom(master, salt), new TextEncoder().encode(JSON.stringify(book)));
  store.set("book", { v: 1, salt: toB64(salt), iv: toB64(iv), data: toB64(data) });
}
async function openBook(password) {
  const saved = store.get("book");
  const key = await keyFrom(password, fromB64(saved.salt));
  const plain = await crypto.subtle.decrypt({ name: "AES-GCM", iv: fromB64(saved.iv) }, key, fromB64(saved.data));
  book = JSON.parse(new TextDecoder().decode(plain));
  master = password;
}
const bookOpen = () => book !== null;
function addToBook(file, password, sentTo = "", tool = "Typed in", note = "") {
  book.entries.push({ id: randomText(10), file, password, sentTo, note, tool, saved: new Date().toISOString().slice(0, 16).replace("T", " ") });
  saveBook();
}
function renderBook() {
  const exists = !!store.get("book");
  $("#book-new").hidden = exists || bookOpen();
  $("#book-locked").hidden = !exists || bookOpen();
  $("#book-open").hidden = !bookOpen();
  if (!bookOpen()) return;
  const q = $("#book-search").value.trim().toLowerCase();
  const list = book.entries.filter((e) => !q || `${e.file} ${e.sentTo} ${e.note}`.toLowerCase().includes(q))
    .sort((a, b) => b.saved.localeCompare(a.saved));
  $("#book-list").innerHTML = list.map((e) => `<li class="entry">
      <div><b>${esc(e.file)}</b><small>${esc([e.sentTo && "Sent to " + e.sentTo, e.note, e.saved].filter(Boolean).join(" · "))}</small>
      <code data-id="${e.id}" class="secret">••••••••</code></div>
      <div class="acts"><button class="btn small" data-show="${e.id}">Show</button><button class="btn small primary" data-copy="${e.id}">Copy</button>
      <button class="btn small ghost" data-del="${e.id}" aria-label="Remove">✕</button></div></li>`).join("")
    || `<li class="empty">${book.entries.length ? "Nothing matches." : "No passwords yet. Press Add, or lock a PDF under Convert."}</li>`;
  const find = (id) => book.entries.find((e) => e.id === id);
  $$("[data-show]").forEach((b) => (b.onclick = () => {
    const code = $(`code[data-id="${b.dataset.show}"]`);
    const shown = code.textContent !== "••••••••";
    code.textContent = shown ? "••••••••" : find(b.dataset.show).password;
    b.textContent = shown ? "Show" : "Hide";
  }));
  $$("[data-copy]").forEach((b) => (b.onclick = async () => {
    const value = find(b.dataset.copy).password;
    try { await navigator.clipboard.writeText(value); toast("Copied. It is cleared from the clipboard in a minute.");
      setTimeout(async () => { try { if ((await navigator.clipboard.readText()) === value) await navigator.clipboard.writeText(""); } catch {} }, 60000);
    } catch { toast("Copying is not allowed here – press Show and copy it by hand."); }
  }));
  $$("[data-del]").forEach((b) => (b.onclick = () => {
    const e = find(b.dataset.del);
    if (confirm(`Remove the password for ${e.file}? The file is not changed.`)) { book.entries = book.entries.filter((x) => x !== e); saveBook(); renderBook(); }
  }));
}

// ------------------------------------------------------------------ updates: the app checks when it opens and every hour
function watchForUpdates() {
  if (!("serviceWorker" in navigator)) return;
  // the page is newer than this script (an old copy was kept): take the new version at once
  const pageVersion = document.querySelector('meta[name="app-version"]')?.content;
  const behind = pageVersion && pageVersion !== VERSION;
  const offer = (worker) => {
    if (behind || navigator.serviceWorker.controller) { worker.postMessage("update-now"); return; }
    const bar = $("#update-bar");
    bar.hidden = false;
    $("#update-now").onclick = () => { $("#update-now").disabled = true; worker.postMessage("update-now"); };
  };
  let reloading = false;
  navigator.serviceWorker.addEventListener("controllerchange", () => { if (!reloading) { reloading = true; location.reload(); } });
  navigator.serviceWorker.register("sw.js").then((reg) => {
    if (reg.waiting && navigator.serviceWorker.controller) offer(reg.waiting);
    reg.addEventListener("updatefound", () => {
      const worker = reg.installing;
      worker?.addEventListener("statechange", () => {
        if (worker.state === "installed" && navigator.serviceWorker.controller) offer(worker);
      });
    });
    const check = () => navigator.onLine && reg.update().catch(() => {});
    setInterval(check, 60 * 60 * 1000);
    document.addEventListener("visibilitychange", () => document.visibilityState === "visible" && check());
  }).catch(() => {});
}

// ------------------------------------------------------------------ start
export function start() {
  monthInput().value = store.get("month") || new Date().toISOString().slice(0, 7);
  monthInput().onchange = () => { store.set("month", monthInput().value); $("#results").hidden = true; };
  $("#org").value = store.get("org", "");
  $("#org").onchange = () => store.set("org", $("#org").value.trim());
  const logo = store.get("logo");
  if (logo) $("#logo-preview").src = logo;
  $("#logo-preview").hidden = !logo;
  $("#logo").onchange = async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    if (file.size > 600000) return toast("Use a smaller logo picture (under 600 KB).");
    const reader = new FileReader();
    reader.onload = () => { store.set("logo", reader.result); store.set("lookAsked", true); $("#logo-preview").src = reader.result;
      $("#logo-preview").hidden = false; $("#logo-remove").hidden = false; slipFiles = []; };
    reader.readAsDataURL(file);
  };
  $("#logo-remove").hidden = !logo;
  $("#logo-remove").onclick = () => { store.set("logo", null); $("#logo-preview").hidden = true; $("#logo-remove").hidden = true; slipFiles = []; };
  for (const [id, keyName, fallback] of [["#look-address", "lookAddress", ""], ["#look-colour", "lookColour", "#0a2a5e"],
                                         ["#look-contact", "lookContact", ""], ["#look-signatory", "lookSignatory", ""]]) {
    $(id).value = store.get(keyName, fallback);
    $(id).onchange = () => { store.set(keyName, $(id).value.trim()); store.set("lookAsked", true); slipFiles = []; };
  }
  $("#template").onchange = (e) => e.target.files[0] && chooseTemplate(e.target.files[0]).finally(() => (e.target.value = ""));
  $("#template-remove").onclick = () => { store.set("template", null); showTemplate(); slipFiles = []; toast("Back to DataClerk's payslip."); };
  showTemplate();
  $("#import").onchange = (e) => e.target.files[0] && importStaff(e.target.files[0]).finally(() => (e.target.value = ""));
  $("#add-person").onclick = () => editPerson();
  $("#run-pay").onclick = runPayroll;
  $("#make-slips").onclick = makePayslips;
  $("#save-xlsx").onclick = saveResults;
  $("#ms-in").onclick = async () => {
    if (!navigator.onLine) return toast("Signing in needs the internet.");
    store.set("afterSignIn", { month: monthInput().value });
    try { await mail.signIn(); } catch (e) { toast(e.message, 6000); }
  };
  $("#ms-out").onclick = async () => { await mail.signOut(); renderMail(); };
  $("#mail-test").onclick = () => sendMails(true);
  $("#mail-send").onclick = () => sendMails(false);
  $("#clear-staff").onclick = () => { if (confirm("Remove every person from this device?")) { staff = []; saveStaff(); } };
  $$("[data-convert]").forEach((b) => (b.onclick = () => convert(b.dataset.convert)));
  initTools({ deliver, canSave, toast, cleanName });
  wireResultButtons();

  $("#book-create").onsubmit = async (e) => {
    e.preventDefault();
    const [a, b] = [$("#m1").value, $("#m2").value];
    if (a.length < 8) return toast("Use at least 8 characters – a short sentence is easy to remember.");
    if (a !== b) return toast("The two master passwords are not the same.");
    book = { entries: [] }; master = a;
    await saveBook();
    e.target.reset();
    renderBook();
  };
  $("#book-unlock").onsubmit = async (e) => {
    e.preventDefault();
    try { await openBook($("#m0").value); e.target.reset(); renderBook(); }
    catch { toast("That master password is not right."); }
  };
  $("#book-lock").onclick = () => { book = null; master = null; renderBook(); };
  $("#book-search").oninput = renderBook;
  $("#book-add").onclick = () => {
    const file = prompt("Which file is the password for?");
    if (!file) return;
    const password = prompt(`The password of ${file}:`);
    if (!password) return;
    const sentTo = prompt("Sent to (optional):", "") || "";
    addToBook(file.trim(), password, sentTo.trim());
    renderBook();
  };
  $("#licence-form").onsubmit = async (e) => {
    e.preventDefault();
    try {
      const l = await parseKey($("#licence-key").value);
      store.set("licence", { org: l.org, kind: l.kind, expires: l.expires || null, id: l.id });
      e.target.reset();
      toast(`Thank you – licensed to ${l.org}.`);
    } catch (err) { toast(err.message, 6000); }
    renderLicence();
  };
  $("#rates").textContent = RATES.at(-1).name;
  $("#version").textContent = VERSION;
  $$(".tabs button").forEach((b) => (b.onclick = () => show(b.dataset.go)));
  window.addEventListener("hashchange", () => show(location.hash.slice(1)));
  renderStaff();
  licenceChip();
  const returning = /(^|[#&])(code|error|state)=/.test(location.hash) || store.get("afterSignIn");
  const hasAccount = Object.keys(localStorage).some((k) => k.startsWith("msal.") || k.includes("login.windows.net") || k.includes("login.microsoftonline"));
  show(returning ? "payroll" : (location.hash.slice(1) || "payroll"));
  if (returning || hasAccount) {
    mail.client().then(() => {
      const back = store.get("afterSignIn");
      store.del("afterSignIn");
      if (back && staff.length) {
        if (back.month) monthInput().value = back.month;
        runPayroll();
        if (mail.signedInAddress()) { toast(`Signed in as ${mail.signedInAddress()}. Check the message, then send.`); $("#mail-box").scrollIntoView(); }
      }
      if (/(^|[#&])(code|error|state)=/.test(location.hash)) history.replaceState(null, "", "#payroll");
      renderMail();
    }).catch(() => {});
  }

  let installPrompt = null;
  window.addEventListener("beforeinstallprompt", (e) => { e.preventDefault(); installPrompt = e; $("#install").hidden = false; });
  $("#install").onclick = async () => { if (installPrompt) { installPrompt.prompt(); installPrompt = null; $("#install").hidden = true; } };
  watchForUpdates();
  const seen = store.get("version");
  if (seen && seen !== VERSION) {
    const news = WHATS_NEW.filter(([v]) => v > seen).map(([v, t]) => `• ${t}`).join("\n");
    if (news) setTimeout(() => alert(`DataClerk is updated to ${VERSION}.\n\nWhat's new:\n${news}`), 600);
  }
  store.set("version", VERSION);
}
