// DataClerk web app – payslip PDFs and PDF tools (pdf-lib; AES-256 locks). Everything runs on the device.

const A4 = [595.28, 841.89];
const TEAL = [0.059, 0.463, 0.431], DARK = [0.043, 0.31, 0.29], SOFT = [0.906, 0.957, 0.945];
const GREY = [0.353, 0.392, 0.471], LINE = [0.773, 0.847, 0.831];

export const money = (v) => (Number(v) || 0).toLocaleString("en-GH", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

// Standard PDF fonts only know Western characters; keep the rest readable instead of failing.
const safe = (text) => String(text ?? "").replace(/[₵¢]/g, "GHS ").replace(/[‘’]/g, "'").replace(/[“”]/g, '"')
  .replace(/[–—]/g, "-").replace(/[^\x20-\x7E\xA0-\xFF]/g, "?");

export const normKey = (k) => String(k).toLowerCase().replace(/[^a-z0-9]/g, "");

function wrap(textValue, width) {
  const words = String(textValue).split(/\s+/), lines = [];
  let line = "";
  for (const word of words) {
    if ((line + " " + word).trim().length > width) { lines.push(line.trim()); line = word; } else line += " " + word;
  }
  if (line.trim()) lines.push(line.trim());
  return lines;
}

const ONES = ["", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven", "twelve", "thirteen",
  "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"];
const TENS = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"];
function belowThousand(n) {
  const parts = [];
  if (n >= 100) { parts.push(`${ONES[Math.floor(n / 100)]} hundred`); n %= 100; if (n) parts.push("and"); }
  if (n >= 20) parts.push(TENS[Math.floor(n / 10)] + (n % 10 ? `-${ONES[n % 10]}` : ""));
  else if (n) parts.push(ONES[n]);
  return parts.join(" ");
}

/** 10700 → "Ten thousand, seven hundred Ghana cedis" (same words as the Windows app). */
export function amountInWords(value) {
  const amount = Math.round(Number(value) * 100) / 100;
  if (!isFinite(amount) || amount < 0 || amount >= 1e12) return "";
  let cedis = Math.floor(amount), pesewas = Math.round((amount - cedis) * 100);
  if (pesewas === 100) { cedis += 1; pesewas = 0; }
  const words = [];
  let rest = cedis;
  for (const [size, name] of [[1e9, "billion"], [1e6, "million"], [1e3, "thousand"], [1, ""]]) {
    if (rest >= size) { const chunk = Math.floor(rest / size); rest %= size; words.push((belowThousand(chunk) + (name ? " " + name : "")).trim()); }
  }
  let said = words.length ? words.join(", ") : "zero";
  if (cedis % 1000 && cedis % 1000 < 100 && words.length > 1) said = words.slice(0, -1).join(", ") + " and " + words[words.length - 1];
  said += " Ghana cedi" + (cedis === 1 ? "" : "s");
  if (pesewas) said += ` and ${belowThousand(pesewas)} pesewa` + (pesewas === 1 ? "" : "s");
  return said[0].toUpperCase() + said.slice(1);
}

export function tools(PDFLib) {
  const { PDFDocument, StandardFonts, rgb, PageSizes } = PDFLib;
  const colour = (c) => rgb(c[0], c[1], c[2]);

  async function embedLogo(doc, logo) {
    if (!logo) return null;
    try {
      const bytes = typeof logo === "string" ? Uint8Array.from(atob(logo.split(",")[1]), (c) => c.charCodeAt(0)) : logo;
      const isPng = bytes[0] === 0x89 && bytes[1] === 0x50;
      return isPng ? await doc.embedPng(bytes) : await doc.embedJpg(bytes);
    } catch (e) { return null; }
  }

  const hexColour = (hex) => {
    const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || "").trim());
    const v = m ? m[1] : "0A2A5E";
    return [parseInt(v.slice(0, 2), 16) / 255, parseInt(v.slice(2, 4), 16) / 255, parseInt(v.slice(4, 6), 16) / 255];
  };

  /** One A4 payslip (same layout as the Windows app). p = calculatePerson(...);
   *  info = {organisation, month, logo, address, colour, contact, signatory}. */
  async function payslip(p, info, password = "") {
    const doc = await PDFDocument.create();
    doc.setTitle(safe(`Payslip ${p.name} ${info.month}`));
    doc.setProducer("DataClerk");
    const page = doc.addPage(A4);
    const regular = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);
    const BRAND = hexColour(info.colour), GOLD = [0.788, 0.635, 0.153], INK = [0.106, 0.137, 0.2];
    const MUTED = [0.373, 0.42, 0.494], RULE = [0.835, 0.863, 0.902], PALE = [0.953, 0.965, 0.98], WHITE = [1, 1, 1];
    const left = 51, width = A4[0] - 102;
    const text = (t, x, yy, size = 9.5, font = regular, c = INK) =>
      page.drawText(safe(t), { x, y: yy, size, font, color: colour(c) });
    const right = (t, xr, yy, size = 9.5, font = regular, c = INK) =>
      text(t, xr - font.widthOfTextAtSize(safe(t), size), yy, size, font, c);
    const box = (x, yy, w, h, fill, border) => page.drawRectangle({ x, y: yy, width: w, height: h,
      color: fill ? colour(fill) : undefined, borderColor: border ? colour(border) : undefined, borderWidth: border ? 0.6 : 0 });
    let y = A4[1] - 51;

    // header band
    const bandH = 78;
    box(left, y - bandH, width, bandH, BRAND);
    box(left, y - bandH - 3, width, 3, GOLD);
    let x = left + 14;
    const logo = await embedLogo(doc, info.logo);
    if (logo) {
      const h = 46, w = Math.min((logo.width / logo.height) * h, 120);
      box(x, y - bandH / 2 - h / 2 - 6, w + 12, h + 12, WHITE);
      page.drawImage(logo, { x: x + 6, y: y - bandH / 2 - h / 2, width: w, height: h });
      x += w + 26;
    }
    text(info.organisation || "Payslip", x, y - 34, 16, bold, WHITE);
    if (info.address) text(info.address, x, y - 50, 8.5, regular, [0.9, 0.925, 0.96]);
    right("PAYSLIP", left + width - 14, y - 34, 19, bold, WHITE);
    if (info.month) right(info.month, left + width - 14, y - 50, 9, regular, [0.9, 0.925, 0.96]);
    y -= bandH + 18;

    // employee details
    const details = [["Employee", p.name], ["Staff ID", p.staffId], ["Pay period", info.month], ["Residency", p.resident],
      ["Phone", p.phone], ["Email", p.email]].filter(([, v]) => v);
    const rows = Math.ceil(details.length / 2), rowH = 24;
    box(left, y - rows * rowH, width, rows * rowH, PALE, RULE);
    details.forEach(([k, v], i) => {
      const col = i % 2, row = Math.floor(i / 2), xx = left + 10 + col * (width / 2), yy = y - row * rowH - 15;
      text(k, xx, yy, 7.5, regular, MUTED);
      text(String(v).slice(0, 34), xx + 78, yy, 10, bold);
      if (row < rows - 1 && col === 0) page.drawLine({ start: { x: left, y: y - (row + 1) * rowH },
        end: { x: left + width, y: y - (row + 1) * rowH }, thickness: 0.4, color: colour(RULE) });
    });
    y -= rows * rowH + 18;

    // earnings and deductions, same height
    const earnings = [["Basic salary", p.basic], ["Allowances", p.allowances], ["Bonus", p.bonus], ["Overtime", p.overtime]]
      .filter(([, v]) => v);
    const deductions = [["SSNIT (5.5%)", p.ssnit], ["PAYE", p.paye], ["Bonus tax", p.bonusTax], ["Overtime tax", p.overtimeTax],
      ["Tier 3 (provident)", p.tier3], ["Other deductions", p.other]].filter(([, v]) => v);
    const tall = Math.max(earnings.length, deductions.length, 5), half = width / 2 - 6, line = 21;
    const table = (x0, heading, lines, totalLabel, total) => {
      let yy = y;
      box(x0, yy - 24, half, 24, BRAND);
      text(heading, x0 + 8, yy - 16, 9.5, bold, WHITE);
      right("GHS", x0 + half - 8, yy - 16, 9.5, bold, WHITE);
      yy -= 24;
      for (let i = 0; i < tall; i++) {
        if (lines[i]) { text(lines[i][0], x0 + 8, yy - 14, 9.5); right(money(lines[i][1]), x0 + half - 8, yy - 14, 9.5); }
        yy -= line;
        page.drawLine({ start: { x: x0, y: yy }, end: { x: x0 + half, y: yy }, thickness: 0.3, color: colour(RULE) });
      }
      box(x0, yy - 26, half, 26, PALE);
      page.drawLine({ start: { x: x0, y: yy }, end: { x: x0 + half, y: yy }, thickness: 0.8, color: colour(BRAND) });
      text(totalLabel, x0 + 8, yy - 17, 9.5, bold);
      right(money(total), x0 + half - 8, yy - 17, 9.5, bold);
      box(x0, yy - 26, half, y - yy + 26, null, RULE);
      return yy - 26;
    };
    const bottom = table(left, "Earnings", earnings, "Gross pay", p.gross);
    table(left + half + 12, "Deductions", deductions, "Total deductions", p.deductions);
    y = bottom - 18;

    // summary and net pay
    const sumH = 52, wA = width * 0.28, wC = width * 0.44;
    box(left, y - sumH, wA * 2, sumH, PALE, RULE);
    page.drawLine({ start: { x: left + wA, y: y - sumH }, end: { x: left + wA, y }, thickness: 0.6, color: colour(RULE) });
    box(left + wA * 2, y - sumH, wC, sumH, BRAND);
    text("Gross pay", left + 12, y - 16, 8, regular, MUTED);
    text(`GHS ${money(p.gross)}`, left + 12, y - 38, 13, bold);
    text("Total deductions", left + wA + 12, y - 16, 8, regular, MUTED);
    text(`GHS ${money(p.deductions)}`, left + wA + 12, y - 38, 13, bold);
    text("NET PAY", left + wA * 2 + 12, y - 16, 9, bold, WHITE);
    text(`GHS ${money(p.net)}`, left + wA * 2 + 12, y - 41, 18, bold, WHITE);
    y -= sumH + 13;
    const said = amountInWords(p.net);
    if (said) text(`Net pay in words: ${said} only.`, left + 4, y, 8.5, regular, MUTED);
    y -= 24;

    // employer contributions
    const employer = [["Employer SSNIT (13%)", p.employerSsnit], ["Tier 2 (5%)", p.tier2], ["Chargeable income", p.chargeable]]
      .filter(([, v]) => v);
    if (employer.length) {
      text("Paid by the employer and for your records", left, y, 9, bold, BRAND);
      page.drawLine({ start: { x: left, y: y - 5 }, end: { x: left + half, y: y - 5 }, thickness: 0.8, color: colour(BRAND) });
      y -= 21;
      for (const [k, v] of employer) {
        text(k, left + 2, y, 9.5);
        right(`GHS ${money(v)}`, left + half, y, 9.5);
        page.drawLine({ start: { x: left, y: y - 6 }, end: { x: left + half, y: y - 6 }, thickness: 0.3, color: colour(RULE) });
        y -= 19;
      }
      y -= 12;
    }

    // notes, signatures, footer
    const note = "This payslip is confidential. If anything on it looks wrong, please reply to the email it came with or contact "
      + (info.contact || "the payroll office") + ".";
    wrap(note, 98).forEach((part, i) => text(part, left + 4, y - i * 11, 8, regular, MUTED));
    y -= 58;
    page.drawLine({ start: { x: left, y }, end: { x: left + width * 0.4, y }, thickness: 0.6, color: colour(MUTED) });
    page.drawLine({ start: { x: left + width * 0.6, y }, end: { x: left + width, y }, thickness: 0.6, color: colour(MUTED) });
    text(info.signatory || "Prepared by (Payroll)", left, y - 11, 8, regular, MUTED);
    text("Approved by", left + width * 0.6, y - 11, 8, regular, MUTED);
    const foot = `Computer-generated payslip - made with DataClerk on ${new Date().toLocaleDateString("en-GB")}`;
    text(foot, left + width / 2 - regular.widthOfTextAtSize(foot, 7.5) / 2, y - 38, 7.5, regular, MUTED);
    if (password) lock(doc, password);
    return doc.save();
  }

  /** A company's PDF payslip with form fields named after the columns (Name, Net Pay …): filled, flattened, locked. */
  async function fillPdfForm(templateBytes, values, password = "") {
    const doc = await PDFDocument.load(templateBytes);
    const form = doc.getForm();
    const lookup = Object.fromEntries(Object.entries(values).map(([k, v]) => [normKey(k), v]));
    let filled = 0;
    for (const field of form.getFields()) {
      const value = lookup[normKey(field.getName())];
      if (value === undefined || typeof field.setText !== "function") continue;
      field.setText(safe(value));
      filled++;
    }
    form.flatten();
    if (password) lock(doc, password);
    return { bytes: await doc.save(), filled };
  }

  async function pdfFormFields(templateBytes) {
    const doc = await PDFDocument.load(templateBytes);
    return doc.getForm().getFields().map((f) => f.getName());
  }

  function lock(doc, password) {
    doc.encrypt({ userPassword: password, ownerPassword: randomText(24), permissions: { printing: "highResolution", copying: true } });
  }

  async function lockPdf(bytes, password) {
    const doc = await PDFDocument.load(bytes);
    lock(doc, password);
    return doc.save();
  }

  async function picturesToPdf(pictures, fitA4 = true) {
    const doc = await PDFDocument.create();
    for (const bytes of pictures) {
      const isPng = bytes[0] === 0x89 && bytes[1] === 0x50;
      const image = isPng ? await doc.embedPng(bytes) : await doc.embedJpg(bytes);
      if (!fitA4) {
        const page = doc.addPage([image.width, image.height]);
        page.drawImage(image, { x: 0, y: 0, width: image.width, height: image.height });
        continue;
      }
      const landscape = image.width > image.height;
      const size = landscape ? [A4[1], A4[0]] : A4;
      const page = doc.addPage(size);
      const margin = 24;
      const scale = Math.min((size[0] - 2 * margin) / image.width, (size[1] - 2 * margin) / image.height);
      const w = image.width * scale, h = image.height * scale;
      page.drawImage(image, { x: (size[0] - w) / 2, y: (size[1] - h) / 2, width: w, height: h });
    }
    return doc.save();
  }

  async function mergePdfs(files) {
    const out = await PDFDocument.create();
    for (const bytes of files) {
      const doc = await PDFDocument.load(bytes);
      const pages = await out.copyPages(doc, doc.getPageIndices());
      pages.forEach((p) => out.addPage(p));
    }
    return out.save();
  }

  async function pageCount(bytes) {
    return (await PDFDocument.load(bytes)).getPageCount();
  }

  /** ranges like "1-3, 5, 8-" → one new PDF per range */
  async function splitPdf(bytes, ranges) {
    const doc = await PDFDocument.load(bytes);
    const count = doc.getPageCount();
    const groups = parsePages(ranges, count);
    const results = [];
    for (const group of groups) {
      const out = await PDFDocument.create();
      const pages = await out.copyPages(doc, group.map((n) => n - 1));
      pages.forEach((p) => out.addPage(p));
      results.push({ pages: group, bytes: await out.save() });
    }
    return results;
  }

  /** A sheet as a tidy PDF table: landscape A4, header on every page, long text shortened. */
  async function tablePdf(title, columns, rows) {
    const doc = await PDFDocument.create();
    const regular = await doc.embedFont(StandardFonts.Helvetica), bold = await doc.embedFont(StandardFonts.HelveticaBold);
    const size = [A4[1], A4[0]], margin = 36, usable = size[0] - 2 * margin, fs = 8, rowH = 14;
    const cell = (v) => safe(v instanceof Date ? v.toISOString().slice(0, 10) : typeof v === "number" ? money(v).replace(/\.00$/, Number.isInteger(v) ? "" : ".00") : v ?? "");
    const natural = columns.map((c) => Math.min(Math.max(bold.widthOfTextAtSize(safe(c), fs),
      ...rows.slice(0, 200).map((r) => regular.widthOfTextAtSize(cell(r[c]), fs))) + 10, 220));
    const total = natural.reduce((a, b) => a + b, 0);
    const widths = natural.map((w) => (total > usable ? w * usable / total : w));
    const fit = (t, w, font) => { if (font.widthOfTextAtSize(t, fs) <= w - 6) return t; while (t.length > 1 && font.widthOfTextAtSize(t + "…", fs) > w - 6) t = t.slice(0, -1); return t + "..."; };
    let page, y, n = 0;
    const header = () => {
      page = doc.addPage(size); n++;
      y = size[1] - margin;
      page.drawText(safe(title), { x: margin, y, size: 12, font: bold, color: colour(DARK) });
      page.drawText(`Page ${n}`, { x: size[0] - margin - 40, y, size: 8, font: regular, color: colour(GREY) });
      y -= 22;
      page.drawRectangle({ x: margin, y: y - 4, width: usable, height: rowH, color: colour(SOFT) });
      let x = margin;
      columns.forEach((c, i) => { page.drawText(fit(safe(c), widths[i], bold), { x: x + 3, y, size: fs, font: bold }); x += widths[i]; });
      y -= rowH;
    };
    header();
    for (const r of rows) {
      if (y < margin) header();
      let x = margin;
      columns.forEach((c, i) => {
        const t = fit(cell(r[c]), widths[i], regular);
        const isNum = typeof r[c] === "number";
        page.drawText(t, { x: isNum ? x + widths[i] - 3 - regular.widthOfTextAtSize(t, fs) : x + 3, y, size: fs, font: regular });
        x += widths[i];
      });
      page.drawLine({ start: { x: margin, y: y - 4 }, end: { x: margin + usable, y: y - 4 }, thickness: 0.3, color: colour(LINE) });
      y -= rowH;
    }
    return doc.save();
  }

  return { payslip, fillPdfForm, pdfFormFields, lockPdf, picturesToPdf, mergePdfs, splitPdf, pageCount, tablePdf };
}

export function parsePages(text, count) {
  const parts = String(text || "").split(/[,;]+/).map((s) => s.trim()).filter(Boolean);
  if (!parts.length) return Array.from({ length: count }, (_, i) => [i + 1]);    // every page on its own
  return parts.map((part) => {
    const m = part.match(/^(\d+)\s*(?:-\s*(\d*))?$/);
    if (!m) throw new Error(`“${part}” is not a page or range – write it like 1-3, 5, 8-`);
    const start = Number(m[1]);
    const end = m[2] === undefined ? start : m[2] === "" ? count : Number(m[2]);
    if (start < 1 || end > count || start > end) throw new Error(`Pages ${part} are not in this PDF (it has ${count}).`);
    return Array.from({ length: end - start + 1 }, (_, i) => start + i);
  });
}

export function randomText(length = 16) {
  const letters = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789";
  const bytes = crypto.getRandomValues(new Uint8Array(length));
  return Array.from(bytes, (b) => letters[b % letters.length]).join("");
}
