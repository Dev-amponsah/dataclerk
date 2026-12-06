// DataClerk web app – payslip PDFs and PDF tools (pdf-lib; AES-256 locks). Everything runs on the device.

const A4 = [595.28, 841.89];
const TEAL = [0.059, 0.463, 0.431], DARK = [0.043, 0.31, 0.29], SOFT = [0.906, 0.957, 0.945];
const GREY = [0.353, 0.392, 0.471], LINE = [0.773, 0.847, 0.831];

export const money = (v) => (Number(v) || 0).toLocaleString("en-GH", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

// Standard PDF fonts only know Western characters; keep the rest readable instead of failing.
const safe = (text) => String(text ?? "").replace(/[₵¢]/g, "GHS ").replace(/[‘’]/g, "'").replace(/[“”]/g, '"')
  .replace(/[–—]/g, "-").replace(/[^\x20-\x7E\xA0-\xFF]/g, "?");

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

  /** One payslip page. p = calculatePerson(...) result; info = {organisation, month, logo}. */
  async function payslip(p, info, password = "") {
    const doc = await PDFDocument.create();
    doc.setTitle(safe(`Payslip ${p.name} ${info.month}`));
    doc.setProducer("DataClerk");
    const page = doc.addPage(A4);
    const regular = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);
    const left = 48, width = A4[0] - 96;
    let y = A4[1] - 60;
    const text = (t, x, yy, size = 10, font = regular, c = [0, 0, 0]) =>
      page.drawText(safe(t), { x, y: yy, size, font, color: colour(c) });
    const right = (t, xr, yy, size = 10, font = regular, c = [0, 0, 0]) =>
      text(t, xr - font.widthOfTextAtSize(safe(t), size), yy, size, font, c);

    const logo = await embedLogo(doc, info.logo);
    let headX = left;
    if (logo) {
      const h = 42, w = (logo.width / logo.height) * h;
      page.drawImage(logo, { x: left, y: y - 30, width: w, height: h });
      headX = left + w + 14;
    }
    text(info.organisation || "Payslip", headX, y, 18, bold, DARK);
    text(`Payslip${info.month ? " - " + info.month : ""}`, headX, y - 16, 9, regular, GREY);
    y -= 56;

    const who = [["Name", p.name], ["Staff ID", p.staffId], ["Phone", p.phone], ["Email", p.email]].filter(([, v]) => v);
    who.forEach(([k, v], i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = left + col * (width / 2), yy = y - row * 18;
      text(k, x, yy, 9, regular, GREY);
      text(v, x + 70, yy, 10, bold);
    });
    y -= Math.ceil(who.length / 2) * 18 + 16;

    const block = (x, heading, rows, totalLabel, total) => {
      const w = width / 2 - 8;
      let yy = y;
      page.drawRectangle({ x, y: yy - 6, width: w, height: 22, color: colour(SOFT) });
      text(heading, x + 8, yy + 1, 10, bold);
      right("GHS", x + w - 8, yy + 1, 10, bold);
      yy -= 24;
      for (const [label, value] of rows) {
        if (!value) continue;
        text(label, x + 8, yy, 10);
        right(money(value), x + w - 8, yy, 10);
        yy -= 18;
      }
      page.drawLine({ start: { x, y: yy + 12 }, end: { x: x + w, y: yy + 12 }, thickness: 0.6, color: colour(LINE) });
      text(totalLabel, x + 8, yy - 2, 10, bold);
      right(money(total), x + w - 8, yy - 2, 10, bold);
      return yy - 2;
    };
    const earnings = [["Basic salary", p.basic], ["Allowances", p.allowances], ["Bonus", p.bonus], ["Overtime", p.overtime]];
    const deductions = [["SSNIT (5.5%)", p.ssnit], ["PAYE", p.paye], ["Bonus tax", p.bonusTax], ["Overtime tax", p.overtimeTax],
                        ["Tier 3 (provident)", p.tier3], ["Other deductions", p.other]];
    const a = block(left, "Earnings", earnings, "Gross pay", p.gross);
    const b = block(left + width / 2 + 8, "Deductions", deductions, "Total deductions", p.deductions);
    y = Math.min(a, b) - 30;

    page.drawRectangle({ x: left, y: y - 12, width, height: 40, color: colour(TEAL) });
    text("Net pay", left + 14, y + 2, 12, bold, [1, 1, 1]);
    right(`GHS ${money(p.net)}`, left + width - 14, y + 1, 15, bold, [1, 1, 1]);
    y -= 40;
    text(`For your records - Employer SSNIT (13%): GHS ${money(p.employerSsnit)}  -  Tier 2 (5%): GHS ${money(p.tier2)}  -  ` +
         `Chargeable income: GHS ${money(p.chargeable)}`, left, y, 8, regular, GREY);
    text(`Made with DataClerk on ${new Date().toLocaleDateString("en-GB")}.`, left, y - 14, 8, regular, GREY);
    if (password) lock(doc, password);
    return doc.save();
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

  return { payslip, lockPdf, picturesToPdf, mergePdfs, splitPdf, pageCount, tablePdf };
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
