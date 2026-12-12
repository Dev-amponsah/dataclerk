// DataClerk web app – a company's own Word payslip template (.docx), filled on the device.
// Blanks: «Name», {{Name}} or [[Name]] – the same as the Windows app. A blank split across Word runs is joined
// (that paragraph keeps the formatting of its first run).

const BLANK = /«\s*([^«»]{1,80}?)\s*»|\{\{\s*([^{}]{1,80}?)\s*\}\}|\[\[\s*([^\[\]]{1,80}?)\s*\]\]/g;
const PARTS = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;

export const norm = (k) => String(k).toLowerCase().replace(/[^a-z0-9]/g, "");
const xmlText = (s) => String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const unXml = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");

function fillXml(xml, lookup, missing) {
  return xml.replace(/<w:p[ >][\s\S]*?<\/w:p>/g, (paragraph) => {
    const pieces = [...paragraph.matchAll(/(<w:t(?:\s[^>]*)?>)([\s\S]*?)(<\/w:t>)/g)];
    if (!pieces.length) return paragraph;
    const whole = pieces.map((m) => unXml(m[2])).join("");
    if (!BLANK.test(whole)) { BLANK.lastIndex = 0; return paragraph; }
    BLANK.lastIndex = 0;
    const filled = whole.replace(BLANK, (_all, a, b, c) => {
      const name = a || b || c;
      const value = lookup[norm(name)];
      if (value === undefined) { missing.add(name); return ""; }
      return String(value);
    });
    let first = true;
    return paragraph.replace(/(<w:t)((?:\s[^>]*)?)>([\s\S]*?)(<\/w:t>)/g, (_m, open, attrs, _old, close) => {
      if (first) {
        first = false;
        const keep = /xml:space=/.test(attrs) ? attrs : `${attrs} xml:space="preserve"`;
        return `${open}${keep}>${xmlText(filled)}${close}`;
      }
      return `${open}${attrs}>${close}`;
    });
  });
}

/** The blanks a template asks for. */
export function templateBlanks(bytes) {
  const { unzipSync, strFromU8 } = window.fflate;
  const files = unzipSync(bytes);
  const names = new Set();
  for (const [path, data] of Object.entries(files)) {
    if (!PARTS.test(path)) continue;
    const text = strFromU8(data).replace(/<[^>]+>/g, "");
    for (const m of unXml(text).matchAll(BLANK)) names.add(m[1] || m[2] || m[3]);
  }
  return [...names];
}

/** Fill a .docx template; returns {bytes, missing: [names not in values]}. */
export function fillDocx(bytes, values) {
  const { unzipSync, zipSync, strFromU8, strToU8 } = window.fflate;
  const lookup = Object.fromEntries(Object.entries(values).map(([k, v]) => [norm(k), v]));
  const files = unzipSync(bytes);
  const missing = new Set();
  for (const path of Object.keys(files)) {
    if (PARTS.test(path)) files[path] = strToU8(fillXml(strFromU8(files[path]), lookup, missing));
  }
  return { bytes: zipSync(files, { level: 6 }), missing: [...missing] };
}
