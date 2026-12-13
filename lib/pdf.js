// Writes the report as a PDF (A4 landscape) using the built-in Helvetica fonts.
// Characters outside the Western European set are simplified (accents dropped) or shown as '?'.

const HELV = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
  1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
  667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
  333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
  556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
];
const HELV_B = [
  278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611,
  975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778,
  667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556,
  333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611,
  611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584,
];
const SPECIAL = { 0x20ac: 0x80, 0x2026: 0x85, 0x2018: 0x91, 0x2019: 0x92, 0x201c: 0x93, 0x201d: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97 };
const SPECIAL_W = { 0x80: 556, 0x85: 1000, 0x91: 222, 0x92: 222, 0x93: 333, 0x94: 333, 0x95: 350, 0x96: 556, 0x97: 1000, 0xa0: 278 };

let lossy = false; // set when a character had to be shown as '?'

function toCodes(str) {
  const out = [];
  const s = String(str == null ? '' : str);
  for (const ch of s) {
    let cp = ch.codePointAt(0);
    if (cp >= 32 && cp < 127) { out.push(cp); continue; }
    if (SPECIAL[cp]) { out.push(SPECIAL[cp]); continue; }
    if (cp >= 160 && cp <= 255) { out.push(cp); continue; }
    if (cp < 32) { out.push(32); continue; }
    const base = ch.normalize('NFKD').replace(/[̀-ͯ]/g, '');
    let pushed = false;
    for (const b of base) {
      cp = b.codePointAt(0);
      if (cp >= 32 && cp < 127) { out.push(cp); pushed = true; } else if (cp >= 160 && cp <= 255) { out.push(cp); pushed = true; }
    }
    if (!pushed) { out.push(63); lossy = true; } // '?'
  }
  return out;
}

function charW(code, bold) {
  if (code >= 32 && code <= 126) return (bold ? HELV_B : HELV)[code - 32];
  return SPECIAL_W[code] || 556;
}

function width(codes, bold, size) {
  let w = 0;
  for (const c of codes) w += charW(c, bold);
  return (w * size) / 1000;
}

function fit(str, maxW, bold, size) {
  let codes = toCodes(str);
  if (width(codes, bold, size) <= maxW) return codes;
  const ell = 0x85;
  while (codes.length && width(codes, bold, size) + charW(ell, bold) * size / 1000 > maxW) codes = codes.slice(0, -1);
  return [...codes, ell];
}

function pdfStr(codes) {
  let s = '(';
  for (const c of codes) {
    if (c === 0x28 || c === 0x29 || c === 0x5c) s += '\\' + String.fromCharCode(c);
    else if (c >= 32 && c < 127) s += String.fromCharCode(c);
    else s += '\\' + c.toString(8).padStart(3, '0');
  }
  return s + ')';
}

const COLOR = {
  text: '0.13 0.13 0.13', muted: '0.40 0.40 0.40', title: '0.12 0.16 0.27',
  header: '0.910 0.918 0.965', ok: '0.776 0.937 0.808', bad: '1 0.780 0.808', warn: '1 0.922 0.612',
  line: '0.75 0.75 0.75',
};

const PAGE_W = 841.89;
const PAGE_H = 595.28;
const M = 32;
const USABLE = PAGE_W - 2 * M;
const FOOTER_H = 22;
const ROW_H = 15;
const HEAD_H = 20;
const FS = 8;

function wrap2(label, maxW, bold, size) {
  if (width(toCodes(label), bold, size) <= maxW) return [label];
  const words = label.split(' ');
  for (let i = words.length - 1; i > 0; i--) {
    const a = words.slice(0, i).join(' ');
    const b = words.slice(i).join(' ');
    if (width(toCodes(a), bold, size) <= maxW) return [a, b];
  }
  return [label];
}

export function buildPdf(report) {
  lossy = false;
  const pages = [];
  let ops = null;
  let y = 0;

  const newPage = () => {
    ops = [];
    pages.push(ops);
    y = PAGE_H - M;
  };
  const text = (str, x, yy, { bold = false, italic = false, size = FS, color = COLOR.text, maxW = 0, align = 'left', boxW = 0, shrink = false } = {}) => {
    if (shrink && maxW) {
      const full = toCodes(str);
      while (size > 6.3 && width(full, bold, size) > maxW) size -= 0.5;
    }
    const codes = maxW ? fit(str, maxW, bold, size) : toCodes(str);
    let xx = x;
    if (align === 'center' && boxW) xx = x + (boxW - width(codes, bold, size)) / 2;
    const font = bold ? '/F2' : italic ? '/F3' : '/F1';
    ops.push(`BT ${font} ${size} Tf ${color} rg ${xx.toFixed(2)} ${yy.toFixed(2)} Td ${pdfStr(codes)} Tj ET`);
  };
  const rect = (x, yy, w, h, color) => ops.push(`${color} rg ${x.toFixed(2)} ${yy.toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re f`);
  const hline = (x1, x2, yy) => ops.push(`${COLOR.line} RG 0.5 w ${x1.toFixed(2)} ${yy.toFixed(2)} m ${x2.toFixed(2)} ${yy.toFixed(2)} l S`);
  const vline = (x, y1, y2) => ops.push(`${COLOR.line} RG 0.5 w ${x.toFixed(2)} ${y1.toFixed(2)} m ${x.toFixed(2)} ${y2.toFixed(2)} l S`);

  newPage();
  // Title block
  text(report.title, M, y - 16, { bold: true, size: 17, color: COLOR.title });
  y -= 22;
  text(report.meetingTitle, M, y - 12, { size: 11.5, color: COLOR.muted, maxW: USABLE });
  y -= 24;
  // Meta in two columns
  const colW = USABLE / 2;
  const metaRows = Math.ceil(report.meta.length / 2);
  for (let i = 0; i < report.meta.length; i++) {
    const col = i < metaRows ? 0 : 1;
    const row = i < metaRows ? i : i - metaRows;
    const [label, value] = report.meta[i];
    const x = M + col * colW;
    const yy = y - 10 - row * 12.5;
    const lab = `${label}: `;
    text(lab, x, yy, { bold: true, size: 8.5 });
    const lw = width(toCodes(lab), true, 8.5);
    text(value, x + lw, yy, { size: 8.5, maxW: colW - lw - 10 });
  }
  y -= metaRows * 12.5 + 8;
  for (const n of report.notes) {
    text(n, M, y - 8, { italic: true, size: 7.5, color: COLOR.muted, maxW: USABLE });
    y -= 11;
  }
  y -= 4;

  for (const sec of report.sections) {
    const totalW = sec.columns.reduce((a, c) => a + c.w, 0);
    const widths = sec.columns.map((c) => (c.w / totalW) * USABLE);
    const xs = [];
    widths.reduce((x, w) => { xs.push(x); return x + w; }, M);

    const drawHeader = () => {
      rect(M, y - HEAD_H, USABLE, HEAD_H, COLOR.header);
      sec.columns.forEach((c, i) => {
        const lines = wrap2(c.label, widths[i] - 4, true, 7.5);
        const opts = { bold: true, size: 7.5, maxW: widths[i] - 4, align: 'center', boxW: widths[i] - 4 };
        if (lines.length === 1) text(lines[0], xs[i] + 2, y - HEAD_H + 7, opts);
        else { text(lines[0], xs[i] + 2, y - 8.5, opts); text(lines[1], xs[i] + 2, y - 16.5, opts); }
      });
      hline(M, M + USABLE, y);
      hline(M, M + USABLE, y - HEAD_H);
      return HEAD_H;
    };
    const tableTopOnPage = [];
    const closeGrid = (top, bottom) => {
      for (const x of xs) vline(x, top, bottom);
      vline(M + USABLE, top, bottom);
    };

    if (sec.heading) {
      if (y - 18 - HEAD_H - ROW_H < M + FOOTER_H) newPage();
      text(sec.heading, M, y - 13, { bold: true, size: 10.5, color: COLOR.title, maxW: USABLE });
      y -= 20;
    } else if (y - HEAD_H - ROW_H < M + FOOTER_H) newPage();

    let top = y;
    y -= drawHeader();
    tableTopOnPage.push(top);
    for (const r of sec.rows) {
      if (y - ROW_H < M + FOOTER_H) {
        closeGrid(top, y);
        newPage();
        top = y;
        y -= drawHeader();
      }
      sec.columns.forEach((c, i) => {
        const v = r[c.key] || { t: '' };
        if (c.type === 'status' && v.st && COLOR[v.st]) rect(xs[i], y - ROW_H, widths[i], ROW_H, COLOR[v.st]);
        const centered = c.type !== 'text';
        text(v.t, xs[i] + 3, y - ROW_H + 4.6, { size: FS, maxW: widths[i] - 6, align: centered ? 'center' : 'left', boxW: widths[i] - 6, shrink: true });
      });
      y -= ROW_H;
      hline(M, M + USABLE, y);
    }
    closeGrid(top, y);
    y -= 14;
  }

  if (lossy) {
    if (y - 12 < M + FOOTER_H) newPage();
    text('Some names use letters this PDF cannot display (shown as ?). The Excel and Word versions show them correctly.', M, y - 6, { italic: true, size: 7.5, color: COLOR.muted, maxW: USABLE });
    y -= 14;
  }

  // Footers (need the page count)
  const stamp = new Date(report.generatedAt || Date.now());
  const pad = (n) => String(n).padStart(2, '0');
  const stampTxt = `${pad(stamp.getDate())}-${pad(stamp.getMonth() + 1)}-${stamp.getFullYear()} ${pad(stamp.getHours())}:${pad(stamp.getMinutes())}`;
  pages.forEach((p, i) => {
    ops = p;
    const t = `Page ${i + 1} of ${pages.length}   |   ${report.final ? 'Final report' : 'Live report, updated'} ${stampTxt}   |   Generated by Teams Attendance Recorder`;
    text(t, M, M - 4, { size: 7, color: COLOR.muted, align: 'center', boxW: USABLE });
  });

  // Assemble the PDF file
  const objs = [];
  const add = (s) => { objs.push(s); return objs.length; };
  const catalogId = add(null);
  const pagesId = add(null);
  const f1 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
  const f2 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
  const f3 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Oblique /Encoding /WinAnsiEncoding >>');
  const pageIds = [];
  for (const p of pages) {
    const content = p.join('\n');
    const cId = add(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`);
    pageIds.push(add(`<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${PAGE_W} ${PAGE_H}] /Resources << /Font << /F1 ${f1} 0 R /F2 ${f2} 0 R /F3 ${f3} 0 R >> >> /Contents ${cId} 0 R >>`));
  }
  objs[catalogId - 1] = `<< /Type /Catalog /Pages ${pagesId} 0 R >>`;
  objs[pagesId - 1] = `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageIds.length} >>`;
  const d = stamp;
  const pdfDate = `D:${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`;
  const infoId = add(`<< /Title ${pdfStr(toCodes(report.meetingTitle + ' - Attendance'))} /Producer (Teams Attendance Recorder) /Creator (Teams Attendance Recorder) /CreationDate (${pdfDate}) >>`);

  let out = '%PDF-1.4\n%\xE2\xE3\xCF\xD3\n';
  const offsets = [];
  objs.forEach((o, i) => {
    offsets.push(out.length);
    out += `${i + 1} 0 obj\n${o}\nendobj\n`;
  });
  const xref = out.length;
  out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  for (const off of offsets) out += `${String(off).padStart(10, '0')} 00000 n \n`;
  out += `trailer\n<< /Size ${objs.length + 1} /Root ${catalogId} 0 R /Info ${infoId} 0 R >>\nstartxref\n${xref}\n%%EOF\n`;

  const bytes = new Uint8Array(out.length);
  for (let i = 0; i < out.length; i++) bytes[i] = out.charCodeAt(i) & 0xff;
  return bytes;
}
