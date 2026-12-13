// Writes the report as a real .xlsx workbook (two sheets: Attendance, Join-Leave Log).

import { zipFiles } from './zip.js';

const xmlEsc = (s) => String(s == null ? '' : s)
  .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

function colName(i) {
  let s = '';
  let n = i + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

// Style ids (cellXfs order in styles.xml below)
const S = {
  normal: 0, title: 1, label: 2, value: 3, header: 4, text: 5, num1: 6, int: 7,
  ok: 8, bad: 9, warn: 10, heading: 11, note: 12, time: 13, center: 14, subtitle: 15,
};

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="0.0"/><numFmt numFmtId="165" formatCode="hh:mm:ss AM/PM"/></numFmts>
<fonts count="6">
<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="16"/><color rgb="FF1F2A44"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="12"/><color rgb="FF1F2A44"/><name val="Calibri"/><family val="2"/></font>
<font><i/><sz val="10"/><color rgb="FF595959"/><name val="Calibri"/><family val="2"/></font>
<font><sz val="12"/><color rgb="FF404040"/><name val="Calibri"/><family val="2"/></font>
</fonts>
<fills count="6">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFE8EAF6"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFEB9C"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="16">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left"/></xf>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="1" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="5" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

function cellXml(ref, cell, style) {
  if (cell == null) return '';
  if (typeof cell.x === 'number' && Number.isFinite(cell.x)) {
    return `<c r="${ref}" s="${style}"><v>${cell.x}</v></c>`;
  }
  const t = cell.t == null ? '' : String(cell.t);
  const sp = /^\s|\s$/.test(t) ? ' xml:space="preserve"' : '';
  return `<c r="${ref}" s="${style}" t="inlineStr"><is><t${sp}>${xmlEsc(t)}</t></is></c>`;
}

function bodyStyle(col, cell) {
  if (col.type === 'status') return S[cell.st] ?? S.center;
  if (typeof cell.x === 'number') {
    if (col.type === 'num1') return S.num1;
    if (col.type === 'int') return S.int;
    if (col.type === 'time') return S.time;
  }
  if (col.type === 'time' || col.type === 'int' || col.type === 'num1') return S.center;
  return S.text;
}

function sheetXml({ rows, widths, freezeAfterRow, autoFilter, merges, landscape = true }) {
  const out = [];
  out.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
  out.push('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">');
  out.push('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
  if (freezeAfterRow) {
    out.push(`<sheetViews><sheetView workbookViewId="0"><pane ySplit="${freezeAfterRow}" topLeftCell="A${freezeAfterRow + 1}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A${freezeAfterRow + 1}" sqref="A${freezeAfterRow + 1}"/></sheetView></sheetViews>`);
  } else {
    out.push('<sheetViews><sheetView workbookViewId="0"/></sheetViews>');
  }
  out.push('<sheetFormatPr defaultRowHeight="15"/>');
  out.push('<cols>' + widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('') + '</cols>');
  out.push('<sheetData>');
  rows.forEach((r, ri) => {
    const rn = ri + 1;
    const ht = r.height ? ` ht="${r.height}" customHeight="1"` : '';
    out.push(`<row r="${rn}"${ht}>` + r.cells.map((c, ci) => (c ? cellXml(colName(ci) + rn, c.cell, c.s) : '')).join('') + '</row>');
  });
  out.push('</sheetData>');
  if (autoFilter) out.push(`<autoFilter ref="${autoFilter}"/>`);
  if (merges && merges.length) out.push(`<mergeCells count="${merges.length}">` + merges.map((m) => `<mergeCell ref="${m}"/>`).join('') + '</mergeCells>');
  out.push('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>');
  out.push(`<pageSetup paperSize="9" orientation="${landscape ? 'landscape' : 'portrait'}" fitToWidth="1" fitToHeight="0"/>`);
  out.push('</worksheet>');
  return out.join('');
}

export async function buildXlsx(report) {
  // ----- Sheet 1: Attendance -----
  const rows = [];
  const maxCols = Math.max(...report.sections.map((s) => s.columns.length), 4);
  const lastCol = colName(maxCols - 1);
  const merges = [];
  rows.push({ cells: [{ cell: { t: report.title }, s: S.title }], height: 24 });
  merges.push(`A1:${lastCol}1`);
  rows.push({ cells: [{ cell: { t: report.meetingTitle }, s: S.subtitle }], height: 18 });
  merges.push(`A2:${lastCol}2`);
  rows.push({ cells: [] });
  for (const [label, value] of report.meta) {
    const rn = rows.length + 1;
    rows.push({ cells: [{ cell: { t: label }, s: S.label }, null, { cell: { t: value }, s: S.value }] });
    merges.push(`A${rn}:B${rn}`);
    merges.push(`C${rn}:${lastCol}${rn}`);
  }
  for (const n of report.notes) {
    const rn = rows.length + 1;
    rows.push({ cells: [{ cell: { t: n }, s: S.note }] });
    merges.push(`A${rn}:${lastCol}${rn}`);
  }

  let freezeAfterRow = 0;
  let autoFilter = '';
  const widths = new Array(maxCols).fill(10);

  report.sections.forEach((sec, si) => {
    rows.push({ cells: [] });
    if (sec.heading) {
      const rn = rows.length + 1;
      rows.push({ cells: [{ cell: { t: sec.heading }, s: S.heading }], height: 18 });
      merges.push(`A${rn}:${lastCol}${rn}`);
    }
    sec.columns.forEach((c, i) => { widths[i] = Math.max(widths[i], c.w + 2); });
    const headerRow = rows.length + 1;
    rows.push({ cells: sec.columns.map((c) => ({ cell: { t: c.label }, s: S.header })), height: 30 });
    if (si === 0) freezeAfterRow = headerRow;
    for (const r of sec.rows) {
      rows.push({ cells: sec.columns.map((c) => ({ cell: r[c.key] || { t: '' }, s: bodyStyle(c, r[c.key] || {}) })) });
    }
    if (si === 0) autoFilter = `A${headerRow}:${colName(sec.columns.length - 1)}${Math.max(headerRow + 1, rows.length)}`;
  });
  rows.push({ cells: [] });
  {
    const rn = rows.length + 1;
    rows.push({ cells: [{ cell: { t: 'Generated by Teams Attendance Recorder' }, s: S.note }] });
    merges.push(`A${rn}:${lastCol}${rn}`);
  }

  // Column A also carries the long meta labels, which are merged across A:B, so keep it narrow.
  const sheet1 = sheetXml({ rows, widths, freezeAfterRow, autoFilter, merges });

  // ----- Sheet 2: Join-Leave Log -----
  const logRows = [];
  logRows.push({ cells: report.log.columns.map((c) => ({ cell: { t: c.label }, s: S.header })), height: 22 });
  for (const r of report.log.rows) {
    logRows.push({ cells: report.log.columns.map((c) => ({ cell: r[c.key] || { t: '' }, s: bodyStyle(c, r[c.key] || {}) })) });
  }
  const sheet2 = sheetXml({
    rows: logRows,
    widths: report.log.columns.map((c) => c.w + 2),
    freezeAfterRow: 1,
    autoFilter: `A1:${colName(report.log.columns.length - 1)}${Math.max(2, logRows.length)}`,
    merges: [],
    landscape: false,
  });

  const nowIso = new Date(report.generatedAt || Date.now()).toISOString().replace(/\.\d+Z$/, 'Z');
  const files = [
    {
      name: '[Content_Types].xml',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        + '<Default Extension="xml" ContentType="application/xml"/>'
        + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        + '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        + '</Types>',
    },
    {
      name: '_rels/.rels',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        + '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        + '</Relationships>',
    },
    {
      name: 'docProps/core.xml',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        + `<dc:title>${xmlEsc(report.meetingTitle)}</dc:title><dc:creator>Teams Attendance Recorder</dc:creator>`
        + `<dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>`
        + '</cp:coreProperties>',
    },
    {
      name: 'docProps/app.xml',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application></Properties>',
    },
    {
      name: 'xl/workbook.xml',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        + '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="20000" windowHeight="10000"/></bookViews>'
        + '<sheets><sheet name="Attendance" sheetId="1" r:id="rId1"/><sheet name="Join-Leave Log" sheetId="2" r:id="rId2"/></sheets>'
        + `<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Attendance!${absRef(autoFilter)}</definedName>`
        + `<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">'Join-Leave Log'!${absRef(`A1:${colName(report.log.columns.length - 1)}${Math.max(2, logRows.length)}`)}</definedName></definedNames>`
        + '</workbook>',
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        + '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        + '</Relationships>',
    },
    { name: 'xl/styles.xml', data: STYLES },
    { name: 'xl/worksheets/sheet1.xml', data: sheet1 },
    { name: 'xl/worksheets/sheet2.xml', data: sheet2 },
  ];
  return zipFiles(files, new Date(report.generatedAt || Date.now()));
}

function absRef(range) {
  return range.split(':').map((r) => r.replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2')).join(':');
}
