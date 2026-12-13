// Writes the report table(s) as CSV (UTF-8 with BOM so Excel shows every script correctly).

const q = (v) => {
  const s = String(v == null ? '' : v);
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
};

export function buildCsv(report) {
  const lines = [];
  const multi = report.sections.length > 1;
  // One table: the union of all section columns, plus a "List" column when there are two sections.
  const keys = [];
  const labels = {};
  for (const sec of report.sections) {
    for (const c of sec.columns) {
      if (!labels[c.key]) { keys.push(c.key); labels[c.key] = c.label; }
    }
  }
  const header = keys.map((k) => labels[k]);
  if (multi) header.push('List');
  lines.push(header.map(q).join(','));
  report.sections.forEach((sec, si) => {
    for (const r of sec.rows) {
      const row = keys.map((k) => (r[k] ? r[k].t : ''));
      if (multi) row.push(si === 0 ? 'Class list' : 'Not on class list');
      lines.push(row.map(q).join(','));
    }
  });
  return new TextEncoder().encode('﻿' + lines.join('\r\n') + '\r\n');
}
