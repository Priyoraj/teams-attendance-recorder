// Reads a class list (CSV or Excel) into [{ roll, name, email }].

import { readZip } from './zip.js';
import { cleanEmail } from './util.js';

export function parseCsv(text) {
  text = text.replace(/^﻿/, '');
  const firstLine = text.split(/\r?\n/, 1)[0] || '';
  const delim = [',', ';', '\t'].map((d) => [d, firstLine.split(d).length]).sort((a, b) => b[1] - a[1])[0][0];
  const rows = [];
  let row = [];
  let cell = '';
  let q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c;
    } else if (c === '"') q = true;
    else if (c === delim) { row.push(cell); cell = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); rows.push(row); row = []; cell = '';
    } else cell += c;
  }
  if (cell || row.length) { row.push(cell); rows.push(row); }
  return rows.map((r) => r.map((c) => c.trim()));
}

const colIndex = (ref) => {
  const letters = (ref.match(/^[A-Z]+/) || ['A'])[0];
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
};

export async function parseXlsx(buffer) {
  const z = await readZip(buffer);
  const parser = new DOMParser();
  const xml = (t) => parser.parseFromString(t, 'application/xml');
  const wb = xml(await z.text('xl/workbook.xml'));
  const firstSheet = wb.getElementsByTagName('sheet')[0];
  if (!firstSheet) throw new Error('The workbook has no sheets');
  const rid = firstSheet.getAttribute('r:id') || firstSheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
  let target = 'worksheets/sheet1.xml';
  const relsText = await z.text('xl/_rels/workbook.xml.rels');
  if (relsText) {
    for (const rel of xml(relsText).getElementsByTagName('Relationship')) {
      if (rel.getAttribute('Id') === rid) target = rel.getAttribute('Target');
    }
  }
  const sheetPath = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
  const shared = [];
  const ssText = await z.text('xl/sharedStrings.xml');
  if (ssText) {
    for (const si of xml(ssText).getElementsByTagName('si')) {
      shared.push(Array.from(si.getElementsByTagName('t')).map((t) => t.textContent).join(''));
    }
  }
  const sheet = xml(await z.text(sheetPath));
  const rows = [];
  for (const r of sheet.getElementsByTagName('row')) {
    const row = [];
    for (const c of r.getElementsByTagName('c')) {
      const idx = colIndex(c.getAttribute('r') || 'A1');
      const t = c.getAttribute('t');
      let v = '';
      if (t === 's') v = shared[Number((c.getElementsByTagName('v')[0] || {}).textContent)] || '';
      else if (t === 'inlineStr') v = Array.from(c.getElementsByTagName('t')).map((x) => x.textContent).join('');
      else v = (c.getElementsByTagName('v')[0] || {}).textContent || '';
      row[idx] = String(v).trim();
    }
    rows.push(Array.from(row, (x) => x || ''));
  }
  return rows;
}

const NAME_H = /^(student'?s?\s*)?(full\s*)?name(\s*of\s*(the\s*)?student)?$|^student$|^name\b/i;
const NOT_NAME_H = /father|mother|guardian|parent|course|subject|programme|program|teacher|faculty|school|department|file|user\s*name/i;
const EMAIL_H = /e-?mail|mail\s*id|upn|login|user\s*principal/i;
const ROLL_H = /roll|regn|reg\.?\s*no|registration|enrol|enroll|admission|student\s*id|^id$|uid|univ/i;

export function extractStudents(rows) {
  rows = rows.filter((r) => r.some((c) => String(c || '').trim()));
  let h = -1;
  let nameCol = -1;
  let emailCol = -1;
  let rollCol = -1;
  for (let i = 0; i < Math.min(rows.length, 15) && h < 0; i++) {
    const r = rows[i].map((c) => String(c || '').trim());
    const n = r.findIndex((c) => NAME_H.test(c) && !NOT_NAME_H.test(c));
    if (n >= 0) {
      h = i;
      nameCol = n;
      emailCol = r.findIndex((c) => EMAIL_H.test(c));
      rollCol = r.findIndex((c, j) => j !== nameCol && ROLL_H.test(c) && !EMAIL_H.test(c));
    }
  }
  const body = h >= 0 ? rows.slice(h + 1) : rows;
  if (h < 0) {
    // No header row: guess the columns from the values.
    const cols = Math.max(...body.map((r) => r.length));
    const score = (j, test) => body.filter((r) => test(String(r[j] || ''))).length;
    let best = -1;
    let bestScore = 0;
    for (let j = 0; j < cols; j++) {
      const sc = score(j, (v) => /^[\p{L} .'-]{3,}$/u.test(v) && /\s/.test(v.trim()));
      if (sc > bestScore) { best = j; bestScore = sc; }
    }
    nameCol = best;
    for (let j = 0; j < cols; j++) if (emailCol < 0 && score(j, (v) => !!cleanEmail(v)) > body.length / 2) emailCol = j;
    for (let j = 0; j < cols; j++) {
      if (rollCol < 0 && j !== nameCol && j !== emailCol && score(j, (v) => /^[A-Za-z0-9/._-]{4,}$/.test(v) && /\d/.test(v)) > body.length / 2) rollCol = j;
    }
  }
  if (nameCol < 0) throw new Error('Could not find a "Name" column. Put Name (and optionally Roll No. and Email) as the column headings.');
  const students = [];
  for (const r of body) {
    const name = String(r[nameCol] || '').replace(/\s+/g, ' ').trim();
    if (!name || /^\d+$/.test(name)) continue;
    students.push({
      name,
      roll: rollCol >= 0 ? String(r[rollCol] || '').trim() : '',
      email: emailCol >= 0 ? cleanEmail(String(r[emailCol] || '')) : '',
    });
  }
  return { students, found: { name: true, roll: rollCol >= 0, email: emailCol >= 0 } };
}

export async function readClassListFile(file) {
  const lower = file.name.toLowerCase();
  let rows;
  if (lower.endsWith('.xlsx')) rows = await parseXlsx(await file.arrayBuffer());
  else if (lower.endsWith('.csv') || lower.endsWith('.txt')) rows = parseCsv(await file.text());
  else throw new Error('Please choose an Excel (.xlsx) or CSV file.');
  return extractStudents(rows);
}
