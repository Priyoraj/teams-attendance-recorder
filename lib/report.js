// Turns a recorded session into a format-neutral report model that the
// Excel, Word, PDF and CSV writers all render from.

import {
  fmtTime, fmtDate, fmtDuration, normName, tokenKey, unionIntervals,
  cleanEmail, naturalCompare,
} from './util.js';

const COLS = {
  sl: { label: 'Sl. No.', type: 'int', w: 5 },
  roll: { label: 'Roll No.', type: 'text', w: 17 },
  name: { label: 'Name', type: 'text', w: 24 },
  teamsName: { label: 'Name in Teams', type: 'text', w: 18 },
  email: { label: 'Email', type: 'text', w: 28 },
  role: { label: 'Role', type: 'text', w: 12 },
  joined: { label: 'Joined', type: 'time', w: 11 },
  left: { label: 'Left', type: 'time', w: 11 },
  minutes: { label: 'Minutes', type: 'num1', w: 8 },
  pct: { label: 'Attended %', type: 'int', w: 9 },
  joins: { label: 'Times Joined', type: 'int', w: 8 },
  status: { label: 'Status', type: 'status', w: 11 },
};

const cols = (...keys) => keys.map((key) => ({ key, ...COLS[key] }));

function roleLabel(p) {
  const r = String(p.role || '').toLowerCase().replace(/[^a-z]/g, '');
  let label = '';
  if (r === 'organizer' || r === 'organiser') label = 'Organizer';
  else if (r === 'coorganizer' || r === 'coorganiser') label = 'Co-organizer';
  else if (r === 'presenter') label = 'Presenter';
  else if (r === 'attendee' || r === 'consumer') label = 'Attendee';
  else if (r) label = r.charAt(0).toUpperCase() + r.slice(1);
  if (p.guest && (!label || label === 'Attendee')) label = 'Guest';
  if (!label) label = 'Attendee';
  if (p.self) label += ' (you)';
  return label;
}

// Excel stores a time of day as a fraction of 24 hours.
function excelTimeOfDay(ts) {
  const d = new Date(ts);
  return (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400;
}

const timeCell = (ts, fallback = '') => (ts == null ? { t: fallback } : { t: fmtTime(ts), x: excelTimeOfDay(ts), xf: 'time' });
const numCell = (n, digits) => ({ t: digits ? n.toFixed(digits) : String(Math.round(n)), x: digits ? Math.round(n * 10 ** digits) / 10 ** digits : Math.round(n) });
const textCell = (s) => ({ t: s == null ? '' : String(s) });

function summarize(people, ctx) {
  const ivs = [];
  for (const p of people) {
    for (const [a, b] of p.intervals || []) {
      if (a == null) continue;
      ivs.push([a, b == null ? ctx.end : Math.min(b, ctx.end)]);
    }
  }
  const u = unionIntervals(ivs);
  const inMeeting = ctx.active && people.some((p) => p.present);
  const presentAtEnd = !ctx.active && people.some((p) => p.presentAtEnd);
  return {
    first: u.first,
    last: inMeeting ? null : u.last,
    inMeeting,
    presentAtEnd,
    totalMs: u.total,
    pct: Math.min(100, (u.total / ctx.sessionMs) * 100),
    joins: people.reduce((a, p) => a + Math.max(1, p.joins || (p.intervals || []).length || 1), 0),
  };
}

function emailFor(p, directory) {
  let e = cleanEmail(p.email);
  if (!e && directory && p.guid && directory[p.guid]) e = cleanEmail(directory[p.guid].e);
  return e;
}

function statusCell(s, threshold) {
  if (!s) return { t: 'Absent', st: 'bad' };
  if (threshold > 0 && s.pct < threshold) return { t: `Below ${threshold}%`, st: 'warn' };
  return { t: 'Present', st: 'ok' };
}

function personRow(p, s, ctx, sl) {
  return {
    sl: { t: String(sl), x: sl },
    name: textCell(p.name || 'Unknown'),
    email: textCell(p.emailResolved || ''),
    role: textCell(roleLabel(p)),
    joined: timeCell(s.first),
    left: s.inMeeting ? { t: 'In meeting' } : timeCell(s.last),
    minutes: numCell(s.totalMs / 60000, 1),
    pct: numCell(s.pct, 0),
    joins: { t: String(s.joins), x: s.joins },
    status: statusCell(s, ctx.threshold),
  };
}

function sortPeople(list, sortBy) {
  return list.sort((a, b) => {
    if (sortBy === 'joined') {
      const d = (a.s.first ?? Infinity) - (b.s.first ?? Infinity);
      if (d) return d;
    }
    return naturalCompare(a.p.name || '', b.p.name || '');
  });
}

// Match recorded people to a class list: by email, then by roll number in the email,
// then by exact name, then by the same words in any order. Only unique matches count.
export function matchClassList(students, people) {
  const byEmail = new Map();
  const byRoll = new Map();
  const byName = new Map();
  const byTokens = new Map();
  const push = (m, k, i) => { if (!k) return; if (!m.has(k)) m.set(k, []); m.get(k).push(i); };
  students.forEach((st, i) => {
    if (st.email) push(byEmail, st.email.toLowerCase(), i);
    if (st.roll) push(byRoll, String(st.roll).toLowerCase().replace(/[^a-z0-9]/g, ''), i);
    push(byName, normName(st.name), i);
    push(byTokens, tokenKey(st.name), i);
  });
  const unique = (m, k) => { const a = k ? m.get(k) : null; return a && a.length === 1 ? a[0] : -1; };
  const assign = new Map();
  const unmatched = [];
  for (const p of people) {
    let idx = -1;
    const email = p.emailResolved;
    if (email) idx = unique(byEmail, email);
    if (idx < 0 && email) idx = unique(byRoll, email.split('@')[0].replace(/[^a-z0-9]/g, ''));
    if (idx < 0 && !p.guest) idx = unique(byName, normName(p.name));
    if (idx < 0 && !p.guest) idx = unique(byTokens, tokenKey(p.name));
    if (idx < 0 && p.guest) idx = unique(byName, normName(p.name));
    if (idx >= 0) {
      if (!assign.has(idx)) assign.set(idx, []);
      assign.get(idx).push(p);
    } else unmatched.push(p);
  }
  return { assign, unmatched };
}

export function buildReport(session, settings, { now = Date.now(), classList = null, directory = null } = {}) {
  const active = !!session.active;
  const start = session.startedAt;
  const end = active ? now : (session.endedAt || session.updatedAt || now);
  const sessionMs = Math.max(1000, end - start);
  const threshold = Number(settings.minPercent) || 0;
  const ctx = { active, end, sessionMs, threshold };

  let people = Object.values(session.people || {});
  if (!settings.includeSelf) people = people.filter((p) => !p.self);
  for (const p of people) p.emailResolved = emailFor(p, directory);

  const meetingTitle = session.customTitle || session.title || 'Teams meeting';
  const summaries = new Map(people.map((p) => [p.key, summarize([p], ctx)]));
  const nowInMeeting = people.filter((p) => (active ? p.present : p.presentAtEnd)).length;

  const meta = [
    ['Meeting', meetingTitle],
    ['Date', fmtDate(start)],
    ['Recording started', fmtTime(start)],
    active ? ['Last updated', fmtTime(now)] : ['Recording ended', fmtTime(end)],
    [active ? 'Length so far' : 'Length', fmtDuration(sessionMs)],
    ['People recorded', String(people.length)],
    [active ? 'In the meeting now' : 'In the meeting at the end', String(nowInMeeting)],
  ];

  const sections = [];
  const studentsList = classList && Array.isArray(classList.students) ? classList.students : [];

  if (studentsList.length) {
    const { assign, unmatched } = matchClassList(studentsList, people);
    const rows = [];
    let present = 0;
    let below = 0;
    studentsList.forEach((st, i) => {
      const ps = assign.get(i) || [];
      const s = ps.length ? summarize(ps, ctx) : null;
      const status = statusCell(s, threshold);
      if (status.st === 'ok') present++;
      if (status.st === 'warn') below++;
      const email = cleanEmail(st.email) || (ps.find((p) => p.emailResolved) || {}).emailResolved || '';
      rows.push({
        sl: { t: String(i + 1), x: i + 1 },
        roll: textCell(st.roll || ''),
        name: textCell(st.name || ''),
        teamsName: textCell(ps.map((p) => p.name).join(' / ')),
        email: textCell(email),
        joined: s ? timeCell(s.first) : textCell(''),
        left: s ? (s.inMeeting ? { t: 'In meeting' } : timeCell(s.last)) : textCell(''),
        minutes: s ? numCell(s.totalMs / 60000, 1) : numCell(0, 1),
        pct: s ? numCell(s.pct, 0) : numCell(0, 0),
        joins: s ? { t: String(s.joins), x: s.joins } : { t: '0', x: 0 },
        status,
      });
    });
    const absent = studentsList.length - present - below;
    meta.push(['Class list', `${classList.name || 'Class list'}: ${present} present${threshold > 0 ? `, ${below} below ${threshold}%` : ''}, ${absent} absent (of ${studentsList.length})`]);
    sections.push({
      heading: `${classList.name || 'Class list'} (${studentsList.length} students)`,
      columns: cols('sl', 'roll', 'name', 'teamsName', 'email', 'joined', 'left', 'minutes', 'pct', 'joins', 'status'),
      rows,
    });
    if (unmatched.length) {
      const list = sortPeople(unmatched.map((p) => ({ p, s: summaries.get(p.key) })), settings.sortBy);
      sections.push({
        heading: 'Others who joined (not on the class list)',
        columns: cols('sl', 'name', 'email', 'role', 'joined', 'left', 'minutes', 'pct', 'joins', 'status'),
        rows: list.map(({ p, s }, i) => personRow(p, s, ctx, i + 1)),
      });
    }
  } else {
    const list = sortPeople(people.map((p) => ({ p, s: summaries.get(p.key) })), settings.sortBy);
    sections.push({
      heading: '',
      columns: cols('sl', 'name', 'email', 'role', 'joined', 'left', 'minutes', 'pct', 'joins', 'status'),
      rows: list.map(({ p, s }, i) => personRow(p, s, ctx, i + 1)),
    });
  }

  const withEmail = people.filter((p) => p.emailResolved).length;
  meta.push(['Emails found', `${withEmail} of ${people.length}`]);
  if (threshold > 0) meta.push(['"Present" means', `attended at least ${threshold}% of the session`]);

  const notes = [];
  const atStart = people.some((p) => (summaries.get(p.key).first ?? Infinity) - start < 2500);
  if (atStart) notes.push(`People already in the meeting when recording started show ${fmtTime(start)} as their joining time.`);
  if (withEmail < people.length) notes.push('A blank email means Teams did not share that address during the meeting (guests never have one).');

  // Join / leave log
  const byKey = new Map(people.map((p) => [p.key, p]));
  const logRows = (session.events || [])
    .filter((e) => byKey.has(e[1]))
    .sort((a, b) => a[0] - b[0])
    .map(([t, key, ev]) => {
      const p = byKey.get(key);
      return {
        time: timeCell(t),
        name: textCell(p.name),
        email: textCell(p.emailResolved || ''),
        event: textCell(ev === 'J' ? 'Joined' : 'Left'),
      };
    });

  return {
    title: 'Teams Attendance Report',
    meetingTitle,
    meta,
    notes,
    sections,
    log: {
      columns: [
        { key: 'time', label: 'Time', type: 'time', w: 12 },
        { key: 'name', label: 'Name', type: 'text', w: 28 },
        { key: 'email', label: 'Email', type: 'text', w: 32 },
        { key: 'event', label: 'Event', type: 'text', w: 10 },
      ],
      rows: logRows,
    },
    generatedAt: now,
    final: !active,
  };
}
