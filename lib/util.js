// Shared helpers for the background worker and the popup.

export const DEFAULT_SETTINGS = {
  formats: ['xlsx'],          // any of: xlsx, docx, pdf, csv
  intervalMin: 1,             // how often the report file is re-saved
  folder: 'Teams Attendance', // sub-folder inside the Downloads folder ('' = Downloads itself)
  autoStart: true,            // start recording as soon as a meeting is joined
  includeSelf: true,          // include the person running the extension
  sortBy: 'name',             // 'name' | 'joined'
  minPercent: 0,              // mark "Present" only at or above this % of the session (0 = anyone who joined)
  showBadge: true,            // small status badge on the Teams page
  hideDownloadBubble: true,   // keep Chrome's download pop-up hidden during auto-saves
  idbLookup: true,            // look for missing emails in Teams' own local cache
};

export const FORMAT_INFO = {
  xlsx: { label: 'Excel', ext: 'xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  docx: { label: 'Word', ext: 'docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  pdf: { label: 'PDF', ext: 'pdf', mime: 'application/pdf' },
  csv: { label: 'CSV', ext: 'csv', mime: 'text/csv' },
};

export async function getSettings() {
  const { settings } = await chrome.storage.local.get('settings');
  return normalizeSettings(settings);
}

export function normalizeSettings(s) {
  const out = { ...DEFAULT_SETTINGS, ...(s || {}) };
  out.formats = (Array.isArray(out.formats) ? out.formats : []).filter((f) => FORMAT_INFO[f]);
  if (!out.formats.length) out.formats = ['xlsx'];
  out.intervalMin = Math.max(0.5, Math.min(60, Number(out.intervalMin) || 1));
  out.minPercent = Math.max(0, Math.min(100, Math.round(Number(out.minPercent) || 0)));
  out.folder = cleanFolder(out.folder);
  return out;
}

export const pad2 = (n) => String(n).padStart(2, '0');
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

export function fmtTime(ts, withSeconds = true) {
  if (ts == null) return '';
  const d = new Date(ts);
  let h = d.getHours();
  const ap = h >= 12 ? 'PM' : 'AM';
  h = h % 12 || 12;
  return `${pad2(h)}:${pad2(d.getMinutes())}${withSeconds ? ':' + pad2(d.getSeconds()) : ''} ${ap}`;
}

export function fmtDate(ts) {
  const d = new Date(ts);
  return `${DAYS[d.getDay()]}, ${d.getDate()} ${MONTHS[d.getMonth()]} ${d.getFullYear()}`;
}

export function fmtDateFile(ts) {
  const d = new Date(ts);
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

export function fmtHourMin(ts) {
  const d = new Date(ts);
  return `${pad2(d.getHours())}${pad2(d.getMinutes())}`;
}

export function fmtDuration(ms) {
  const totalMin = Math.round(ms / 60000);
  if (totalMin < 60) return `${totalMin} min`;
  return `${Math.floor(totalMin / 60)} h ${pad2(totalMin % 60)} min`;
}

// Characters Windows, macOS and Chrome's download API all accept.
export function sanitizeFileName(s, max = 90, fallback = 'Teams meeting') {
  let out = String(s || '')
    .normalize('NFKC')
    .replace(/[\u0000-\u001f\u007f]/g, ' ')
    .replace(/[<>:"/\\|?*~#%&{}$!'`@+=^\[\];,]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^[.\s-]+|[.\s]+$/g, '');
  if (out.length > max) out = out.slice(0, max).trim();
  if (/^(con|prn|aux|nul|com\d|lpt\d)$/i.test(out)) out = '_' + out;
  return out || fallback;
}

export function cleanFolder(folder) {
  return String(folder == null ? '' : folder)
    .split(/[\\/]+/)
    .map((p) => sanitizeFileName(p, 60, ''))
    .filter(Boolean)
    .join('/');
}

export function fileBaseFor(folder, title, startedAt) {
  const name = `${sanitizeFileName(title, 70)} - ${fmtDateFile(startedAt)} ${fmtHourMin(startedAt)}`;
  return folder ? `${folder}/${name}` : name;
}

// Lower-case, tags removed, punctuation dropped: used to match names across sources.
export function normName(s) {
  return String(s || '')
    .normalize('NFKD')
    .replace(/[̀-ͯ]/g, '')
    .toLowerCase()
    .replace(/\((guest|external|unverified|you|organi[sz]er|presenter|attendee)\)/g, ' ')
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function tokenKey(s) {
  return normName(s).split(' ').filter(Boolean).sort().join(' ');
}

// Union of [start, end] intervals; returns total length and the first/last moments.
export function unionIntervals(list) {
  const iv = list.filter((x) => x && x[0] != null && x[1] != null && x[1] >= x[0]).sort((a, b) => a[0] - b[0]);
  let total = 0;
  let curS = null;
  let curE = null;
  for (const [s, e] of iv) {
    if (curS == null) { curS = s; curE = e; continue; }
    if (s <= curE) { curE = Math.max(curE, e); continue; }
    total += curE - curS;
    curS = s; curE = e;
  }
  if (curS != null) total += curE - curS;
  return {
    total,
    first: iv.length ? iv[0][0] : null,
    last: iv.length ? Math.max(...iv.map((x) => x[1])) : null,
  };
}

export const EMAIL_RE_G = /[A-Za-z0-9._%+'-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}/g;
const BAD_EMAIL_DOMAINS = /(^|\.)(thread\.v2|thread\.skype|thread\.tacv2|unq\.gbl\.spaces|spaces\.skype\.com|notification\.skype|example\.com)$/i;

export function cleanEmail(e) {
  if (typeof e !== 'string') return '';
  const m = e.trim().match(/^[A-Za-z0-9._%+'-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}$/);
  if (!m) return '';
  const lower = m[0].toLowerCase();
  if (BAD_EMAIL_DOMAINS.test(lower.split('@')[1])) return '';
  return lower;
}

export function toBase64(bytes) {
  let bin = '';
  const CH = 0x8000;
  for (let i = 0; i < bytes.length; i += CH) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + CH));
  }
  return btoa(bin);
}

export function naturalCompare(a, b) {
  return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' });
}
