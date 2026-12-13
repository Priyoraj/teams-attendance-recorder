// Teams Attendance Recorder — background service worker.
// Keeps the session index, and (re)writes the report files into the Downloads folder
// on a timer, when a meeting ends, and on request.

import { getSettings, normalizeSettings, FORMAT_INFO, fileBaseFor, toBase64, DEFAULT_SETTINGS } from './lib/util.js';
import { buildReport } from './lib/report.js';
import { buildXlsx } from './lib/xlsx.js';
import { buildDocx } from './lib/docx.js';
import { buildPdf } from './lib/pdf.js';
import { buildCsv } from './lib/csv.js';

const TEAMS_URLS = ['https://teams.microsoft.com/*', 'https://teams.cloud.microsoft/*', 'https://teams.live.com/*'];
const KEEP_SESSIONS = 80;
const STALE_MS = 3 * 60 * 1000;
const ASK_MSG = 'Automatic saving is paused: Chrome asks where to save each file. Turn off "Ask where to save each file before downloading" in Chrome Settings > Downloads.';

// ---------- small serial queue so index writes never race ----------
let indexLock = Promise.resolve();
function withIndexLock(fn) {
  const p = indexLock.then(fn, fn);
  indexLock = p.catch(() => {});
  return p;
}

async function getIndex() {
  const { sessions = [] } = await chrome.storage.local.get('sessions');
  return sessions;
}

function upsertIndex(meta, tabId) {
  return withIndexLock(async () => {
    const sessions = await getIndex();
    const i = sessions.findIndex((x) => x.id === meta.id);
    const prev = i >= 0 ? sessions[i] : {};
    const entry = { ...prev, ...meta, tabId: tabId != null ? tabId : (prev.tabId ?? null) };
    if (i >= 0) sessions[i] = entry; else sessions.unshift(entry);
    sessions.sort((a, b) => (b.startedAt || 0) - (a.startedAt || 0));
    const removed = [];
    for (let j = sessions.length - 1; j >= 0 && sessions.length > KEEP_SESSIONS; j--) {
      if (!sessions[j].active) removed.push(...sessions.splice(j, 1));
    }
    await chrome.storage.local.set({ sessions });
    if (removed.length) await chrome.storage.local.remove(removed.flatMap((x) => ['sess:' + x.id, 'save:' + x.id]));
    if (meta.threadId && meta.classListId !== undefined) {
      const { clmap = {} } = await chrome.storage.local.get('clmap');
      if (meta.classListId) clmap[meta.threadId] = meta.classListId; else delete clmap[meta.threadId];
      await chrome.storage.local.set({ clmap });
    }
    return entry;
  });
}

// ---------- rendering + downloading ----------
function render(fmt, report) {
  switch (fmt) {
    case 'xlsx': return buildXlsx(report);
    case 'docx': return buildDocx(report);
    case 'pdf': return buildPdf(report);
    case 'csv': return buildCsv(report);
    default: throw new Error('Unknown format ' + fmt);
  }
}

// Resolves when the download finishes. `askDialog` is true when Chrome showed a
// "Save as" dialog (its "Ask where to save each file" setting is on).
function waitForDownload(id, timeoutMs) {
  return new Promise((resolve) => {
    const started = Date.now();
    let done = false;
    let askDialog = false;
    const finish = (r) => {
      if (done) return;
      done = true;
      clearInterval(poll);
      chrome.downloads.onChanged.removeListener(onChanged);
      resolve({ ...r, askDialog });
    };
    const check = async () => {
      const [item] = await chrome.downloads.search({ id });
      if (!item) return;
      if (item.state === 'complete') finish({ ok: true, id, filename: item.filename });
      else if (item.state === 'interrupted') finish({ ok: false, id, filename: item.filename, error: item.error || 'interrupted' });
      else if (!item.filename && Date.now() - started > 4000) {
        // A "Save as" box is waiting for the user. Leave it to them and stop waiting.
        askDialog = true;
        finish({ ok: false, id, error: 'Chrome is showing a Save dialog' });
      }
      if (!done && Date.now() - started > timeoutMs) finish({ ok: false, id, error: askDialog ? 'waiting for the Save dialog' : 'timeout' });
    };
    const onChanged = (delta) => { if (delta.id === id) check(); };
    chrome.downloads.onChanged.addListener(onChanged);
    const poll = setInterval(check, 500);
    check();
  });
}

async function downloadBytes(bytes, mime, filename) {
  const url = `data:${mime};base64,${toBase64(bytes)}`;
  let id;
  try {
    id = await chrome.downloads.download({ url, filename, conflictAction: 'overwrite', saveAs: false });
  } catch (e) {
    return { ok: false, error: String(e && e.message || e) };
  }
  if (id == null) return { ok: false, error: (chrome.runtime.lastError && chrome.runtime.lastError.message) || 'download refused' };
  return waitForDownload(id, 45000);
}

let uiHiddenCount = 0;
async function hideDownloadUi(settings) {
  if (!settings.hideDownloadBubble || !chrome.downloads.setUiOptions) return false;
  try { uiHiddenCount++; await chrome.downloads.setUiOptions({ enabled: false }); return true; } catch (e) { uiHiddenCount--; return false; }
}
async function restoreDownloadUi(hidden) {
  if (!hidden) return;
  uiHiddenCount = Math.max(0, uiHiddenCount - 1);
  if (uiHiddenCount > 0) return;
  // Give Chrome a moment to settle the finished download before showing its UI again.
  await new Promise((r) => setTimeout(r, 400));
  if (uiHiddenCount === 0) { try { await chrome.downloads.setUiOptions({ enabled: true }); } catch (e) { /* ignore */ } }
}

const saveQueues = new Map();
function saveSession(id, opts = {}) {
  const prev = saveQueues.get(id) || Promise.resolve();
  const p = prev.then(() => doSave(id, opts)).catch((e) => ({ ok: false, error: String(e && e.message || e) }));
  saveQueues.set(id, p.then(() => {}, () => {}));
  return p;
}

async function doSave(id, { formats = null, reason = '' } = {}) {
  if (reason === 'interval') {
    const { askDialogAt } = await chrome.storage.local.get('askDialogAt');
    if (askDialogAt && Date.now() - askDialogAt < 12 * 3600 * 1000) return { ok: false, paused: true };
  }
  const key = 'sess:' + id;
  const skey = 'save:' + id;
  const got = await chrome.storage.local.get([key, skey, 'settings', 'emailDirectory']);
  const s = got[key];
  if (!s) return { ok: false, error: 'Session not found' };
  const settings = normalizeSettings(got.settings);
  const info = got[skey] || { files: {} };
  info.files = info.files || {};

  let classList = null;
  if (s.classListId) {
    const ck = 'cl:' + s.classListId;
    classList = (await chrome.storage.local.get(ck))[ck] || null;
  }
  const now = Date.now();
  // An "active" session that stopped updating (tab crashed, browser closed) must not keep growing.
  const effNow = s.active ? Math.min(now, (s.updatedAt || now) + 60000) : now;
  const report = buildReport(s, settings, { now: effNow, classList, directory: got.emailDirectory || null });

  const customTitle = s.customTitle || '';
  if (!info.fileBase || info.customTitleUsed !== customTitle || info.folderUsed !== settings.folder) {
    info.fileBase = fileBaseFor(settings.folder, customTitle || s.title || 'Teams meeting', s.startedAt);
    info.customTitleUsed = customTitle;
    info.folderUsed = settings.folder;
  }

  const fmts = (formats || settings.formats).filter((f) => FORMAT_INFO[f]);
  const hidden = reason !== 'export' ? await hideDownloadUi(settings) : false;
  const problems = [];
  let askDialog = false;
  let anyOk = false;
  try {
    for (const fmt of fmts) {
      const fi = FORMAT_INFO[fmt];
      const bytes = await render(fmt, report);
      const target = `${info.fileBase}.${fi.ext}`;
      const prev = info.files[fmt] || {};
      let r = await downloadBytes(bytes, fi.mime, target);
      if (r.askDialog) {
        // Don't open one dialog per format; the setting has to be changed first.
        askDialog = true;
        if (r.ok) info.files[fmt] = { id: r.id, filename: r.filename, at: Date.now(), ok: true, history: [] };
        break;
      }
      let fallback = false;
      if (!r.ok) {
        // Usually the file is open in Excel/Word, which locks it. Keep the data safe in a second file.
        const alt = `${info.fileBase} - live copy.${fi.ext}`;
        const r2 = await downloadBytes(bytes, fi.mime, alt);
        problems.push(`${fi.label} file is open or locked; updating "${alt.split('/').pop()}" instead`);
        fallback = true;
        r = r2.ok ? r2 : { ...r2, error: r.error };
      }
      if (r.ok) {
        anyOk = true;
        const old = [...(prev.history || []), prev.id].filter((x) => x != null && x !== r.id);
        const keep = [];
        for (const oldId of old) {
          try { await chrome.downloads.erase({ id: oldId }); } catch (e) { keep.push(oldId); }
        }
        info.files[fmt] = { id: r.id, filename: r.filename, at: Date.now(), ok: true, fallback, history: keep.slice(-5) };
      } else {
        info.files[fmt] = { ...prev, ok: false, error: r.error, at: Date.now() };
        if (!fallback) problems.push(`${fi.label} file could not be saved (${r.error})`);
      }
    }
  } finally {
    await restoreDownloadUi(hidden);
  }
  info.lastSavedAt = Date.now();
  info.final = !s.active;
  info.rev = s.rev;
  info.askDialog = askDialog;
  info.warning = askDialog ? ASK_MSG : problems.join('; ');
  await chrome.storage.local.set({ [skey]: info });
  if (askDialog) await chrome.storage.local.set({ askDialogAt: Date.now() });
  else if (anyOk) await chrome.storage.local.remove('askDialogAt');
  return { ok: !askDialog && problems.length === 0, info };
}

// ---------- finishing sessions whose tab went away ----------
async function finalizeInBackground(id, reason) {
  const key = 'sess:' + id;
  const s = (await chrome.storage.local.get(key))[key];
  if (!s) return;
  if (s.active) {
    const endAt = s.updatedAt || Date.now();
    for (const r of Object.values(s.people || {})) {
      r.presentAtEnd = !!r.present;
      if (r.present) {
        const last = r.intervals[r.intervals.length - 1];
        if (last && last[1] == null) last[1] = Math.max(last[0], Math.min(endAt, r.lastSeen + 3000));
        r.present = false;
      }
    }
    s.active = false;
    s.endedAt = endAt;
    s.endReason = reason;
    s.warning = '';
    await chrome.storage.local.set({ [key]: s });
  }
  const people = Object.values(s.people || {});
  await upsertIndex({ id, active: false, endedAt: s.endedAt, updatedAt: s.updatedAt, inMeeting: 0, total: people.length, withEmail: people.filter((p) => p.email).length, warning: '' });
  await saveSession(id, { reason: 'final' });
}

async function tabIsTeams(tabId) {
  if (tabId == null) return false;
  try {
    const tab = await chrome.tabs.get(tabId);
    return !!tab && /^https:\/\/(teams\.microsoft\.com|teams\.cloud\.microsoft|teams\.live\.com)\//.test(tab.url || tab.pendingUrl || '');
  } catch (e) { return false; }
}

async function periodicTick() {
  const sessions = await getIndex();
  const { askDialogAt } = await chrome.storage.local.get('askDialogAt');
  const paused = !!askDialogAt && Date.now() - askDialogAt < 12 * 3600 * 1000;
  for (const m of sessions.filter((x) => x.active)) {
    const age = Date.now() - (m.updatedAt || 0);
    if (age > STALE_MS || !(await tabIsTeams(m.tabId))) {
      await finalizeInBackground(m.id, age > STALE_MS ? 'stopped-updating' : 'tab-closed');
      continue;
    }
    if (!paused) await saveSession(m.id, { reason: 'interval' });
  }
}

async function ensureAlarm() {
  const settings = await getSettings();
  const period = Math.max(0.5, settings.intervalMin);
  const a = await chrome.alarms.get('autosave');
  if (!a || Math.abs((a.periodInMinutes || 0) - period) > 1e-6) {
    await chrome.alarms.clear('autosave');
    await chrome.alarms.create('autosave', { periodInMinutes: period, delayInMinutes: period });
  }
}

// ---------- tab helpers ----------
async function teamsTabs() {
  try { return await chrome.tabs.query({ url: TEAMS_URLS }); } catch (e) { return []; }
}

async function sendToTab(tabId, msg) {
  try { return await chrome.tabs.sendMessage(tabId, msg); } catch (e) { return null; }
}

async function injectIntoOpenTeamsTabs() {
  for (const tab of await teamsTabs()) {
    const alive = await sendToTab(tab.id, { type: 'ping' });
    if (alive && alive.ok) continue;
    try {
      await chrome.scripting.executeScript({ target: { tabId: tab.id }, files: ['page-hook.js'], world: 'MAIN' });
      await chrome.scripting.executeScript({ target: { tabId: tab.id }, files: ['content.js'] });
    } catch (e) { /* tab not ready / no access */ }
  }
}

// ---------- messages ----------
async function handle(msg, sender) {
  switch (msg.type) {
    case 'meta': {
      const tabId = sender.tab ? sender.tab.id : null;
      await upsertIndex(msg.meta, tabId);
      return { ok: true };
    }
    case 'find-resumable': {
      const tabId = sender.tab ? sender.tab.id : null;
      const sessions = await getIndex();
      const now = Date.now();
      const cand = sessions.find((m) => {
        const recent = m.active ? now - (m.updatedAt || 0) < 15 * 60000 : m.endedAt && now - m.endedAt < 10 * 60000;
        if (!recent) return false;
        if (msg.threadId && m.threadId) return m.threadId === msg.threadId;
        if (msg.callId && m.callId) return m.callId === msg.callId;
        if (m.tabId !== tabId) return false;
        if (m.active) return now - (m.updatedAt || 0) < STALE_MS;
        // No meeting id available (People-panel mode): same tab and same meeting title.
        return !!msg.title && !!m.baseTitle && m.baseTitle === msg.title;
      });
      if (cand) {
        const s = (await chrome.storage.local.get('sess:' + cand.id))['sess:' + cand.id];
        if (s) return { session: s };
      }
      let classListId = null;
      if (msg.threadId) {
        const { clmap = {} } = await chrome.storage.local.get('clmap');
        classListId = clmap[msg.threadId] || null;
        if (classListId && !(await chrome.storage.local.get('cl:' + classListId))['cl:' + classListId]) classListId = null;
      }
      return { session: null, classListId };
    }
    case 'save-now':
      return saveSession(msg.id, { reason: msg.reason || 'manual' });
    case 'session-ended': {
      const s = (await chrome.storage.local.get('sess:' + msg.id))['sess:' + msg.id];
      if (s) {
        const people = Object.values(s.people || {});
        await upsertIndex({ id: s.id, active: false, endedAt: s.endedAt, updatedAt: s.updatedAt, inMeeting: 0, total: people.length, withEmail: people.filter((p) => p.email).length, warning: '' }, sender.tab ? sender.tab.id : null);
      }
      return saveSession(msg.id, { reason: 'final' });
    }
    case 'stop': {
      const m = (await getIndex()).find((x) => x.id === msg.id);
      if (!m) return { ok: false, error: 'Session not found' };
      if (m.active) {
        const r = await sendToTab(m.tabId, { type: 'stop', id: msg.id });
        if (!r || !r.ok) await finalizeInBackground(msg.id, 'stopped');
      }
      return { ok: true };
    }
    case 'start': {
      const tabs = await teamsTabs();
      if (!tabs.length) return { ok: false, error: 'no-teams-tab' };
      const results = [];
      for (const t of tabs) {
        let r = await sendToTab(t.id, { type: 'start' });
        if (!r) { await injectIntoOpenTeamsTabs(); await new Promise((res) => setTimeout(res, 1500)); r = await sendToTab(t.id, { type: 'start' }); }
        results.push(r || { ok: false, error: 'no-response' });
      }
      const ok = results.find((r) => r.ok);
      return ok || results[0];
    }
    case 'export':
      return saveSession(msg.id, { formats: [msg.fmt], reason: 'export' });
    case 'update-session': {
      const m = (await getIndex()).find((x) => x.id === msg.id);
      if (!m) return { ok: false };
      let done = false;
      if (m.active) {
        const r = await sendToTab(m.tabId, { type: 'update-session', id: msg.id, patch: msg.patch });
        done = !!(r && r.ok);
      }
      if (!done) {
        const key = 'sess:' + msg.id;
        const s = (await chrome.storage.local.get(key))[key];
        if (!s) return { ok: false };
        if (typeof msg.patch.customTitle === 'string') s.customTitle = msg.patch.customTitle.slice(0, 120);
        if ('classListId' in msg.patch) s.classListId = msg.patch.classListId || null;
        await chrome.storage.local.set({ [key]: s });
      }
      const metaPatch = { id: msg.id };
      if (typeof msg.patch.customTitle === 'string') metaPatch.title = msg.patch.customTitle || undefined;
      if ('classListId' in msg.patch) { metaPatch.classListId = msg.patch.classListId || null; metaPatch.threadId = m.threadId; }
      if (metaPatch.title === undefined) delete metaPatch.title;
      await upsertIndex(metaPatch);
      if (!m.active) await saveSession(msg.id, { reason: 'edit' });
      return { ok: true };
    }
    case 'delete-session': {
      const m = (await getIndex()).find((x) => x.id === msg.id);
      if (m && m.active) return { ok: false, error: 'Stop the recording first' };
      await withIndexLock(async () => {
        const sessions = (await getIndex()).filter((x) => x.id !== msg.id);
        await chrome.storage.local.set({ sessions });
        await chrome.storage.local.remove(['sess:' + msg.id, 'save:' + msg.id]);
      });
      return { ok: true };
    }
    case 'open-download-settings':
      await chrome.tabs.create({ url: 'chrome://settings/downloads' });
      return { ok: true };
    case 'retry-saving': {
      await chrome.storage.local.remove('askDialogAt');
      for (const m of (await getIndex()).filter((x) => x.active)) await saveSession(m.id, { reason: 'retry' });
      return { ok: true };
    }
    case 'test-download': {
      const settings = await getSettings();
      const name = `${settings.folder ? settings.folder + '/' : ''}Teams Attendance - save test.txt`;
      const bytes = new TextEncoder().encode('This file was created to check that Teams Attendance Recorder can save automatically. You can delete it.');
      const r = await downloadBytes(bytes, 'text/plain', name);
      if (r.ok) {
        try { await chrome.downloads.removeFile(r.id); } catch (e) { /* ignore */ }
        try { await chrome.downloads.erase({ id: r.id }); } catch (e) { /* ignore */ }
        await chrome.storage.local.remove('askDialogAt');
      }
      return { ok: r.ok && !r.askDialog, askDialog: !!r.askDialog, error: r.error, folder: r.filename ? r.filename.replace(/[\\/][^\\/]*$/, '') : '' };
    }
    case 'diag': {
      const tabs = await teamsTabs();
      const out = [];
      for (const t of tabs) out.push({ tab: t.id, ...(await sendToTab(t.id, { type: 'diag' }) || { contentScript: 'not responding' }) });
      return { ok: true, version: chrome.runtime.getManifest().version, teamsTabs: out };
    }
    default:
      return { ok: false, error: 'unknown message' };
  }
}

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || typeof msg.type !== 'string') return false;
  handle(msg, sender).then(sendResponse, (e) => sendResponse({ ok: false, error: String(e && e.message || e) }));
  return true;
});

chrome.alarms.onAlarm.addListener((a) => { if (a.name === 'autosave') periodicTick(); });

chrome.tabs.onRemoved.addListener(async (tabId) => {
  const sessions = await getIndex();
  for (const m of sessions.filter((x) => x.active && x.tabId === tabId)) await finalizeInBackground(m.id, 'tab-closed');
});

chrome.storage.onChanged.addListener((ch, area) => {
  if (area === 'local' && ch.settings) ensureAlarm();
});

chrome.runtime.onInstalled.addListener(async (details) => {
  const { settings } = await chrome.storage.local.get('settings');
  if (!settings) await chrome.storage.local.set({ settings: { ...DEFAULT_SETTINGS } });
  if (details && details.reason === 'install') chrome.tabs.create({ url: 'welcome.html' });
  try { await chrome.downloads.setUiOptions({ enabled: true }); } catch (e) { /* ignore */ }
  await ensureAlarm();
  await injectIntoOpenTeamsTabs();
});

chrome.runtime.onStartup.addListener(async () => {
  try { await chrome.downloads.setUiOptions({ enabled: true }); } catch (e) { /* ignore */ }
  await ensureAlarm();
  periodicTick();
});

ensureAlarm();
