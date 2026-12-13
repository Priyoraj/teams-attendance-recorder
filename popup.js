import { normalizeSettings, FORMAT_INFO, fmtTime, fmtDate } from './lib/util.js';
import { readClassListFile } from './lib/classlist.js';

const $ = (s, r = document) => r.querySelector(s);
const send = (msg) => chrome.runtime.sendMessage(msg).catch((e) => ({ ok: false, error: String(e && e.message || e) }));

let state = { settings: null, sessions: [], saves: {}, classlists: [] };

function el(tag, attrs = {}, ...kids) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === 'class') e.className = v;
    else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
    else if (v !== undefined && v !== null) e.setAttribute(k, v);
  }
  for (const kid of kids) if (kid != null) e.append(kid);
  return e;
}

async function load() {
  const base = await chrome.storage.local.get(['settings', 'sessions', 'classlists', 'askDialogAt']);
  state.askDialogAt = base.askDialogAt || 0;
  state.settings = normalizeSettings(base.settings);
  state.sessions = base.sessions || [];
  state.classlists = base.classlists || [];
  const keys = state.sessions.slice(0, 30).map((s) => 'save:' + s.id);
  state.saves = keys.length ? await chrome.storage.local.get(keys) : {};
}

// ---------- live session(s) ----------
function sourceLine(m) {
  if (m.warning) return { cls: 'warn', text: m.warning };
  if (m.source === 'call') return { cls: 'ok', text: '✓ Reading Teams’ live participant list' };
  if (m.source === 'dom') return { cls: 'ok', text: '✓ Reading the People panel – keep it open' };
  return { cls: 'warn', text: 'Waiting for the participant list…' };
}

function fileLinks(container, info) {
  container.innerHTML = '';
  if (!info || !info.files) return;
  const order = ['xlsx', 'docx', 'pdf', 'csv'];
  const entries = Object.entries(info.files).sort((a, b) => order.indexOf(a[0]) - order.indexOf(b[0]));
  for (const [fmt, f] of entries) {
    if (!f || !f.ok || f.id == null) continue;
    const a = el('a', { title: `Open ${f.filename || ''}` }, `${FORMAT_INFO[fmt] ? FORMAT_INFO[fmt].label : fmt} ↗`);
    a.addEventListener('click', async () => {
      try { await chrome.downloads.open(f.id); } catch (e) { try { chrome.downloads.show(f.id); } catch (e2) { /* ignore */ } }
    });
    container.append(a);
  }
  const first = Object.values(info.files).find((f) => f && f.ok && f.id != null);
  if (first) {
    const folder = el('a', { title: 'Show in folder' }, 'Show in folder');
    folder.addEventListener('click', () => chrome.downloads.show(first.id));
    container.append(folder);
  }
}

function classListOptions(select, selected) {
  select.innerHTML = '';
  select.append(el('option', { value: '' }, 'None'));
  for (const c of state.classlists) {
    const o = el('option', { value: c.id }, `${c.name} (${c.count})`);
    if (c.id === selected) o.selected = true;
    select.append(o);
  }
}

function renderLive() {
  const live = $('#live');
  live.innerHTML = '';
  const active = state.sessions.filter((s) => s.active);
  $('#status').textContent = active.length ? '● Recording' : 'Not recording';
  $('#status').classList.toggle('on', active.length > 0);

  if (!active.length) {
    const msg = el('p', {}, el('b', {}, 'Not recording. '), state.settings.autoStart
      ? 'Join your class in Teams on the web, in this browser, and recording starts by itself.'
      : 'Join your class in Teams on the web, then press Start.');
    const btn = el('button', { class: 'primary' }, 'Start recording now');
    const out = el('p', { class: 'hint' });
    btn.addEventListener('click', async () => {
      btn.disabled = true;
      const r = await send({ type: 'start' });
      btn.disabled = false;
      if (r && r.ok) { out.textContent = 'Recording started.'; refresh(); return; }
      out.textContent = r && r.error === 'no-teams-tab'
        ? 'Open Teams (teams.microsoft.com) in this browser first.'
        : r && r.error === 'not-in-meeting'
          ? 'Join the meeting first, then try again.'
          : 'Could not start. Reload the Teams tab and try again.';
    });
    live.append(el('div', { class: 'card empty' }, msg, btn, out,
      el('p', { class: 'hint' }, 'The Teams desktop app can’t be read by a browser extension. Run your class in Teams on the web (teams.microsoft.com).')));
    return;
  }

  for (const m of active) {
    const node = $('#liveTpl').content.firstElementChild.cloneNode(true);
    const info = state.saves['save:' + m.id];
    const title = node.querySelector('.title');
    title.value = m.title || 'Teams meeting';
    const commitTitle = async () => {
      const v = title.value.trim();
      if (!v || v === m.title) return;
      await send({ type: 'update-session', id: m.id, patch: { customTitle: v } });
    };
    title.addEventListener('keydown', (e) => { if (e.key === 'Enter') { title.blur(); } });
    title.addEventListener('change', commitTitle);
    node.querySelector('.v-in').textContent = m.inMeeting ?? 0;
    node.querySelector('.v-total').textContent = m.total ?? 0;
    node.querySelector('.v-email').textContent = `${m.withEmail ?? 0}/${m.total ?? 0}`;
    node.querySelector('.v-start').textContent = fmtTime(m.startedAt, false).replace(/^0/, '');
    const src = sourceLine(m);
    const srcEl = node.querySelector('.src');
    srcEl.className = 'src ' + src.cls;
    srcEl.textContent = src.text;
    const saved = node.querySelector('.saved');
    if (info && info.askDialog) {
      saved.textContent = 'Still recording. File updates are paused until the Chrome setting above is changed.';
    } else if (info && info.lastSavedAt) {
      saved.textContent = `Saved ${fmtTime(info.lastSavedAt)} · updates every ${state.settings.intervalMin < 1 ? '30 s' : state.settings.intervalMin + ' min'}`;
      if (info.warning) saved.append(el('div', { class: 'err' }, info.warning));
    } else saved.textContent = 'The first save happens a few seconds after joining.';
    fileLinks(node.querySelector('.files'), info);
    const sel = node.querySelector('.cl-select');
    classListOptions(sel, m.classListId);
    sel.addEventListener('change', async () => {
      await send({ type: 'update-session', id: m.id, patch: { classListId: sel.value || null } });
      await send({ type: 'save-now', id: m.id, reason: 'classlist' });
      refresh();
    });
    const saveBtn = node.querySelector('.save');
    saveBtn.addEventListener('click', async () => {
      saveBtn.disabled = true;
      saveBtn.textContent = 'Saving…';
      await send({ type: 'save-now', id: m.id, reason: 'popup' });
      saveBtn.disabled = false;
      saveBtn.textContent = 'Save now';
      refresh();
    });
    const stopBtn = node.querySelector('.stop');
    stopBtn.addEventListener('click', async () => {
      stopBtn.disabled = true;
      stopBtn.textContent = 'Stopping…';
      await send({ type: 'stop', id: m.id });
      setTimeout(refresh, 600);
    });
    live.append(node);
  }
}

// ---------- recent ----------
function renderRecent() {
  const list = $('#recentList');
  list.innerHTML = '';
  const done = state.sessions.filter((s) => !s.active).slice(0, 15);
  if (!done.length) { list.append(el('div', { class: 'empty' }, 'Finished meetings will appear here.')); return; }
  for (const m of done) {
    const info = state.saves['save:' + m.id];
    const when = `${fmtDate(m.startedAt).replace(/, \d{4}$/, '')} · ${fmtTime(m.startedAt, false)}`;
    const meta = el('div', { class: 'meta' },
      el('div', { class: 't', title: m.title }, m.title || 'Teams meeting'),
      el('div', { class: 's' }, `${when} · ${m.total ?? 0} people`));
    const btns = el('div', { class: 'btns' });
    if (info && info.files) {
      const f = Object.values(info.files).find((x) => x && x.ok && x.id != null);
      if (f) {
        const open = el('button', { title: 'Show the saved file in its folder' }, 'Show');
        open.addEventListener('click', () => { try { chrome.downloads.show(f.id); } catch (e) { /* ignore */ } });
        btns.append(open);
      }
    }
    for (const fmt of ['xlsx', 'docx', 'pdf']) {
      const b = el('button', { title: `Save this report as ${FORMAT_INFO[fmt].label}` }, FORMAT_INFO[fmt].label);
      b.addEventListener('click', async () => {
        b.disabled = true;
        await send({ type: 'export', id: m.id, fmt });
        b.disabled = false;
        refresh();
      });
      btns.append(b);
    }
    const del = el('button', { class: 'del', title: 'Remove from this list (saved files stay in your folder)' }, '✕');
    del.addEventListener('click', async () => {
      if (!confirm(`Remove "${m.title}" from the list? Files already saved in your Downloads folder are not deleted.`)) return;
      await send({ type: 'delete-session', id: m.id });
      refresh();
    });
    btns.append(del);
    list.append(el('div', { class: 'item' }, meta, btns));
  }
}

// ---------- settings ----------
let noteTimer = null;
async function saveSettings(patch) {
  state.settings = normalizeSettings({ ...state.settings, ...patch });
  await chrome.storage.local.set({ settings: state.settings });
  const n = $('#savedNote');
  n.hidden = false;
  clearTimeout(noteTimer);
  noteTimer = setTimeout(() => { n.hidden = true; }, 1200);
}

function renderSettings() {
  const s = state.settings;
  for (const cb of document.querySelectorAll('#formats input')) cb.checked = s.formats.includes(cb.value);
  $('#intervalMin').value = String(s.intervalMin);
  $('#folder').value = s.folder;
  $('#sortBy').value = s.sortBy;
  $('#minPercent').value = s.minPercent;
  for (const k of ['autoStart', 'includeSelf', 'showBadge', 'hideDownloadBubble', 'idbLookup']) $('#' + k).checked = !!s[k];
}

function wireSettings() {
  for (const cb of document.querySelectorAll('#formats input')) {
    cb.addEventListener('change', () => {
      const f = Array.from(document.querySelectorAll('#formats input')).filter((x) => x.checked).map((x) => x.value);
      if (!f.length) { cb.checked = true; return; }
      saveSettings({ formats: f });
    });
  }
  $('#intervalMin').addEventListener('change', (e) => saveSettings({ intervalMin: Number(e.target.value) }));
  $('#folder').addEventListener('change', (e) => saveSettings({ folder: e.target.value }));
  $('#sortBy').addEventListener('change', (e) => saveSettings({ sortBy: e.target.value }));
  $('#minPercent').addEventListener('change', (e) => saveSettings({ minPercent: Number(e.target.value) }));
  for (const k of ['autoStart', 'includeSelf', 'showBadge', 'hideDownloadBubble', 'idbLookup']) {
    $('#' + k).addEventListener('change', (e) => saveSettings({ [k]: e.target.checked }));
  }
}

// ---------- class lists ----------
function renderClassLists() {
  const box = $('#classLists');
  box.innerHTML = '';
  if (!state.classlists.length) { box.append(el('div', { class: 'empty' }, 'No class lists yet.')); return; }
  for (const c of state.classlists) {
    const del = el('button', { class: 'del', title: 'Delete this class list' }, '✕');
    del.addEventListener('click', async () => {
      if (!confirm(`Delete the class list "${c.name}"?`)) return;
      const classlists = state.classlists.filter((x) => x.id !== c.id);
      await chrome.storage.local.set({ classlists });
      await chrome.storage.local.remove('cl:' + c.id);
      refresh();
    });
    const found = [c.hasRoll ? 'roll no.' : '', c.hasEmail ? 'emails' : ''].filter(Boolean).join(', ');
    box.append(el('div', { class: 'item' },
      el('div', { class: 'meta' }, el('div', { class: 't' }, c.name), el('div', { class: 's' }, `${c.count} students${found ? ' · with ' + found : ''}`)),
      el('div', { class: 'btns' }, del)));
  }
}

function wireClassImport() {
  $('#clImport').addEventListener('click', async () => {
    const msg = $('#clMsg');
    const file = $('#clFile').files[0];
    const name = $('#clName').value.trim() || (file ? file.name.replace(/\.[^.]+$/, '') : '');
    if (!file) { msg.textContent = 'Choose an Excel or CSV file first.'; return; }
    try {
      const { students, found } = await readClassListFile(file);
      if (!students.length) { msg.textContent = 'No student names found in that file.'; return; }
      const id = 'c' + Date.now().toString(36);
      const entry = { id, name, count: students.length, hasRoll: found.roll, hasEmail: found.email, createdAt: Date.now() };
      await chrome.storage.local.set({ ['cl:' + id]: { id, name, students }, classlists: [...state.classlists, entry] });
      msg.textContent = `Imported ${students.length} students${found.roll ? ', with roll numbers' : ''}${found.email ? ', with emails' : ''}.`;
      $('#clFile').value = '';
      $('#clName').value = '';
      refresh();
    } catch (e) {
      msg.textContent = String(e && e.message || e);
    }
  });
}

// ---------- diagnostics ----------
function wireDiag() {
  $('#diagBtn').addEventListener('click', async (e) => {
    e.preventDefault();
    const r = await send({ type: 'diag' });
    const text = JSON.stringify({ ...r, userAgent: navigator.userAgent, at: new Date().toISOString() }, null, 2);
    try { await navigator.clipboard.writeText(text); $('#diagMsg').textContent = 'Copied.'; } catch (err) { $('#diagMsg').textContent = 'Could not copy.'; }
    setTimeout(() => { $('#diagMsg').textContent = ''; }, 2000);
  });
}

function renderAlert() {
  $('#askAlert').hidden = !(state.askDialogAt && Date.now() - state.askDialogAt < 12 * 3600 * 1000);
}

async function refresh() {
  await load();
  renderAlert();
  renderLive();
  renderRecent();
  renderClassLists();
}

(async () => {
  $("#ver").textContent = `Version ${chrome.runtime.getManifest().version}`;
  await load();
  renderSettings();
  wireSettings();
  wireClassImport();
  wireDiag();
  $('#openDlSettings').addEventListener('click', () => send({ type: 'open-download-settings' }));
  $('#retrySaving').addEventListener('click', async (e) => {
    e.target.disabled = true;
    await send({ type: 'retry-saving' });
    e.target.disabled = false;
    refresh();
  });
  renderAlert();
  renderLive();
  renderRecent();
  renderClassLists();
  let pending = null;
  chrome.storage.onChanged.addListener((ch, area) => {
    if (area !== 'local') return;
    if (!Object.keys(ch).some((k) => k === 'sessions' || k.startsWith('save:') || k === 'classlists' || k === 'askDialogAt')) return;
    clearTimeout(pending);
    // Don't re-render while the user is typing a title.
    pending = setTimeout(() => { if (!document.activeElement || !document.activeElement.classList.contains('title')) refresh(); }, 300);
  });
})();
