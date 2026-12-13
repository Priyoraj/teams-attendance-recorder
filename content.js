// Teams Attendance Recorder — content script (runs on the Teams web page).
// Tracks who is in the meeting for the whole session and stores it; the background
// worker turns the stored session into Excel / Word / PDF / CSV files on a timer.
(() => {
  'use strict';

  const TOKEN = Math.random().toString(36).slice(2);
  window.__tarInstance = TOKEN;
  const alive = () => {
    try { return window.__tarInstance === TOKEN && !!(chrome.runtime && chrome.runtime.id); } catch (e) { return false; }
  };

  const TAG = '__TAR_v1';
  const TICK_MS = 3000;
  const DEFAULTS = {
    formats: ['xlsx'], intervalMin: 1, folder: 'Teams Attendance', autoStart: true, includeSelf: true,
    sortBy: 'name', minPercent: 0, showBadge: true, hideDownloadBubble: true, idbLookup: true,
  };
  let settings = { ...DEFAULTS };

  // ---------------- small helpers ----------------
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const GUID_RE = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i;
  const MRI_RE = /8:(orgid|teamsvisitor|live|guest|sfb|gid|acs):[A-Za-z0-9._\-]+/i;
  const EMAIL_RE_G = /[A-Za-z0-9._%+'-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}/g;
  const BAD_DOMAIN = /(^|\.)(thread\.v2|thread\.skype|thread\.tacv2|unq\.gbl\.spaces|spaces\.skype\.com|notification\.skype)$/i;
  const guidOf = (s) => { const m = typeof s === 'string' ? s.match(GUID_RE) : null; return m ? m[0].toLowerCase() : ''; };
  function cleanEmail(e) {
    if (typeof e !== 'string') return '';
    const m = e.trim().match(/^[A-Za-z0-9._%+'-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}$/);
    if (!m) return '';
    const lower = m[0].toLowerCase();
    return BAD_DOMAIN.test(lower.split('@')[1]) ? '' : lower;
  }
  function normName(s) {
    return String(s || '').normalize('NFKD').replace(/[̀-ͯ]/g, '').toLowerCase()
      .replace(/\((guest|external|unverified|you|organi[sz]er|presenter|attendee)\)/g, ' ')
      .replace(/[^\p{L}\p{N}\s]/gu, ' ').replace(/\s+/g, ' ').trim();
  }
  function cleanName(s) {
    return String(s || '')
      .replace(/\((guest|external|unverified|you|me|organi[sz]er|co-?organi[sz]er|presenter|attendee)\)/gi, ' ')
      .replace(/\s+/g, ' ').trim();
  }
  const pad2 = (n) => String(n).padStart(2, '0');
  function fmtTime(ts) {
    const d = new Date(ts);
    let h = d.getHours();
    const ap = h >= 12 ? 'PM' : 'AM';
    h = h % 12 || 12;
    return `${pad2(h)}:${pad2(d.getMinutes())}:${pad2(d.getSeconds())} ${ap}`;
  }
  const send = (msg) => {
    if (!alive()) return Promise.resolve(null);
    try { return chrome.runtime.sendMessage(msg).catch(() => null); } catch (e) { return Promise.resolve(null); }
  };

  // ---------------- data coming from page-hook.js ----------------
  let lastCall = null;
  let lastCallAt = 0;
  window.addEventListener('message', (ev) => {
    if (ev.source !== window || !alive()) return;
    const d = ev.data;
    if (!d || d[TAG] !== true || d.dir !== 'from-page') return;
    if (d.type === 'call' && d.payload) { lastCall = d.payload; lastCallAt = Date.now(); }
    if (d.type === 'profiles' && Array.isArray(d.payload)) onProfiles(d.payload);
  });
  const toPage = (type) => { try { window.postMessage({ [TAG]: true, dir: 'to-page', type }, location.origin); } catch (e) { /* ignore */ } };

  // ---------------- email directory (learned from Teams profile data) ----------------
  const directory = new Map(); // guid -> { e, n, t }
  const nameDir = new Map(); // normalized name -> Set(emails)  (only used when unique)
  let dirDirty = false;
  let dirWriteAt = 0;

  function learn(guid, email, name) {
    email = cleanEmail(email);
    if (!email) return false;
    let changed = false;
    if (guid) {
      const cur = directory.get(guid);
      if (!cur || cur.e !== email) { directory.set(guid, { e: email, n: name || (cur && cur.n) || '', t: Date.now() }); dirDirty = true; changed = true; }
    }
    const nn = normName(name);
    if (nn) {
      if (!nameDir.has(nn)) nameDir.set(nn, new Set());
      const set = nameDir.get(nn);
      if (!set.has(email)) { set.add(email); changed = true; }
    }
    return changed;
  }

  function onProfiles(list) {
    let changed = false;
    for (const p of list.slice(0, 5000)) {
      if (!p) continue;
      if (learn(p.guid || guidOf(p.mri), p.email, p.name)) changed = true;
    }
    if (changed && S) {
      let any = false;
      for (const r of Object.values(S.people)) if (!r.email && assignEmail(r, {})) any = true;
      if (any) markChanged();
    }
  }

  async function persistDirectory(force) {
    if (!dirDirty || !alive()) return;
    if (!force && Date.now() - dirWriteAt < 20000) return;
    dirWriteAt = Date.now();
    dirDirty = false;
    try {
      const { emailDirectory = {} } = await chrome.storage.local.get('emailDirectory');
      for (const [g, v] of directory) emailDirectory[g] = v;
      let entries = Object.entries(emailDirectory);
      if (entries.length > 8000) {
        entries.sort((a, b) => (b[1].t || 0) - (a[1].t || 0));
        entries = entries.slice(0, 8000);
      }
      await chrome.storage.local.set({ emailDirectory: Object.fromEntries(entries) });
    } catch (e) { dirDirty = true; }
  }

  // ---------------- session state ----------------
  let S = null;
  let starting = false;
  let notInMeetingSince = 0;
  let endedSeen = false;
  let lastObservationAt = 0;
  let writeTimer = null;
  let lastWriteAt = 0;
  let lastSaveInfo = null;
  let lastSweepAt = 0;
  let lastEnrichAt = 0;
  let lastIdbAt = 0;
  let idbRunning = false;
  const manualStops = new Set();

  const countPresent = () => (S ? Object.values(S.people).filter((r) => r.present).length : 0);

  function newSession(info, now) {
    return {
      v: 1,
      id: 'm' + now.toString(36) + Math.random().toString(36).slice(2, 6),
      title: info.title || 'Teams meeting',
      customTitle: '',
      callId: info.callId || '',
      threadId: info.threadId || '',
      origin: location.origin,
      startedAt: now,
      updatedAt: now,
      endedAt: null,
      active: true,
      rev: 0,
      source: '',
      people: {},
      events: [],
      classListId: info.classListId || null,
      warning: '',
    };
  }

  function markChanged() {
    if (!S) return;
    S.rev = (S.rev || 0) + 1;
    if (!writeTimer) writeTimer = setTimeout(writeSession, 1500);
  }

  async function writeSession() {
    clearTimeout(writeTimer);
    writeTimer = null;
    if (!S || !alive()) return;
    S.updatedAt = Date.now();
    lastWriteAt = S.updatedAt;
    try { await chrome.storage.local.set({ ['sess:' + S.id]: S }); } catch (e) { return; }
    sendMeta();
  }

  function sendMeta() {
    if (!S) return;
    const people = Object.values(S.people);
    send({
      type: 'meta',
      meta: {
        id: S.id,
        title: S.customTitle || S.title || 'Teams meeting',
        baseTitle: S.title || '',
        startedAt: S.startedAt,
        endedAt: S.endedAt || null,
        active: !!S.active,
        updatedAt: S.updatedAt,
        inMeeting: people.filter((r) => r.present).length,
        total: people.length,
        withEmail: people.filter((r) => r.email).length,
        source: S.source || '',
        warning: S.warning || '',
        threadId: S.threadId || '',
        callId: S.callId || '',
        classListId: S.classListId || null,
        origin: location.origin,
      },
    });
  }

  function rekey(r, newKey) {
    const old = r.key;
    delete S.people[old];
    r.key = newKey;
    S.people[newKey] = r;
    for (const ev of S.events) if (ev[1] === old) ev[1] = newKey;
  }

  function resolveKey(o) {
    if (S.people[o.key]) return o.key;
    const people = Object.values(S.people);
    if (o.guid) {
      const g = people.find((r) => r.guid && r.guid === o.guid);
      if (g) return g.key;
    }
    const n = normName(o.name);
    if (n && n !== 'unknown' && n !== 'me') {
      const same = people.filter((r) => normName(r.name) === n && (!r.guid || !o.guid) && !!r.self === !!o.self);
      if (same.length === 1) {
        const r = same[0];
        if (o.key.startsWith('id:') && !r.key.startsWith('id:')) { rekey(r, o.key); return o.key; }
        return r.key;
      }
    }
    return o.key;
  }

  function assignEmail(r, o) {
    if (r.email) return false;
    let e = ((o && o.emails) || []).map(cleanEmail).find(Boolean) || '';
    let src = e ? (o.source === 'dom' ? 'page' : 'teams') : '';
    if (e && r.guid) learn(r.guid, e, r.name);
    if (!e && r.guid && directory.has(r.guid)) { e = directory.get(r.guid).e; src = 'profile'; }
    if (!e && !r.guest) {
      const set = nameDir.get(normName(r.name));
      if (set && set.size === 1) { e = [...set][0]; src = 'profile-name'; }
    }
    if (!e) return false;
    r.email = e;
    r.emailSource = src;
    return true;
  }

  // list: observations [{ key, name, id, guid, role, guest, self, emails, source }]
  // complete: the list is known to contain EVERYONE currently in the meeting
  function applyObservation(list, now, complete, missLimit) {
    let changed = false;
    const seen = new Set();
    for (const o of list) {
      const key = resolveKey(o);
      if (seen.has(key)) continue;
      seen.add(key);
      let r = S.people[key];
      if (!r) {
        // Anyone found in the first seconds of a new recording was already in the meeting.
        const joinAt = !S.resumes && now - S.startedAt < 10000 ? S.startedAt : now;
        r = S.people[key] = {
          key, name: o.name || 'Unknown', email: '', emailSource: '', role: o.role || '', guest: !!o.guest, self: !!o.self,
          id: o.id || '', guid: o.guid || '', firstSeen: joinAt, lastSeen: now, present: true, intervals: [[joinAt, null]], joins: 1, missing: 0,
        };
        S.events.push([joinAt, key, 'J']);
        changed = true;
      } else {
        if (!r.present) {
          const last = r.intervals[r.intervals.length - 1];
          if (r.resumeCandidate && last && last[1] != null && now - last[1] < 180000) {
            last[1] = null; // the recorder restarted; this person never really left
          } else {
            r.intervals.push([now, null]);
            r.joins = (r.joins || 0) + 1;
            S.events.push([now, key, 'J']);
          }
          r.present = true;
          changed = true;
        }
        r.lastSeen = now;
        r.missing = 0;
        if (o.name && o.name !== r.name && (r.name === 'Unknown' || r.name === 'Me' || o.source !== 'dom')) { r.name = o.name; changed = true; }
        if (o.role && o.role !== r.role) { r.role = o.role; changed = true; }
        if (o.id && !r.id) { r.id = o.id; r.guid = o.guid || guidOf(o.id); changed = true; }
        if (o.self && !r.self) { r.self = true; changed = true; }
      }
      r.resumeCandidate = false;
      if (assignEmail(r, o)) changed = true;
    }
    if (complete) {
      for (const r of Object.values(S.people)) {
        if (r.resumeCandidate) r.resumeCandidate = false;
        if (!r.present || seen.has(r.key)) continue;
        r.missing = (r.missing || 0) + 1;
        if (r.missing >= missLimit) {
          r.present = false;
          const last = r.intervals[r.intervals.length - 1];
          if (last && last[1] == null) last[1] = Math.max(last[0], r.lastSeen);
          S.events.push([r.lastSeen, r.key, 'L']);
          changed = true;
        }
      }
    }
    if (S.events.length > 20000) S.events.splice(0, S.events.length - 20000);
    lastObservationAt = now;
    if (changed) markChanged();
  }

  // ---------------- source 1: Teams' live call data ----------------
  function classifyState(s) {
    if (typeof s === 'number') {
      if ([3, 4, 5, 8, 9].includes(s)) return 'connected';
      if ([6, 7].includes(s)) return 'ended';
      if ([10, 15].includes(s)) return 'waiting';
      return 'other';
    }
    if (typeof s === 'string') {
      const l = s.toLowerCase();
      if (/disconnect|ended|terminated/.test(l)) return 'ended';
      if (/lobby/.test(l)) return 'waiting';
      if (/connected|hold|observ|earlymedia/.test(l)) return 'connected';
      return 'other';
    }
    return 'unknown';
  }

  function callObs(p, self) {
    if (!p) return null;
    const name = cleanName(p.name);
    if (!name && !p.id) return null;
    const guest = /^8:(teamsvisitor|guest|anonymous)/i.test(p.id || '') || /\((guest|unverified)\)/i.test(p.name || '');
    const key = guest ? 'guest:' + normName(name) : (p.id ? 'id:' + p.id.toLowerCase() : 'name:' + normName(name));
    return { key, name: name || (self ? 'Me' : 'Unknown'), id: p.id || '', guid: guidOf(p.id), role: p.role || '', guest, self: !!self, emails: p.emails || [], source: 'call' };
  }

  function observeCall(call, now) {
    S.source = 'call';
    if (!S.threadId && call.threadId) S.threadId = call.threadId;
    if (!S.callId && call.callId) S.callId = call.callId;
    if (call.title && (!S.title || S.title === 'Teams meeting')) { S.title = call.title; markChanged(); }
    const list = [];
    if (call.self) list.push(callObs(call.self, true));
    for (const p of call.participants || []) if (!p.lobby) list.push(callObs(p, false));
    const obs = list.filter(Boolean);
    // Teams briefly empties the list while reconnecting; don't treat that as everyone leaving.
    const others = obs.filter((o) => !o.self).length;
    const complete = !(others === 0 && countPresent() > 2);
    applyObservation(obs, now, complete, 2);
    S.expected = obs.length;
    setWarning('');
  }

  // ---------------- source 2: the People panel (fallback + email hints) ----------------
  const ROW_SEL = '[role="treeitem"],[role="listitem"]';
  const ROW_SEL_FALLBACK = '[data-tid*="participant"],[data-tid*="roster-item"]';
  const HEADER_SEL = '[role="treeitem"][aria-expanded],[role="heading"],h2,h3,h4,button[aria-expanded],[data-tid*="section"],[data-tid*="header"],[aria-level="1"]';
  const PANEL_SELECTORS = [
    '[data-tid="roster"]', '[data-tid="people-pane"]', '[data-tid*="roster-list"]', '[data-tid*="participant-list"]',
    '[data-tid*="participants-list"]', '[role="tree"][aria-label*="articipant" i]', '[role="list"][aria-label*="articipant" i]',
    '[aria-label="Participants"]', '[aria-label="People"]',
  ];
  const SECTION_WORDS = /^(in this meeting|in the meeting|in meeting|in call|participants|people|presenters?|attendees?|organi[sz]ers?|co-?organi[sz]ers?|panelists?|speakers?|others invited|invited|suggestions?|suggested|waiting in (the )?lobby|in (the )?lobby|lobby|waiting|not in (the )?meeting|not joined|declined|tentative|accepted|no response|offline|others)\b/i;
  const SECTION_OUT = /invited|suggest|lobby|waiting|not in (the )?(meeting|call)|not joined|declined|tentative|no response|offline|left the meeting/i;
  const STATUS_LINE = /^(organi[sz]er|co-?organi[sz]er|presenter|attendee|panelist|guest|external|unverified|muted|unmuted|mic(rophone)?( is)? (on|off|muted)|camera( is)? (on|off)|video( is)? (on|off)|raised (a |their )?hand|hand raised|speaking|you|presenting|in (the )?lobby|on hold|mobile|phone|dial-?in|more options|more actions|mute|unmute|pin|unpin|spotlight|admit|deny|view profile|remove( from meeting)?|make an attendee|make a presenter|invite|share invite|joined|left|available|away|busy|offline|do not disturb|in a (call|meeting)|presenting now)$/i;

  const isVisible = (el) => !!(el && (el.offsetWidth || el.offsetHeight || el.getClientRects().length));

  function findRosterPanel() {
    for (const sel of PANEL_SELECTORS) {
      let els;
      try { els = document.querySelectorAll(sel); } catch (e) { continue; }
      for (const el of els) {
        if (el.tagName === 'BUTTON' || !isVisible(el)) continue;
        if (el.querySelector(ROW_SEL) || el.querySelector(ROW_SEL_FALLBACK)) return el;
      }
    }
    for (const h of document.querySelectorAll('h1,h2,h3,[role="heading"]')) {
      const t = (h.textContent || '').trim();
      if (!/^(participants|people)\b/i.test(t) || !isVisible(h)) continue;
      let c = h.parentElement;
      for (let i = 0; i < 6 && c; i++, c = c.parentElement) {
        if (c.querySelector(ROW_SEL)) return c;
      }
    }
    return null;
  }

  function findHangupButton() {
    return document.querySelector('#hangup-button, button[data-tid="hangup-main-btn"], button[data-tid="call-hangup"], button[aria-label="Leave"], [role="toolbar"] button[aria-label^="Leave"]');
  }
  function findRosterButton() {
    return document.querySelector('#roster-button, button[data-tid="roster-button"], button[aria-label^="People"], button[aria-label*="participants" i]');
  }

  function headerLabel(el) {
    const al = (el.getAttribute('aria-label') || '').trim();
    if (al && al.length < 100) return al;
    const t = (el.innerText || el.textContent || '').split('\n').map((s) => s.trim()).find(Boolean) || '';
    return t;
  }
  function isHeaderEl(el) {
    const label = headerLabel(el);
    if (!label || label.length > 80) return false;
    return SECTION_WORDS.test(label) || (/\(\d+\)\s*$/.test(label) && (el.hasAttribute('aria-expanded') || !!el.querySelector(ROW_SEL)));
  }
  function isNameLike(c) {
    if (!c || c.length < 2 || c.length > 80) return false;
    if (!/\p{L}/u.test(c)) return false;
    if (STATUS_LINE.test(c)) return false;
    if (/^[A-Z]{1,3}$/.test(c)) return false; // avatar initials
    if (SECTION_WORDS.test(c) && /\(\d+\)/.test(c)) return false;
    return true;
  }

  function scanAttrs(row) {
    const emails = [];
    let mri = '';
    const els = [row, ...row.querySelectorAll('*')].slice(0, 80);
    for (const el of els) {
      for (const a of el.attributes) {
        const v = a.value;
        if (!v || v.length > 1000) continue;
        if (v.includes('@')) for (const m of v.matchAll(EMAIL_RE_G)) { const e = cleanEmail(m[0]); if (e && !emails.includes(e)) emails.push(e); }
        if (!mri && (v.includes('8:') || v.includes('8%3A') || v.includes('8%3a'))) {
          let dv = v;
          try { dv = decodeURIComponent(v); } catch (e) { /* keep raw */ }
          const m = dv.match(MRI_RE);
          if (m) mri = m[0];
        }
      }
    }
    return { emails, mri };
  }

  function rowItem(el, sectionRole) {
    const raw = el.innerText || el.textContent || '';
    const al = el.getAttribute('aria-label') || '';
    let name = '';
    for (const line of raw.split('\n')) {
      const c = cleanName(line.trim());
      if (isNameLike(c)) { name = c; break; }
    }
    if (!name && al) {
      const c = cleanName(al.split(',')[0]);
      if (isNameLike(c)) name = c;
    }
    if (!name) return null;
    const all = `${raw} ${al}`;
    let role = sectionRole || '';
    if (/co-?organi[sz]er/i.test(all)) role = 'coorganizer';
    else if (/\borgani[sz]er\b/i.test(all)) role = 'organizer';
    else if (/\bpresenter\b/i.test(all)) role = 'presenter';
    const guest = /\((guest|unverified)\)|\bguest\b|\bunverified\b/i.test(all);
    const self = /\((you|me)\)/i.test(all);
    const { emails, mri } = scanAttrs(el);
    return { name, emails, id: mri, guid: guidOf(mri), role, guest, self, source: 'dom' };
  }

  function docOrder(a, b) {
    if (a === b) return 0;
    return a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1;
  }

  // Reads the rows currently rendered in the panel. `known` remembers the section of rows
  // seen in earlier scroll positions so a partly-scrolled view is still classified right.
  function collectRoster(panel, carry, known) {
    let rows = Array.from(panel.querySelectorAll(ROW_SEL));
    if (!rows.length) rows = Array.from(panel.querySelectorAll(ROW_SEL_FALLBACK));
    const rowSet = new Set(rows);
    const headers = Array.from(panel.querySelectorAll(HEADER_SEL)).filter(isHeaderEl);
    const headerSet = new Set(headers);
    const all = Array.from(new Set([...rows, ...headers])).sort(docOrder);
    let cur = null;
    let sectionRole = '';
    let inCount = 0;
    let roleSum = 0;
    const items = [];
    const nameCount = new Map();
    for (const el of all) {
      if (headerSet.has(el)) {
        const label = headerLabel(el);
        cur = SECTION_OUT.test(label) ? 'out' : 'in';
        sectionRole = /co-?organi[sz]er/i.test(label) ? 'coorganizer' : /organi[sz]er/i.test(label) ? 'organizer'
          : /presenter/i.test(label) ? 'presenter' : /attendee/i.test(label) ? 'attendee' : '';
        const m = label.match(/\((\d+)\)/);
        if (m && cur === 'in') {
          if (/in (this|the) meeting|participants|in call/i.test(label)) inCount = Math.max(inCount, +m[1]);
          else roleSum += +m[1];
        }
        continue;
      }
      if (!rowSet.has(el) || el.querySelector(ROW_SEL)) continue; // skip group rows that contain other rows
      const it = rowItem(el, sectionRole);
      if (!it) continue;
      const nn = normName(it.name);
      let key;
      if (it.id && !it.guest) key = 'id:' + it.id.toLowerCase();
      else if (it.guest) key = 'guest:' + nn;
      else {
        const c = (nameCount.get(nn) || 0) + 1;
        nameCount.set(nn, c);
        key = 'name:' + nn + (c > 1 ? '#' + c : '');
      }
      it.key = key;
      let sec = cur;
      if (sec == null && known && known.has(key)) { sec = known.get(key); cur = sec; }
      if (sec == null) sec = carry || 'in';
      if (known) known.set(key, sec);
      if (sec === 'out') continue;
      items.push(it);
    }
    return { items, expected: inCount || roleSum, carry: cur || carry || 'in' };
  }

  function scrollBox(panel) {
    const row = panel.querySelector(ROW_SEL) || panel.querySelector(ROW_SEL_FALLBACK);
    if (!row) return null;
    let el = row.parentElement;
    for (let i = 0; el && el !== document.body && i < 14; i++, el = el.parentElement) {
      const cs = getComputedStyle(el);
      if (/(auto|scroll|overlay)/.test(cs.overflowY) && el.scrollHeight > el.clientHeight + 4) return el;
    }
    return null;
  }

  function needsSweep(sc, res) {
    if (res.expected) return res.items.length < res.expected;
    let h = 0;
    sc.querySelectorAll(ROW_SEL).forEach((r) => { h += r.getBoundingClientRect().height; });
    return h < sc.scrollHeight * 0.85;
  }

  let sweeping = false;
  async function sweep(panel, sc) {
    if (sweeping) return null;
    sweeping = true;
    const orig = sc.scrollTop;
    const items = new Map();
    const known = new Map();
    let carry = 'in';
    let expected = 0;
    let complete = false;
    try {
      sc.scrollTop = 0;
      sc.dispatchEvent(new Event('scroll'));
      await sleep(180);
      for (let step = 0; step < 120; step++) {
        const r = collectRoster(panel, carry, known);
        carry = r.carry;
        expected = Math.max(expected, r.expected);
        for (const it of r.items) if (!items.has(it.key)) items.set(it.key, it);
        if (sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 2) { complete = true; break; }
        const before = sc.scrollTop;
        sc.scrollTop = before + Math.max(40, Math.floor(sc.clientHeight * 0.7));
        sc.dispatchEvent(new Event('scroll'));
        await sleep(180);
        if (sc.scrollTop === before) { complete = true; break; }
      }
    } finally {
      sc.scrollTop = orig;
      sc.dispatchEvent(new Event('scroll'));
      sweeping = false;
    }
    const list = [...items.values()];
    return { items: list, expected, complete: complete && (!expected || list.length >= expected) };
  }

  async function readRoster({ allowSweep }) {
    const panel = findRosterPanel();
    if (!panel) return { found: false, items: [], complete: false, expected: 0 };
    let res = collectRoster(panel, 'in', null);
    const sc = scrollBox(panel);
    const partial = sc && needsSweep(sc, res);
    if (!partial) {
      res.complete = !res.expected || res.items.length >= res.expected;
    } else if (allowSweep) {
      lastSweepAt = Date.now();
      const sw = await sweep(panel, sc);
      res = sw || { ...res, complete: false };
      if (!res.complete) lastSweepAt = Date.now() - 20000; // try again in about 10 s
    } else {
      res.complete = false;
    }
    return { found: true, ...res };
  }

  function observeDom(dom, now) {
    S.source = 'dom';
    applyObservation(dom.items, now, dom.complete, 2);
    S.expected = dom.expected || dom.items.length;
    const present = countPresent();
    if (dom.expected && present < dom.expected) setWarning(`Reading the People panel: ${present} of ${dom.expected} found so far.`);
    else setWarning('');
  }

  // When live call data is working, the panel is only used to pick up emails / ids.
  function enrichFromDom(dom) {
    let changed = false;
    for (const it of dom.items) {
      const people = Object.values(S.people);
      let r = (it.guid && people.find((p) => p.guid === it.guid))
        || (() => { const same = people.filter((p) => normName(p.name) === normName(it.name)); return same.length === 1 ? same[0] : null; })();
      if (!r) continue;
      if (!r.guid && it.guid) { r.guid = it.guid; changed = true; }
      if (assignEmail(r, it)) changed = true;
    }
    if (changed) markChanged();
  }

  function setWarning(w) {
    if (!S || S.warning === w) return;
    S.warning = w;
    markChanged();
  }

  function domTitle() {
    for (const s of ['[data-tid="call-title"]', '[data-tid="meeting-title"]', '[data-tid="calling-header-title"]', '[data-tid*="meeting-title"]', '[data-tid*="call-title"]']) {
      const el = document.querySelector(s);
      const t = el && (el.getAttribute('title') || el.textContent || '').trim();
      if (t && t.length < 150) return t;
    }
    let t = (document.title || '').replace(/\s*\|\s*Microsoft Teams.*$/i, '').replace(/^\(\d+\)\s*/, '').trim();
    if (/^(microsoft teams|teams|calendar|chat|activity|calls?|meeting|meet|meet now)$/i.test(t)) t = '';
    return t;
  }

  // ---------------- emails from Teams' own local cache (IndexedDB) ----------------
  function profileFrom(o) {
    if (!o || typeof o !== 'object' || Array.isArray(o)) return null;
    let email = '';
    for (const k of ['email', 'mail', 'userPrincipalName', 'upn', 'emailAddress', 'smtpAddress', 'sipAddress']) {
      let v = o[k];
      if (v && typeof v === 'object') v = v.address;
      if (typeof v === 'string' && k === 'sipAddress') v = v.replace(/^sip:/i, '');
      email = cleanEmail(v);
      if (email) break;
    }
    if (!email) return null;
    let guid = '';
    for (const k of ['mri', 'id', 'objectId', 'userId', 'aadObjectId', 'oid', 'userMri']) {
      if (typeof o[k] === 'string' && !guid) guid = guidOf(o[k]);
    }
    const name = typeof o.displayName === 'string' ? o.displayName : (typeof o.name === 'string' ? o.name : '');
    if (!guid && !name) return null;
    return { guid, email, name };
  }
  function harvestInto(v, out, depth = 0) {
    if (!v || typeof v !== 'object' || depth > 3 || out.length > 20000) return;
    if (Array.isArray(v)) { for (const x of v.slice(0, 500)) harvestInto(x, out, depth + 1); return; }
    const r = profileFrom(v);
    if (r) out.push(r);
    let n = 0;
    for (const k in v) {
      if (++n > 60) break;
      const c = v[k];
      if (c && typeof c === 'object') harvestInto(c, out, depth + 1);
    }
  }
  function openDb(name) {
    return new Promise((resolve, reject) => {
      let req;
      try { req = indexedDB.open(name); } catch (e) { reject(e); return; }
      req.onupgradeneeded = () => { try { req.transaction.abort(); } catch (e) { /* ignore */ } };
      req.onsuccess = () => { const db = req.result; db.onversionchange = () => db.close(); resolve(db); };
      req.onerror = () => reject(req.error);
      req.onblocked = () => reject(new Error('blocked'));
    });
  }
  function readStore(db, store, limit, cb) {
    return new Promise((resolve) => {
      let n = 0;
      let tx;
      try { tx = db.transaction(store, 'readonly'); } catch (e) { resolve(); return; }
      const req = tx.objectStore(store).openCursor();
      req.onsuccess = () => {
        const cur = req.result;
        if (!cur || n++ >= limit) { resolve(); return; }
        try { cb(cur.value); } catch (e) { /* ignore */ }
        cur.continue();
      };
      req.onerror = () => resolve();
      tx.onabort = () => resolve();
    });
  }
  async function scanIdb() {
    if (!indexedDB.databases) return [];
    const dbs = await indexedDB.databases();
    const names = dbs.map((d) => d.name).filter((n) => n && /profile|people|person|user|directory|contact|roster|member/i.test(n)).slice(0, 10);
    const recs = [];
    const deadline = Date.now() + 6000;
    for (const name of names) {
      if (Date.now() > deadline) break;
      let db;
      try { db = await openDb(name); } catch (e) { continue; }
      try {
        for (const store of Array.from(db.objectStoreNames)) {
          if (Date.now() > deadline) break;
          await readStore(db, store, 4000, (v) => harvestInto(v, recs));
        }
      } finally { try { db.close(); } catch (e) { /* ignore */ } }
    }
    return recs;
  }
  function maybeIdbLookup(now) {
    if (!settings.idbLookup || !S || idbRunning) return;
    if (lastIdbAt && now - lastIdbAt < 300000) return;
    const missing = Object.values(S.people).some((r) => !r.email && !r.guest);
    if (!missing) return;
    lastIdbAt = now;
    idbRunning = true;
    scanIdb().then((recs) => { if (recs.length) onProfiles(recs); }).catch(() => {}).finally(() => { idbRunning = false; });
  }

  // ---------------- session lifecycle ----------------
  function stopKey(call) { return (call && (call.threadId || call.callId)) || 'dom:' + location.origin; }

  async function startSession(call, how) {
    if (starting || S) return;
    starting = true;
    try {
      const now = Date.now();
      const info = {
        callId: (call && call.available && call.callId) || '',
        threadId: (call && call.available && call.threadId) || '',
        title: (call && call.available && call.title) || domTitle() || 'Teams meeting',
      };
      const res = await send({ type: 'find-resumable', ...info, how });
      if (!alive()) return;
      if (res && res.session) {
        S = res.session;
        const gap = now - (S.updatedAt || now);
        S.active = true;
        S.endedAt = null;
        S.endReason = null;
        for (const r of Object.values(S.people)) {
          r.missing = 0;
          const last = r.intervals[r.intervals.length - 1];
          if (r.present && last && last[1] == null && gap > 90000) {
            last[1] = Math.max(last[0], r.lastSeen);
            r.present = false;
            S.events.push([r.lastSeen, r.key, 'L']);
          }
          r.resumeCandidate = !r.present && (r.presentAtEnd || gap <= 90000);
          r.presentAtEnd = false;
        }
        S.resumes = (S.resumes || 0) + 1;
      } else {
        S = newSession({ ...info, classListId: res && res.classListId }, now);
      }
      notInMeetingSince = 0;
      lastSweepAt = 0; // read the whole People panel on the next tick
      lastSaveInfo = null;
      try {
        const k = 'save:' + S.id;
        lastSaveInfo = (await chrome.storage.local.get(k))[k] || null;
      } catch (e) { /* ignore */ }
      await writeSession();
      const id = S.id;
      setTimeout(() => { if (S && S.id === id) send({ type: 'save-now', id, reason: 'start' }); }, 8000);
    } finally {
      starting = false;
    }
  }

  async function endSession(reason) {
    if (!S) return;
    const endAt = Math.max(S.startedAt, lastObservationAt || Date.now());
    for (const r of Object.values(S.people)) {
      r.presentAtEnd = !!r.present;
      if (r.present) {
        const last = r.intervals[r.intervals.length - 1];
        if (last && last[1] == null) last[1] = Math.max(last[0], Math.min(endAt, r.lastSeen + 3000));
        r.present = false;
      }
    }
    S.active = false;
    S.endedAt = endAt;
    S.endReason = reason;
    S.warning = '';
    const id = S.id;
    await writeSession();
    await send({ type: 'session-ended', id });
    S = null;
    lastSaveInfo = null;
  }

  // ---------------- main loop ----------------
  let ticking = false;
  async function tick() {
    if (!alive()) { shutdown(); return; }
    if (ticking) return;
    ticking = true;
    try { await doTick(); } catch (e) { console.warn('[Teams Attendance]', e); } finally { ticking = false; }
  }

  async function doTick() {
    const now = Date.now();
    const call = lastCall && now - lastCallAt < 10000 ? lastCall : null;
    const callOk = !!(call && call.available);
    const st = callOk ? classifyState(call.state) : 'unknown';
    const hangup = !!findHangupButton();
    const useCall = callOk && (st === 'connected' || ((st === 'unknown' || st === 'other') && hangup && (call.participants || []).length > 0));

    let dom = null;
    if (!useCall) {
      dom = await readRoster({ allowSweep: !!S && now - lastSweepAt > 30000 });
    } else if (S && now - lastEnrichAt > 15000) {
      lastEnrichAt = now;
      dom = await readRoster({ allowSweep: false });
    }
    if (!alive()) return;

    // Starting needs a clear meeting signal; once recording, an open People panel also counts.
    const meetingSignal = useCall || (hangup && st !== 'ended');
    const inMeeting = meetingSignal || (!!S && !callOk && !!dom && dom.found && dom.items.length > 0);

    if (!S) {
      if (meetingSignal && settings.autoStart && !manualStops.has(stopKey(call))) await startSession(call, 'auto');
      if (!S) { renderPill(); return; }
    }

    if (inMeeting) {
      notInMeetingSince = 0;
      endedSeen = false;
      if (useCall) {
        observeCall(call, now);
        if (dom && dom.found) enrichFromDom(dom);
      } else if (dom && dom.found) {
        observeDom(dom, now);
      } else {
        S.source = S.source || 'none';
        setWarning('Can\'t see the participant list. Open the People panel in Teams.');
      }
    } else {
      if (!notInMeetingSince) notInMeetingSince = now;
      if (st === 'ended') endedSeen = true;
      const waited = now - notInMeetingSince;
      if ((endedSeen && waited >= 2500) || waited > 20000) {
        await endSession(endedSeen ? 'left-meeting' : 'meeting-closed');
        endedSeen = false;
        renderPill();
        return;
      }
    }

    maybeIdbLookup(now);
    persistDirectory(false);
    if (S && now - lastWriteAt > 15000) await writeSession();
    renderPill();
  }

  // ---------------- on-page status badge ----------------
  let pillHost = null;
  let pillRoot = null;
  let pillCollapsed = false;
  let pillHiddenFor = null;

  function ensurePill() {
    if (pillHost && document.documentElement.contains(pillHost)) return;
    pillHost = document.createElement('div');
    pillHost.id = 'teams-attendance-recorder-badge';
    pillHost.style.cssText = 'position:fixed;left:12px;bottom:12px;z-index:2147483646;';
    pillRoot = pillHost.attachShadow({ mode: 'open' });
    pillRoot.innerHTML = `<style>
      :host{all:initial}
      .pill{display:flex;align-items:center;gap:8px;font:12px/1.35 "Segoe UI",system-ui,sans-serif;color:#fff;
        background:rgba(36,36,44,.92);border:1px solid rgba(255,255,255,.12);border-radius:10px;padding:6px 8px 6px 10px;
        box-shadow:0 4px 14px rgba(0,0,0,.28);max-width:440px;user-select:none}
      .dot{width:9px;height:9px;border-radius:50%;background:#e5484d;flex:none;animation:p 1.6s infinite}
      @keyframes p{50%{opacity:.35}}
      .txt b{font-weight:600}
      .sub{color:#c9c9d6;font-size:11px}
      .warn{color:#ffcf6e;font-size:11px;cursor:pointer;text-decoration:underline dotted}
      button{font:inherit;font-size:11px;color:#fff;background:#5b5fc7;border:0;border-radius:6px;padding:4px 8px;cursor:pointer;flex:none}
      button.ghost{background:transparent;color:#c9c9d6;padding:2px 6px;font-size:14px;line-height:1}
      button:hover{filter:brightness(1.12)}
      .pill.collapsed{padding:5px 9px;cursor:pointer;gap:6px}
      .pill.collapsed .full{display:none}
      .pill:not(.collapsed) .mini{display:none}
    </style>
    <div class="pill" part="pill">
      <span class="dot"></span>
      <span class="mini"></span>
      <div class="txt full"><div class="line"></div><div class="sub"></div><div class="warn" hidden></div></div>
      <button class="save full" title="Save the attendance file now">Save now</button>
      <button class="ghost min full" title="Make this smaller">&#8211;</button>
    </div>`;
    const pill = pillRoot.querySelector('.pill');
    pillRoot.querySelector('.save').addEventListener('click', (e) => {
      e.stopPropagation();
      if (S) { send({ type: 'save-now', id: S.id, reason: 'badge' }); pillRoot.querySelector('.sub').textContent = 'Saving...'; }
    });
    pillRoot.querySelector('.min').addEventListener('click', (e) => { e.stopPropagation(); pillCollapsed = true; renderPill(); });
    pill.addEventListener('click', () => { if (pillCollapsed) { pillCollapsed = false; renderPill(); } });
    pillRoot.querySelector('.warn').addEventListener('click', (e) => {
      e.stopPropagation();
      if (e.currentTarget.dataset.action === 'settings') { send({ type: 'open-download-settings' }); return; }
      const b = findRosterButton();
      if (b) b.click();
    });
    (document.body || document.documentElement).appendChild(pillHost);
  }

  function renderPill() {
    if (!alive()) return;
    if (!S || !settings.showBadge || pillHiddenFor === S.id) { if (pillHost) pillHost.style.display = 'none'; return; }
    ensurePill();
    pillHost.style.display = '';
    const present = countPresent();
    const total = Object.keys(S.people).length;
    const pill = pillRoot.querySelector('.pill');
    pill.classList.toggle('collapsed', pillCollapsed);
    pillRoot.querySelector('.mini').textContent = `${present} in meeting`;
    pillRoot.querySelector('.line').innerHTML = '';
    const b = document.createElement('b');
    b.textContent = 'Attendance';
    pillRoot.querySelector('.line').append(b, ` · ${present} in meeting · ${total} recorded`);
    let sub = 'First save in a few seconds';
    if (lastSaveInfo && lastSaveInfo.lastSavedAt) {
      sub = `Saved ${fmtTime(lastSaveInfo.lastSavedAt)}`;
      if (lastSaveInfo.warning && !lastSaveInfo.askDialog) sub += ` · ${lastSaveInfo.warning}`;
    }
    pillRoot.querySelector('.sub').textContent = sub;
    const w = pillRoot.querySelector('.warn');
    const ask = !!(lastSaveInfo && lastSaveInfo.askDialog);
    if (ask) pillRoot.querySelector('.sub').textContent = 'Still recording · file updates paused';
    const text = ask ? 'Chrome asks where to save each file. Click to open the setting and turn it off.' : (S.warning || '');
    w.hidden = !text;
    w.textContent = text;
    w.dataset.action = ask ? 'settings' : 'people';
  }

  // ---------------- messages from the popup / background ----------------
  chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
    if (!alive() || !msg || typeof msg.type !== 'string') return undefined;
    const handle = async () => {
      switch (msg.type) {
        case 'ping':
          return { ok: true, inSession: !!S, id: S ? S.id : null };
        case 'start': {
          if (S) return { ok: true, id: S.id };
          const call = lastCall && Date.now() - lastCallAt < 10000 ? lastCall : null;
          const inCall = (call && call.available && classifyState(call.state) === 'connected') || !!findHangupButton() || !!findRosterPanel();
          if (!inCall) return { ok: false, error: 'not-in-meeting' };
          manualStops.delete(stopKey(call));
          await startSession(call, 'manual');
          return { ok: !!S, id: S ? S.id : null };
        }
        case 'stop': {
          if (!S || (msg.id && msg.id !== S.id)) return { ok: false, error: 'not-recording' };
          manualStops.add(stopKey(lastCall && lastCall.available ? lastCall : null));
          await endSession('stopped');
          renderPill();
          return { ok: true };
        }
        case 'update-session': {
          if (!S || S.id !== msg.id) return { ok: false };
          const p = msg.patch || {};
          if (typeof p.customTitle === 'string') S.customTitle = p.customTitle.slice(0, 120);
          if ('classListId' in p) S.classListId = p.classListId || null;
          markChanged();
          await writeSession();
          return { ok: true };
        }
        case 'diag': {
          const call = lastCall;
          return {
            ok: true,
            host: location.host,
            liveCallData: !!(call && call.available),
            via: call && call.via,
            callState: call && call.state,
            callParticipants: call && call.participants ? call.participants.length : null,
            lastCallMsgAgoSec: lastCallAt ? Math.round((Date.now() - lastCallAt) / 1000) : null,
            pageDiag: call && call.diag,
            peoplePanelFound: !!findRosterPanel(),
            leaveButtonFound: !!findHangupButton(),
            session: S ? { id: S.id, people: Object.keys(S.people).length, inMeeting: countPresent(), source: S.source, warning: S.warning } : null,
            directorySize: directory.size,
          };
        }
        default:
          return undefined;
      }
    };
    handle().then((r) => { if (r !== undefined) sendResponse(r); }, (e) => sendResponse({ ok: false, error: String(e && e.message || e) }));
    return ['ping', 'start', 'stop', 'update-session', 'diag'].includes(msg.type);
  });

  chrome.storage.onChanged.addListener((ch, area) => {
    if (area !== 'local' || !alive()) return;
    if (ch.settings) settings = { ...DEFAULTS, ...(ch.settings.newValue || {}) };
    if (S && ch['save:' + S.id]) lastSaveInfo = ch['save:' + S.id].newValue || null;
    renderPill();
  });

  // ---------------- start-up ----------------
  let timer = null;
  function shutdown() {
    clearInterval(timer);
    if (pillHost) { try { pillHost.remove(); } catch (e) { /* ignore */ } }
  }

  (async () => {
    try {
      const got = await chrome.storage.local.get(['settings', 'emailDirectory']);
      settings = { ...DEFAULTS, ...(got.settings || {}) };
      for (const [g, v] of Object.entries(got.emailDirectory || {})) {
        if (v && v.e) { directory.set(g, v); }
      }
    } catch (e) { /* ignore */ }
    toPage('poll');
    timer = setInterval(tick, TICK_MS);
    setTimeout(tick, 1200);
  })();

  window.addEventListener('pagehide', () => { if (S && alive()) { persistDirectory(true); writeSession(); } });
})();
