// Runs inside the Teams page itself (MAIN world). It only READS what the Teams
// web app already has in memory and passes it to content.js:
//   1. the live participant list of the active call (no need to keep the People panel open),
//   2. email addresses from profile data the page has already downloaded.
// It never sends anything over the network and never changes the meeting.
(() => {
  'use strict';
  if (window.__tarPageHook) return;
  window.__tarPageHook = 1;

  const TAG = '__TAR_v1';
  const ORIGIN = location.origin;
  const EMAIL_RE = /[A-Za-z0-9._%+'-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}/g;
  const BAD_DOMAIN = /(^|\.)(thread\.v2|thread\.skype|thread\.tacv2|unq\.gbl\.spaces|spaces\.skype\.com|notification\.skype)$/i;
  const GUID_RE = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i;

  const post = (type, payload) => {
    try { window.postMessage({ [TAG]: true, dir: 'from-page', type, payload }, ORIGIN); } catch (e) { /* ignore */ }
  };
  const safe = (fn) => { try { return fn(); } catch (e) { return undefined; } };
  const str = (v) => (typeof v === 'string' ? v : (typeof v === 'number' ? String(v) : ''));

  function goodEmail(e) {
    if (typeof e !== 'string') return '';
    const m = e.trim().match(/^[A-Za-z0-9._%+'-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}$/);
    if (!m) return '';
    const lower = m[0].toLowerCase();
    return BAD_DOMAIN.test(lower.split('@')[1]) ? '' : lower;
  }
  const guidOf = (s) => { const m = typeof s === 'string' ? s.match(GUID_RE) : null; return m ? m[0].toLowerCase() : ''; };

  // ---------- 1. Live participant list ----------
  function getActiveCall() {
    const mc = safe(() => (window.msteamscalling && typeof window.msteamscalling.deref === 'function' ? window.msteamscalling.deref() : null));
    const svc = mc && safe(() => mc.callingService);
    if (svc && typeof svc.getActiveCall === 'function') {
      const c = safe(() => svc.getActiveCall());
      if (c) return { call: c, via: 'callingService' };
    }
    const dbg = safe(() => window.callingDebug && window.callingDebug.observableCall);
    if (dbg) return { call: dbg, via: 'callingDebug' };
    return null;
  }

  function toArray(x) {
    if (!x) return [];
    if (Array.isArray(x)) return x;
    if (x instanceof Map) return Array.from(x.values());
    if (typeof x[Symbol.iterator] === 'function') { const a = safe(() => Array.from(x)); if (a) return a; }
    if (typeof x === 'object') return Object.values(x);
    return [];
  }

  const SKIP = new Set(['call', '_call', 'parent', 'owner', 'endpoints', 'endpointDetails', 'mediaStreams', 'videoStreams',
    'audioStreams', 'stream', 'streams', 'renderer', 'container', 'listeners', '_events', 'eventEmitter', 'store']);

  // Bounded search of a participant object for an email address.
  function emailsIn(root) {
    const found = [];
    const direct = ['email', 'mail', 'userPrincipalName', 'upn', 'emailAddress', 'smtpAddress'];
    for (const holder of [root, safe(() => root.details), safe(() => root.properties), safe(() => root.user), safe(() => root.identity)]) {
      if (!holder || typeof holder !== 'object') continue;
      for (const k of direct) {
        let v = safe(() => holder[k]);
        if (v && typeof v === 'object') v = safe(() => v.address);
        const e = goodEmail(v);
        if (e && !found.includes(e)) found.push(e);
      }
    }
    if (found.length) return found;
    const seen = new WeakSet();
    let budget = 300;
    const visit = (v, depth) => {
      if (budget-- <= 0 || found.length >= 3) return;
      if (typeof v === 'string') {
        if (v.length < 400 && v.includes('@')) for (const m of v.matchAll(EMAIL_RE)) { const e = goodEmail(m[0]); if (e && !found.includes(e)) found.push(e); }
        return;
      }
      if (!v || typeof v !== 'object' || depth > 3 || seen.has(v)) return;
      seen.add(v);
      if (typeof Node !== 'undefined' && v instanceof Node) return;
      if (v === window) return;
      const keys = safe(() => Object.keys(v)) || [];
      for (const k of keys.slice(0, 60)) {
        if (SKIP.has(k)) continue;
        const c = safe(() => v[k]);
        if (typeof c === 'function') continue;
        visit(c, depth + 1);
      }
    };
    visit(root, 0);
    return found;
  }

  const emailCache = new Map(); // participant id -> { emails, tries, at }
  function cachedEmails(id, p) {
    if (!id) return emailsIn(p);
    const c = emailCache.get(id);
    const now = Date.now();
    if (c && (c.emails.length || c.tries >= 5 || now - c.at < 60000)) return c.emails;
    const emails = emailsIn(p);
    emailCache.set(id, { emails, tries: (c ? c.tries : 0) + 1, at: now });
    return emails;
  }

  function readParticipant(p, isSelf) {
    if (!p || typeof p !== 'object') return null;
    const id = str(safe(() => p.id)) || str(safe(() => p.details && p.details.id)) || str(safe(() => p.mri));
    const name = str(safe(() => p.displayName)) || str(safe(() => p.details && p.details.displayName)) || str(safe(() => p.name));
    const role = safe(() => p.meetingRole) ?? safe(() => p.role) ?? safe(() => p.details && p.details.meetingRole);
    const state = safe(() => p.state);
    return {
      id,
      name,
      role: typeof role === 'string' || typeof role === 'number' ? String(role) : '',
      state: typeof state === 'number' || typeof state === 'string' ? state : null,
      lobby: state === 7 || (typeof state === 'string' && /lobby/i.test(state)),
      emails: cachedEmails(id, p),
      self: !!isSelf,
    };
  }

  function callTitle(c) {
    for (const f of [() => c.subject, () => c.meetingTitle, () => c.title, () => c.threadTopic, () => c.topic,
      () => c.meetingInfo && c.meetingInfo.subject, () => c.meetingDetails && c.meetingDetails.subject]) {
      const v = safe(f);
      if (typeof v === 'string' && v.trim()) return v.trim();
    }
    return '';
  }

  function snapshot() {
    const found = getActiveCall();
    if (!found) {
      return {
        available: false,
        diag: { msteamscalling: !!window.msteamscalling, callingDebug: !!window.callingDebug },
      };
    }
    const c = found.call;
    const remotes = toArray(safe(() => c.participants));
    const parts = [];
    for (const p of remotes.slice(0, 2000)) {
      const r = readParticipant(p, false);
      if (r && (r.id || r.name)) parts.push(r);
    }
    let self = null;
    const local = safe(() => c.localSignalingParticipant);
    if (local) self = readParticipant(local, true);
    const callerMri = str(safe(() => c.callerMri));
    if (self && !self.id) self.id = callerMri;
    if (!self && callerMri) self = { id: callerMri, name: '', role: '', state: null, lobby: false, emails: [], self: true };
    return {
      available: true,
      via: found.via,
      state: safe(() => c.state) ?? null,
      callId: str(safe(() => c._callId)) || str(safe(() => c.callId)),
      threadId: str(safe(() => c.threadId)),
      title: callTitle(c),
      self,
      participants: parts,
      at: Date.now(),
    };
  }

  function pollCall() {
    let snap;
    try { snap = snapshot(); } catch (e) { snap = { available: false, error: String(e && e.message) }; }
    post('call', snap);
  }
  setInterval(pollCall, 2000);

  // ---------- 2. Emails from profile data Teams has already loaded ----------
  function profileFrom(o) {
    if (!o || typeof o !== 'object' || Array.isArray(o)) return null;
    let email = '';
    for (const k of ['email', 'mail', 'userPrincipalName', 'upn', 'emailAddress', 'smtpAddress', 'sipAddress']) {
      let v = o[k];
      if (v && typeof v === 'object') v = v.address;
      if (typeof v === 'string' && k === 'sipAddress') v = v.replace(/^sip:/i, '');
      email = goodEmail(v);
      if (email) break;
    }
    if (!email) return null;
    let mri = '';
    let guid = '';
    for (const k of ['mri', 'id', 'objectId', 'userId', 'aadObjectId', 'oid', 'skypeId', 'userMri']) {
      const v = o[k];
      if (typeof v !== 'string') continue;
      if (!mri && /^\d+:/.test(v)) mri = v;
      if (!guid) guid = guidOf(v);
    }
    const name = typeof o.displayName === 'string' ? o.displayName : (typeof o.name === 'string' ? o.name : '');
    if (!guid && !name) return null;
    return { guid, mri, email, name };
  }

  function harvest(data) {
    const recs = [];
    const seen = new WeakSet();
    let budget = 20000;
    const visit = (v, depth) => {
      if (!v || typeof v !== 'object' || depth > 8 || budget-- <= 0 || seen.has(v)) return;
      seen.add(v);
      if (Array.isArray(v)) { for (const x of v) visit(x, depth + 1); return; }
      const r = profileFrom(v);
      if (r) recs.push(r);
      for (const k in v) {
        const c = v[k];
        if (c && typeof c === 'object') visit(c, depth + 1);
      }
    };
    visit(data, 0);
    if (recs.length) post('profiles', recs.slice(0, 3000));
  }

  const PROFILE_URL = /fetchShortProfile|shortprofile|\/users\b|\/user\b|profile|people|persona|roster|members|participants|directory|searchUsers|fetchFederated|\/me\b/i;

  const origFetch = window.fetch;
  if (typeof origFetch === 'function') {
    const wrapped = function fetch() {
      const p = origFetch.apply(this, arguments);
      try {
        p.then((res) => {
          try {
            if (!res || !PROFILE_URL.test(res.url || '')) return;
            const ct = (res.headers && res.headers.get('content-type')) || '';
            if (!/json/i.test(ct)) return;
            const len = Number((res.headers && res.headers.get('content-length')) || 0);
            if (len > 4e6) return;
            res.clone().json().then(harvest, () => {});
          } catch (e) { /* ignore */ }
        }, () => {});
      } catch (e) { /* ignore */ }
      return p;
    };
    try { window.fetch = wrapped; } catch (e) { /* ignore */ }
  }

  const XHR = window.XMLHttpRequest;
  if (XHR && XHR.prototype) {
    const open = XHR.prototype.open;
    const send = XHR.prototype.send;
    XHR.prototype.open = function (method, url) {
      try { this.__tarUrl = String(url || ''); } catch (e) { /* ignore */ }
      return open.apply(this, arguments);
    };
    XHR.prototype.send = function () {
      try {
        if (this.__tarUrl && PROFILE_URL.test(this.__tarUrl) && !this.__tarHooked) {
          this.__tarHooked = true;
          this.addEventListener('load', function () {
            try {
              let data = null;
              if (this.responseType === 'json') data = this.response;
              else if (this.responseType === '' || this.responseType === 'text') {
                const t = this.responseText;
                if (t && t.length < 4e6 && /^\s*[[{]/.test(t)) data = JSON.parse(t);
              }
              if (data) harvest(data);
            } catch (e) { /* ignore */ }
          });
        }
      } catch (e) { /* ignore */ }
      return send.apply(this, arguments);
    };
  }

  // People-panel rows: their React props often carry the person's profile.
  function fiberScan() {
    const rows = document.querySelectorAll('[role="treeitem"],[role="listitem"],[data-tid*="participant"],[data-tid*="roster"]');
    if (!rows.length) return;
    const recs = [];
    let n = 0;
    for (const el of rows) {
      if (++n > 400) break;
      const fk = Object.keys(el).find((k) => k.startsWith('__reactFiber$') || k.startsWith('__reactInternalInstance$'));
      if (!fk) continue;
      let f = el[fk];
      for (let lvl = 0; f && lvl < 10; lvl++, f = f.return) {
        const r = propsProfile(f.memoizedProps);
        if (r) { recs.push(r); break; }
      }
    }
    if (recs.length) post('profiles', recs);
  }
  function propsProfile(props) {
    if (!props || typeof props !== 'object') return null;
    let best = null;
    let budget = 80;
    const seen = new WeakSet();
    const visit = (o, d) => {
      if (best || budget-- <= 0 || !o || typeof o !== 'object' || d > 2 || seen.has(o)) return;
      seen.add(o);
      if (o.$$typeof || (typeof Node !== 'undefined' && o instanceof Node)) return;
      const r = profileFrom(o);
      if (r && r.guid) { best = r; return; }
      const keys = safe(() => Object.keys(o)) || [];
      for (const k of keys.slice(0, 40)) {
        if (k === 'children' || k === 'ref' || k.startsWith('_')) continue;
        const v = safe(() => o[k]);
        if (v && typeof v === 'object') visit(v, d + 1);
      }
    };
    visit(props, 0);
    return best;
  }
  setInterval(() => { try { fiberScan(); } catch (e) { /* ignore */ } }, 15000);

  // Requests from content.js
  window.addEventListener('message', (ev) => {
    if (ev.source !== window) return;
    const d = ev.data;
    if (!d || d[TAG] !== true || d.dir !== 'to-page') return;
    if (d.type === 'poll') pollCall();
    if (d.type === 'fiber-scan') { try { fiberScan(); } catch (e) { /* ignore */ } }
  });

  pollCall();
})();
