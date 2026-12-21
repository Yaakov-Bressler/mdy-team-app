/* AZG Editing Workshop in Word: the Editing Workshop's selection tools as a Word add-in (task pane), for Word for the web
   and the Word app (YB 20-21 Dec 2026: "is there any way to allow the hovering and other in text features on workshop work
   while its in editing?" -> split view first, then "TRY THE WORD ADDIN").

   On the site, Word for the web sits in a frame from Microsoft's own address, so the workshop page cannot see what the editor
   selects there. Inside Word, an add-in can: select words in the document and the pane offers the workshop's bar:
     Find          this document (nikkud and capitals ignored unless asked), click a hit to go to it
     Everywhere    every amud of the masechta, or its Finals (the site's search)
     Look up       English: the site's own English Workshop (house lists, dictionaries), mounted in the pane
     Check         a longer English passage: the English Workshop's Check (house rules, LanguageTool)
     Rendered      Hebrew: how the delivered amudim rendered the phrase (the Guide's phrase index)
     Ask Claude    the team's Claude relay, as in the workshop
     Chaim Levy    suggested edits to the paragraph, aimed at the words picked; Apply writes one into the document as a
                   tracked change (Track Changes is switched on for the edit and put back as it was). Hebrew is never changed.
     ⋯             Note, Feedback, Ask Chaim Levy (chat), Shtender, the Editing Workshop page
   Sign-in: the Team App's Entra app (MDY Team App), the person's own Aleh Zayis account: Office's nested app sign-in where
   Word offers it, otherwise a sign-in window (auth.html). SharePoint is read as the person, as the Team App does.
   Hosted with the Team App on GitHub Pages: /mdy-team-app/word/. Manifest: word/manifest.xml. */
(function () {
  'use strict';
  var VERSION = '1.2.0';
  var C = window.MDY_CONFIG || {};
  var SITE = String(C.siteUrl || 'https://alehzayisgemara.sharepoint.com').replace(/\/$/, '');
  var RELAY = String(C.askRelay || 'https://mdy-claude.yaakovbressler1.workers.dev/').replace(/\/$/, '') + '/workshop';
  var SP_SCOPES = [SITE + '/AllSites.Write'];
  var ID_SCOPES = ['User.Read', 'openid', 'profile'];
  var FB_LIST = '4f3a9e80-35fe-41de-ae23-5266e7fa5255';
  var FB_CATS = ['AI Improvement', 'General Feedback', 'Workflow Feedback', 'Website Design and Content', 'Graphics', 'Resources and Guide', 'Deadlines and Scheduling', 'Team App'];
  var LS = 'mdyWA';
  var TEST = window.MDY_WA_TEST || null;

  /* ---------- helpers ---------- */
  function $(s, r) { return (r || document).querySelector(s); }
  function $$(s, r) { return [].slice.call((r || document).querySelectorAll(s)); }
  function el(t, c, h) { var e = document.createElement(t); if (c) e.className = c; if (h != null) e.innerHTML = h; return e; }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function store() { try { return JSON.parse(localStorage.getItem(LS) || '{}'); } catch (e) { return {}; } }
  function save(k, v) { try { var s = store(); s[k] = v; localStorage.setItem(LS, JSON.stringify(s)); } catch (e) { } }
  var PREF_DEF = { follow: true, clComment: false, copyOpen: true, copyOffer: true };
  function pref(k) { var p = store().prefs || {}; return k in p ? p[k] : PREF_DEF[k]; }
  function setPref(k, v) { var p = store().prefs || {}; p[k] = v; save('prefs', p); }
  function shortT(t, n) { t = String(t || ''); return t.length > n ? t.slice(0, n - 1) + '…' : t; }
  function copy(text, btn) {
    function done() { if (btn) { var o = btn.textContent; btn.textContent = 'Copied'; setTimeout(function () { btn.textContent = o; }, 1200); } }
    function fb() { var ta = el('textarea'); ta.value = text; ta.style.cssText = 'position:fixed;opacity:0'; document.body.appendChild(ta); ta.select(); try { document.execCommand('copy'); } catch (e) { } ta.remove(); done(); }
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, fb); else fb();
  }
  var HEB = /[\u0590-\u05FF\uFB1D-\uFB4F]/;
  var MARKS_ALL = /[\u0591-\u05C7]/g;
  function isHeb(t) { return HEB.test(t) && !/[A-Za-z]{2}/.test(t); }
  function words(t) { return String(t).trim().split(/\s+/).filter(Boolean).length; }
  function hebOnly(s) { return (String(s).match(/[\u0590-\u05FF\uFB1D-\uFB4F]+/g) || []).join(' '); }
  function fold(s) { return String(s || '').toLowerCase().replace(/[’‘`]/g, "'").replace(/[“”]/g, '"').replace(MARKS_ALL, '').normalize('NFD').replace(/[\u0300-\u036f]/g, ''); }
  function foldMap(s) { var f = '', map = []; for (var i = 0; i < s.length; i++) { var c = s[i]; if (/[\u0591-\u05C7]/.test(c)) continue; var d = fold(c); for (var k = 0; k < d.length; k++) { f += d[k]; map.push(i); } } map.push(s.length); return { f: f, map: map }; }
  function hebSpan(t) { return esc(t).replace(/([\u0590-\u05FF\uFB1D-\uFB4F][\u0590-\u05FF\uFB1D-\uFB4F\s"'״׳.,:;־\-()\[\]]*[\u0590-\u05FF\uFB1D-\uFB4F])|([\u0590-\u05FF\uFB1D-\uFB4F])/g, '<bdi class="he" lang="he" dir="rtl">$&</bdi>'); }
  /* Word's text: paragraph marks to new lines, its control characters (footnote marks, fields, cell ends) out */
  function clean(t) { return String(t || '').replace(/\r\n?|\u000b/g, '\n').replace(/[\u0000-\u0008\u000c\u000e-\u001f\u0007]/g, '').replace(/[ \t]+\n/g, '\n').trim(); }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  var S = { pick: '', para: '', doc: null, tool: null, chat: [], wsMounted: false, last: 0 };
  var top, picked, acts, panel, statusEl;

  function status(msg, bad, ms) {
    if (!statusEl) return;
    statusEl.textContent = msg || ''; statusEl.className = 'wa-status' + (msg ? ' on' : '') + (bad ? ' bad' : '');
    clearTimeout(status.t); if (msg && ms !== 0) status.t = setTimeout(function () { status(''); }, ms || 4000);
  }

  /* ---------- the amud this document is (its name, as the site's Open Amud reads names) ---------- */
  var RE_DAF = /(?:^|[^0-9])(\d{1,3})([ab])(?=$|[^a-z]|part|ii?(?:[^a-z]|$))/i;
  function parseName(name) {
    var stem = String(name).replace(/\.[^.]+$/, ''), m = RE_DAF.exec(stem);
    if (!m) return null;
    var daf = parseInt(m[1], 10); if (daf < 2 || daf > 200) return null;
    var rest = stem.slice(m.index + m[0].length), part = null, p;
    if ((p = /^(\d)(?!\d)/.exec(rest))) part = +p[1];
    else if (/^ii(?![a-z])/i.test(rest)) part = 2;
    else if ((p = /part[ _]?(\d|ii?(?![a-z]))/i.exec(rest))) part = /^i+$/i.test(p[1]) ? p[1].length : +p[1];
    else if ((p = /^[ _]+(\d)(?=[ _]|$)/.exec(rest))) part = +p[1];
    else if ((p = /_p(\d)(?![a-z0-9])/i.exec(rest))) part = +p[1];
    else if (/from[ _]mishnah/i.test(rest)) part = 2;
    if (part !== null && (part < 1 || part > 3)) part = null;
    return { daf: daf, side: m[2].toLowerCase(), part: part };
  }
  function docInfo() {
    var url = '';
    try { url = (TEST && TEST.url) || Office.context.document.url || ''; } catch (e) { }
    var path = url, onSite = false;
    try { var U = new URL(url); onSite = U.hostname === SITE.replace(/^https:\/\//, ''); path = decodeURIComponent(U.pathname); } catch (e) { try { path = decodeURIComponent(url); } catch (e2) { } }
    var name = path.split(/[\/\\]/).pop() || '';
    var mas = '', m = /\/Shared Documents\/([^\/]+)\//i.exec(path);
    var all = C.masechtos || [];
    if (m) { var f = m[1].replace(/\s*\(.*\)\s*$/, ''); all.forEach(function (x) { if (x.toLowerCase() === f.toLowerCase()) mas = x; }); }
    if (!mas) {
      var pre = /^([A-Za-z]{3})/.exec(name), P = C.prefixes || {};
      if (pre) Object.keys(P).forEach(function (k) { if (P[k].toLowerCase() === pre[1].toLowerCase()) mas = k; });
    }
    var p = parseName(name);
    return { url: url, path: onSite ? path : '', name: name, mas: mas, p: p,
      amud: mas && p ? mas + ' ' + p.daf + p.side + (p.part ? ' (' + p.part + ')' : '') : '' };
  }

  /* ---------- sign-in: Office's nested app sign-in, else a sign-in window ---------- */
  var A = { mode: null, pca: null, tok: {}, name: '', user: '', busy: null };
  function loadTok() { try { var t = JSON.parse(sessionStorage.getItem('mdyWAtok') || '{}'); A.tok = t.tok || {}; A.name = t.name || ''; A.user = t.user || ''; } catch (e) { } }
  function keepTok() { try { sessionStorage.setItem('mdyWAtok', JSON.stringify({ tok: A.tok, name: A.name, user: A.user })); } catch (e) { } }
  async function authInit() {
    if (TEST) { A.mode = 'test'; return; }
    loadTok();
    try {
      if (Office.context.requirements.isSetSupported('NestedAppAuth', '1.1') && msal.createNestablePublicClientApplication) {
        /* where Word offers no nested sign-in, MSAL falls back to a popup: it returns to auth.html (registered), which stands aside */
        A.pca = await msal.createNestablePublicClientApplication({ auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenantId, redirectUri: new URL('auth.html', location.href).href } });
        A.mode = 'naa';
      }
    } catch (e) { A.pca = null; }
    if (!A.mode) A.mode = 'dialog';
  }
  function fresh(kind) { var t = A.tok[kind]; return t && t.v && t.exp > Date.now() + 120000 ? t.v : ''; }
  function took(r) {
    if (r.sp) A.tok.sp = r.sp;
    if (r.id) A.tok.id = r.id;
    if (r.name) A.name = r.name;
    if (r.user) A.user = r.user;
    keepTok(); drawWho();
  }
  function naaResult(kind, r) {
    var o = {};
    if (kind === 'sp') o.sp = { v: r.accessToken, exp: r.expiresOn ? +new Date(r.expiresOn) : Date.now() + 3000e3 };
    /* every answer carries the ID token too: keep it, so one sign-in (one popup) covers the relay as well */
    if (r.idToken) o.id = { v: r.idToken, exp: ((r.idTokenClaims && r.idTokenClaims.exp) || 0) * 1000 || Date.now() + 3000e3 };
    if (r.account) { o.name = r.account.name || ''; o.user = r.account.username || ''; }
    return o;
  }
  /* kind: 'sp' (SharePoint, as the person) or 'id' (who is asking, for the Claude relay) */
  async function token(kind, interactive, force) {
    if (TEST) return TEST.token(kind);
    if (!force) { var have = fresh(kind); if (have) return have; }
    if (A.mode === 'naa') {
      var req = { scopes: kind === 'sp' ? SP_SCOPES : ID_SCOPES, forceRefresh: !!force };
      try { took(naaResult(kind, await withTimeout(A.pca.acquireTokenSilent(req), 20000))); return fresh(kind); }
      catch (e) {
        if (!interactive) throw signInNeeded(e);
        try { took(naaResult(kind, await withTimeout(A.pca.acquireTokenPopup(req), 45000))); return fresh(kind); }
        catch (e2) {
          A.lastErr = (e2.errorCode ? e2.errorCode + ': ' : '') + (e2.message || e2);
          /* Office's sign-in hung or was refused: the next press of Sign in uses the sign-in window (auth.html) */
          if (e2.timeout) { A.mode = 'dialog'; throw new Error('Office’s sign-in did not answer. Press Sign in again to use a sign-in window.'); }
          /* this Word, or this tenant's app registration, does not take the nested sign-in: the sign-in window does it instead */
          if (/redirect|50011|nested|broker|not.?supported|unsupported|9002326|invalid_request/i.test((e2.errorCode || '') + ' ' + (e2.message || ''))) { A.mode = 'dialog'; return token(kind, true, force); }
          throw e2;
        }
      }
    }
    if (!interactive) throw signInNeeded();   /* the sign-in window opens only on a click (a browser blocks it otherwise) */
    took(await dialogSignIn());
    var v = fresh(kind); if (!v) throw new Error('The sign-in did not give the app what it needs.');
    return v;
  }
  function withTimeout(p, ms) { return Promise.race([p, new Promise(function (res, rej) { setTimeout(function () { var e = new Error('timeout'); e.timeout = true; rej(e); }, ms); })]); }
  function signInNeeded(e) { var x = new Error('Sign in first.'); x.signIn = true; x.cause = e; return x; }
  function dialogSignIn() {
    if (A.busy) return A.busy;
    A.busy = new Promise(function (res, rej) {
      var u = new URL('auth.html', location.href);
      if (A.user) u.searchParams.set('hint', A.user);
      Office.context.ui.displayDialogAsync(u.href, { height: 60, width: 32, promptBeforeOpen: false }, function (ar) {
        if (ar.status === Office.AsyncResultStatus.Failed) { rej(new Error('The sign-in window could not open (' + (ar.error && ar.error.message) + ').')); return; }
        var d = ar.value;
        d.addEventHandler(Office.EventType.DialogMessageReceived, function (a) {
          var m = null; try { m = JSON.parse(a.message); } catch (e) { }
          try { d.close(); } catch (e) { }
          if (m && m.ok) res(m); else rej(new Error((m && m.error) || 'The sign-in did not finish.'));
        });
        d.addEventHandler(Office.EventType.DialogEventReceived, function () { rej(new Error('The sign-in window was closed.')); });
      });
    });
    A.busy.then(function () { A.busy = null; }, function () { A.busy = null; });
    return A.busy;
  }
  async function signIn(btn) {
    if (btn) { btn.disabled = true; btn.textContent = 'Signing in…'; }
    try { await token('sp', true); spOk = true; await token('id', true); status('Signed in as ' + (A.name || A.user) + '.'); setTimeout(function () { barRefresh(); }, 500); return true; }
    catch (e) { A.lastErr = A.lastErr || ((e.errorCode ? e.errorCode + ': ' : '') + (e.message || e)); status(e.message || String(e), true, 12000); return false; }
    finally { drawWho(); if (btn) { btn.disabled = false; btn.textContent = 'Sign in'; } }
  }
  /* a tool that needs the site or Claude: signed in silently, or a card asking to sign in */
  async function need(kinds, box, again) {
    try { for (var i = 0; i < kinds.length; i++) await token(kinds[i], false); return true; }
    catch (e) {
      if (!e.signIn) { box.innerHTML = '<p class="mut">' + esc(e.message || e) + '</p>'; return false; }
      box.innerHTML = '<p>Sign in with your Aleh Zayis account to use this.</p><div class="row"><button class="btn pri" type="button">Sign in</button></div><p class="mut">The same account as the site and the Team App. The add-in only reads or changes what you already can on the site.</p>';
      $('button', box).addEventListener('click', function () { signIn(this).then(function (ok) { if (ok && again) again(); }); });
      return false;
    }
  }
  function drawWho() {
    var w = $('#waWho'); if (!w) return;
    if (fresh('sp') || fresh('id')) { w.textContent = A.name || A.user || 'Signed in'; w.title = A.user || ''; return; }
    w.innerHTML = '<button type="button">Sign in</button>';
    $('button', w).addEventListener('click', function () { signIn(this); });
  }

  /* ---------- SharePoint and the relay ---------- */
  async function sp(path, opt) {
    opt = opt || {};
    var t = await token('sp', false);
    var h = Object.assign({ Accept: 'application/json;odata=nometadata', Authorization: 'Bearer ' + t }, opt.headers || {});
    var r = await (window.__mdyOrigFetch || fetch)(SITE + path, { method: opt.method || 'GET', headers: h, body: opt.body, credentials: 'omit', mode: 'cors', cache: 'no-store' });
    if (!r.ok) { var e = new Error('The site answered ' + r.status); e.status = r.status; throw e; }
    if (opt.raw) return r;
    return r.status === 204 ? null : r.json();
  }
  function fileApi(p) { return "/_api/web/GetFileByServerRelativePath(decodedurl='" + encodeURIComponent(p).replace(/'/g, "''") + "')"; }
  async function relay(messages, mode) {
    var body = JSON.stringify({ mode: mode || 'ask', messages: messages, house: '' });
    for (var round = 0; round < 2; round++) {
      var t = await token('id', false, round > 0);
      var r = await (window.__mdyOrigFetch || fetch)(RELAY, { method: 'POST', headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + t }, body: body });
      if (r.status === 401 && round === 0) continue;
      var j = await r.json().catch(function () { return {}; });
      if (!r.ok || !j.text) throw new Error(j.error || ('Claude could not answer (' + r.status + ')'));
      return j.text;
    }
  }

  /* ---------- the document (Office.js) ---------- */
  function run(f) { return (TEST && TEST.Word || Word).run(f); }
  var canTrack = function () { try { return TEST ? true : Office.context.requirements.isSetSupported('WordApi', '1.4'); } catch (e) { return false; } };
  var canNotes = function () { try { return TEST ? !!TEST.notes : Office.context.requirements.isSetSupported('WordApi', '1.5'); } catch (e) { return false; } };
  async function readSelection() {
    return run(async function (ctx) {
      var s = ctx.document.getSelection(); s.load('text');
      var p = null;
      try { p = s.paragraphs.getFirst(); p.load('text'); } catch (e) { p = null; }
      await ctx.sync();
      return { text: clean(s.text), para: p ? clean(p.text) : '' };
    });
  }
  async function docPieces() {
    return run(async function (ctx) {
      var ps = ctx.document.body.paragraphs; ps.load('items/text');
      var fns = null;
      if (canNotes()) { try { fns = ctx.document.body.footnotes; fns.load('items/body/text'); } catch (e) { fns = null; } }
      try { await ctx.sync(); } catch (e) { if (!fns) throw e; fns = null; ps = ctx.document.body.paragraphs; ps.load('items/text'); await ctx.sync(); }
      var out = ps.items.map(function (p, i) { return { kind: 'Text', p: i, text: p.text || '' }; });
      if (fns) fns.items.forEach(function (f, i) { out.push({ kind: 'Side note', fn: i, text: (f.body && f.body.text) || '' }); });
      return out;
    });
  }
  /* Word's search: ^ starts a special code even without wildcards; at most 255 characters */
  function wq(s) { return String(s).slice(0, 250).replace(/\^/g, '^^'); }
  async function goTo(h) {
    return run(async function (ctx) {
      var host;
      if (h.fn != null) { var fns = ctx.document.body.footnotes; fns.load('items'); await ctx.sync(); host = fns.items[h.fn] && fns.items[h.fn].body; }
      else { var ps = ctx.document.body.paragraphs; ps.load('items'); await ctx.sync(); host = ps.items[h.p]; }
      if (!host) throw new Error('That place is gone: the document changed. Find again.');
      var rs = host.search(wq(h.exact), { matchCase: true }); rs.load('items'); await ctx.sync();
      var r = rs.items[h.occ] || rs.items[0];
      if (!r) throw new Error('Not found any more: the document changed. Find again.');
      r.select(); await ctx.sync();
    });
  }

  /* ---------- picked text ---------- */
  var selT = null;
  function onSelection() { clearTimeout(selT); selT = setTimeout(pickUp, 220); }
  /* force: read it even if it is the same (a shortcut from the document); a click into a paragraph (nothing picked)
     still sets the paragraph, for History and Sources */
  async function pickUp(force) {
    var s; try { s = await readSelection(); } catch (e) { return; }
    var t = s.text.replace(/\s+/g, ' ').trim();
    if (!t && s.para && s.para !== S.para) { S.para = s.para; if (pref('follow') && (S.tool === 'hist') && FOLLOW.hist) FOLLOW.hist(); return; }
    if (t.length < 1 || t.length > 2000 || (t === S.pick && force !== true)) return;
    S.pick = t; S.para = s.para; S.at = Date.now();
    drawPicked(); drawActs();
    if (force !== true && pref('follow') && S.tool && FOLLOW[S.tool]) FOLLOW[S.tool]();
  }
  function drawPicked() {
    if (!S.pick) {
      picked.innerHTML = '<div class="k"><span>Picked</span></div><div class="hint">Select words in the document (double-click a word, or drag over a phrase). The buttons below work on what you pick.</div>';
      return;
    }
    var he = isHeb(S.pick);
    picked.innerHTML = '<div class="k"><span>Picked · ' + words(S.pick) + ' word' + (words(S.pick) === 1 ? '' : 's') + '</span><button class="lnk" type="button" data-k="copy">Copy</button></div><div class="t' + (he ? ' he' : '') + '" dir="auto"></div>';
    $('.t', picked).textContent = S.pick;
    $('[data-k=copy]', picked).addEventListener('click', function () { copy(S.pick, this); });
  }
  function lookKind() { if (!S.pick) return ['look', 'Look up', 'Dictionaries and house lists (English Workshop)']; if (isHeb(S.pick)) return ['rend', 'Rendered', 'How the delivered amudim rendered it (Guide)']; return words(S.pick) <= 3 ? ['look', 'Look up', 'Dictionaries and house lists (English Workshop)'] : ['check', 'Check', 'Check this passage (English Workshop)']; }
  function drawActs() {
    var B = [['find', 'Find', 'Find it in this document'], ['all', 'Everywhere', 'Find it in every amud of the masechta'], ['guide', 'Guide', 'Search the Guide: renderings, spelling, definitions, rulings, style (Hebrew without nikkud)'],
      ['src', 'Sources', 'The Shtender’s sources on this line of the daf: Rashi, Tosafos, mefarshim, girsa'], ['hist', 'History', 'This paragraph in every file of the amud, stage by stage'], lookKind(),
      ['ai', 'Ask Claude', 'Ask Claude about it'], ['cl', 'Chaim Levy', 'Chaim Levy suggests edits to this paragraph; you choose what goes in, as tracked changes'], ['more', '⋯', 'More: the Shtender, comments, notes, feedback, help…']];
    var KEY = {}; KEYS.forEach(function (k) { KEY[k[1]] = k[0]; }); KEY.rend = KEY.check = KEY.look;
    acts.innerHTML = B.map(function (b) { return '<button type="button" data-x="' + b[0] + '" title="' + esc(b[2]) + (KEY[b[0]] ? ' (Ctrl+Alt+Shift+' + KEY[b[0]] + ')' : '') + '"' + (S.tool === b[0] ? ' class="on"' : '') + '>' + esc(b[1]) + '</button>'; }).join('');
    $$('button', acts).forEach(function (b) { b.addEventListener('click', function () { open(b.dataset.x); }); });
  }
  var TOOLS = {}, FOLLOW = {};
  function open(k, arg) {
    S.tool = k; drawActs();
    parkAll(k === 'look' || k === 'check' || k === 'ws' ? 'ws' : k);
    panel.innerHTML = '';
    panel.scrollTop = 0; try { window.scrollTo(0, 0); } catch (e) { }
    TOOLS[k](arg);
  }
  function card(title, extra) {
    var c = el('div', 'wa-card');
    c.innerHTML = '<h3>' + esc(title) + (extra || '') + '</h3><div class="b"></div>';
    panel.innerHTML = ''; panel.appendChild(c);
    return $('.b', c);
  }

  /* ---------- FIND (this document) ---------- */
  TOOLS.find = function () {
    var b = card('Find in this document');
    b.innerHTML = '<div class="row"><input type="search" placeholder="Word or phrase, English or Hebrew…"><button class="btn pri" type="button" data-k="go">Find</button></div>' +
      '<label class="mut"><input type="checkbox" data-k="exact"> Nikkud and capitals must match</label><div class="res" style="margin-top:6px"></div>';
    var inp = $('input[type=search]', b);
    inp.value = S.pick || '';
    function go() { findRun(b, inp.value.trim()); }
    inp.addEventListener('keydown', function (e) { if (e.key === 'Enter') go(); });
    $('[data-k=go]', b).addEventListener('click', go);
    $('[data-k=exact]', b).addEventListener('change', go);
    FOLLOW.find = function () { inp.value = S.pick; go(); };
    if (inp.value) go(); else inp.focus();
  };
  async function findRun(b, q) {
    var res = $('.res', b); if (!q) { res.innerHTML = ''; return; }
    var exact = $('[data-k=exact]', b).checked;
    res.innerHTML = '<p class="mut"><span class="spin"></span> Reading the document…</p>';
    var P; try { P = await docPieces(); } catch (e) { res.innerHTML = '<p class="mut">Word did not give the text (' + esc(e.message || e) + ').</p>'; return; }
    var list = [], fq = exact ? q : fold(q);
    P.forEach(function (pc) {
      var hay = exact ? { f: pc.text, map: null } : foldMap(pc.text), i = -1, n = 0;
      while ((i = hay.f.indexOf(fq, i + 1)) > -1 && n++ < 60) {
        var s = hay.map ? hay.map[i] : i, e = hay.map ? hay.map[i + fq.length - 1] + 1 : i + fq.length;
        while (e < pc.text.length && /[\u0591-\u05C7]/.test(pc.text[e])) e++;
        var exactT = pc.text.slice(s, e), cut = exactT.slice(0, 250), occ = 0, j = -1;
        while ((j = pc.text.indexOf(cut, j + 1)) > -1 && j < s) { occ++; j += cut.length - 1; }
        list.push({ pc: pc, s: s, e: e, exact: cut, occ: occ, p: pc.p, fn: pc.fn });
      }
    });
    if (!list.length) { res.innerHTML = '<p class="mut">Not in this document' + (exact ? ' with that nikkud and capitals' : '') + '.</p>'; return; }
    res.innerHTML = '<p class="mut">' + list.length + ' in this document' + (exact ? '' : ' (nikkud and capitals ignored)') + '. Click one to go to it.</p>' +
      list.slice(0, 300).map(function (h, i) {
        var t = h.pc.text, a = Math.max(0, h.s - 60), z = Math.min(t.length, h.e + 60);
        return '<div class="hit click" data-i="' + i + '"><div class="meta"><span>' + esc(h.pc.kind + (h.fn != null ? ' ' + (h.fn + 1) : ' · paragraph ' + (h.p + 1))) + '</span></div><div class="txt" dir="auto">' + (a ? '…' : '') + hebSpan(t.slice(a, h.s)) + '<mark>' + hebSpan(t.slice(h.s, h.e)) + '</mark>' + hebSpan(t.slice(h.e, z)) + (z < t.length ? '…' : '') + '</div></div>';
      }).join('');
    $$('.hit', res).forEach(function (d) { d.addEventListener('click', function () { goTo(list[+d.dataset.i]).then(null, function (e) { status(e.message || String(e), true); }); }); });
  }

  /* ---------- EVERYWHERE (the masechta, through the site's search) ---------- */
  TOOLS.all = function () {
    var b = card('Find in every amud');
    b.innerHTML = '<div class="row"><input type="search" placeholder="Word or phrase…"><button class="btn pri" type="button" data-k="go">Search</button></div>' +
      '<div class="tabs"><button type="button" data-s="mas" class="on">Every amud</button><button type="button" data-s="final">Finals</button></div><div class="res"></div>';
    var inp = $('input', b), scope = 'mas';
    inp.value = S.pick || '';
    function go() { allRun(b, inp.value.trim(), scope); }
    inp.addEventListener('keydown', function (e) { if (e.key === 'Enter') go(); });
    $('[data-k=go]', b).addEventListener('click', go);
    $$('.tabs button', b).forEach(function (t) { t.addEventListener('click', function () { scope = t.dataset.s; $$('.tabs button', b).forEach(function (x) { x.classList.toggle('on', x === t); }); go(); }); });
    FOLLOW.all = function () { inp.value = S.pick; go(); };
    if (inp.value) go(); else inp.focus();
  };
  var masFolders = null;
  async function masFolder(mas) {
    if (!masFolders) masFolders = (await sp("/_api/web/GetFolderByServerRelativeUrl('Shared Documents')/Folders?$select=Name,ServerRelativeUrl")).value || [];
    return masFolders.filter(function (x) { return x.Name.replace(/\s*\(.*\)\s*$/, '').toLowerCase() === mas.toLowerCase(); })[0] || null;
  }
  async function allRun(b, q, scope) {
    var res = $('.res', b); if (!q) { res.innerHTML = ''; return; }
    if (!(await need(['sp'], res, function () { allRun(b, q, scope); }))) return;
    var D = S.doc || {};
    if (!D.mas) { res.innerHTML = '<p class="mut">This document’s name does not say which masechta it is (e.g. BER17a…), so there is nothing to search across.</p>'; return; }
    res.innerHTML = '<p class="mut"><span class="spin"></span> Searching ' + esc(D.mas) + '…</p>';
    try {
      var F = await masFolder(D.mas); if (!F) throw new Error('There is no folder for ' + D.mas + ' in the library.');
      var path = SITE + F.ServerRelativeUrl + (scope === 'final' ? '/Final' : '');
      var kql = '"' + q.replace(/"/g, '') + '" path:"' + path + '" filetype:docx';
      var d = await sp("/_api/search/query?querytext='" + encodeURIComponent(kql).replace(/'/g, "''") + "'&selectproperties='Title,Path,HitHighlightedSummary,LastModifiedTime,FileName'&rowlimit=60&trimduplicates=false&enablequeryrules=false");
      var rows = (((d.PrimaryQueryResult || {}).RelevantResults || {}).Table || {}).Rows || [];
      var list = rows.map(function (r) { var o = {}; (r.Cells || []).forEach(function (c) { o[c.Key] = c.Value; }); return o; });
      if (!list.length) { res.innerHTML = '<p class="mut">Nothing found in ' + esc(scope === 'final' ? 'the Finals' : D.mas) + '. The site’s search matches whole words and is a few minutes behind the saves; for Hebrew, try it without nikkud, or as it is pointed in the file.</p>'; return; }
      var desk = !/online/i.test(platform());
      res.innerHTML = '<p class="mut">' + list.length + ' file' + (list.length === 1 ? '' : 's') + ' (the site’s search, a few minutes behind the saves).</p>' + list.map(function (o, i) {
        var sum = esc(o.HitHighlightedSummary || '').replace(/&lt;c0&gt;/g, '<mark>').replace(/&lt;\/c0&gt;/g, '</mark>').replace(/&lt;ddd\/&gt;/g, '…');
        var rel = ''; try { rel = decodeURIComponent(new URL(o.Path).pathname).replace(F.ServerRelativeUrl + '/', '').replace(/\/[^\/]*$/, ''); } catch (e) { }
        return '<div class="hit"><div class="meta"><b>' + esc(o.FileName || o.Title) + '</b><span>' + esc(rel) + '</span><span>' + esc(fmtTime(o.LastModifiedTime)) + '</span></div><div class="txt" dir="auto">' + sum + '</div>' +
          '<div class="acts"><a class="btn" target="_blank" rel="noopener" href="' + esc(o.Path + '?web=1') + '">Open in the browser</a>' + (desk ? '<a class="btn" href="' + esc('ms-word:ofv|u|' + o.Path) + '">Open in Word (read)</a>' : '') + '</div></div>';
      }).join('');
    } catch (e) { res.innerHTML = '<p class="mut">The search did not answer (' + esc(e.message || e) + ').</p>'; }
  }
  function fmtTime(s) { var d = new Date(s); if (isNaN(d)) return ''; return d.toLocaleDateString([], { day: 'numeric', month: 'short' }) + ' ' + d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }); }
  function platform() { try { return String(Office.context.diagnostics.platform || ''); } catch (e) { return ''; } }

  /* ---------- LOOK UP / CHECK: the site's own English Workshop, mounted here ---------- */
  var wsBox = null;
  async function wsShow(hash, after) {
    var b = card('English Workshop', '<a class="x lnk" target="_blank" rel="noopener" href="' + esc(SITE + '/SitePages/English-Workshop.aspx') + '">Open on the site ↗</a>');
    if (!(await need(['sp', 'id'], b, function () { open(S.tool); }))) return;
    if (!wsBox) { wsBox = BOX.ws = el('div', 'wa-ws'); wsBox.innerHTML = '<p class="mut" style="padding:10px"><span class="spin"></span> Opening the English Workshop…</p>'; }
    b.parentNode.replaceChild(wsBox, b);
    /* Office.js switches off history.replaceState/pushState in the pane (they are null there): set the hash itself */
    if (location.hash !== hash) location.hash = hash;
    if (!S.wsMounted) {
      try {
        siteSetup();
        var host = el('div'); wsBox.innerHTML = ''; wsBox.appendChild(host);
        await MDYSitePages.show('workshop', host, {});
        S.wsMounted = true;
      } catch (e) { wsBox.innerHTML = '<p class="mut" style="padding:10px">The English Workshop did not open (' + esc(e.message || e) + ').</p>'; return; }
    }
    if (after) after();
  }
  TOOLS.look = function () {
    var q = S.pick && !isHeb(S.pick) ? S.pick.replace(/^[^\w’']+|[^\w’']+$/g, '') : '';
    wsShow('#/workshop/' + (q ? 'look/' + encodeURIComponent(q) : 'look'));
    FOLLOW.look = function () { if (isHeb(S.pick)) return; if (words(S.pick) > 3) open('check'); else TOOLS.look(); };
  };
  TOOLS.check = function () {
    var t = S.pick;
    wsShow('#/workshop/check', function () {
      var n = 0;
      (function fill() {
        var ta = document.getElementById('mwCK');
        if (!ta || !ta.offsetParent) { if (n++ < 40) setTimeout(fill, 250); return; }
        if (t) { ta.value = t; ta.dispatchEvent(new Event('input', { bubbles: true })); }
      })();
    });
    FOLLOW.check = function () { if (isHeb(S.pick)) return; if (words(S.pick) <= 3) open('look'); else TOOLS.check(); };
  };
  TOOLS.ws = function (hash) { wsShow(hash || '#/workshop/look'); };

  /* ---------- RENDERED: how the delivered amudim rendered a Hebrew phrase (the Guide's index) ---------- */
  var CORP = { idx: null, sets: {} };
  function idb() {
    if (idb.p) return idb.p;
    idb.p = new Promise(function (res) { try { var r = indexedDB.open('mdy-word', 1); r.onupgradeneeded = function () { r.result.createObjectStore('files'); }; r.onsuccess = function () { res(r.result); }; r.onerror = function () { res(null); }; } catch (e) { res(null); } });
    return idb.p;
  }
  async function idbGet(k) { var db = await idb(); if (!db) return null; return new Promise(function (res) { try { var q = db.transaction('files').objectStore('files').get(k); q.onsuccess = function () { res(q.result || null); }; q.onerror = function () { res(null); }; } catch (e) { res(null); } }); }
  async function idbPut(k, v) { var db = await idb(); if (!db) return; try { db.transaction('files', 'readwrite').objectStore('files').put(v, k); } catch (e) { } }
  async function assetJson(name, onStatus) {
    var p = '/SiteAssets/MDYLookup/' + name;
    var meta = await sp(fileApi(p) + '?$select=TimeLastModified,Length');
    var tag = meta.TimeLastModified + '|' + meta.Length, hit = await idbGet(name);
    if (hit && hit.tag === tag) return hit.data;
    if (onStatus) onStatus('Downloading ' + name.replace(/\.json$/, '') + ' (' + (meta.Length / 1048576).toFixed(1) + ' MB, once)…');
    var data = await (await sp(fileApi(p) + '/$value', { raw: true })).json();
    idbPut(name, { tag: tag, data: data });
    return data;
  }
  async function corpus(onStatus) {
    if (!CORP.idx) CORP.idx = await assetJson('corpus-index.json');
    var out = [];
    for (var i = 0; i < CORP.idx.masechtos.length; i++) {
      var e = CORP.idx.masechtos[i];
      if (!CORP.sets[e.name]) {
        var raw = await assetJson(e.file, onStatus);
        CORP.sets[e.name] = raw.map(function (r, k) { return { m: e.name, i: k, daf: r[0], heb: r[1] || '', eng: r[2] || '', rich: Array.isArray(r[3]) ? r[3] : null, part: r[4] || 1 }; });
      }
      out.push(CORP.sets[e.name]);
    }
    return out;
  }
  function heTok(s) { return String(s || '').normalize('NFKD').replace(/[\u0591-\u05C7]/g, '').replace(/[^\u05d0-\u05ea\s]/g, ' ').split(/\s+/).filter(Boolean); }
  function enKey(s) { return fold(s).replace(/\s+/g, ' ').trim().replace(/^[\s.,;:!?"'()\[\]\u2014\u2013-]+|[\s.,;:!?"'()\[\]\u2014\u2013-]+$/g, ''); }
  function seqAt(t, s, q) { for (var k = 0; k < q.length; k++) if (t[s + k] !== q[k]) return false; return true; }
  /* the Guide's phrase search (Team App phraseSearch, Hebrew, whole words): a phrase may run on into the next line or two */
  function phraseSearch(sets, q) {
    var qt = heTok(q), n = qt.length, groups = {}, list = [], total = 0, CAP = 6000;
    if (!HEB.test(q)) return engPhrase(sets, q);
    if (!n) return { groups: [], total: 0 };
    function add(rows, i, span, exact) {
      if (total >= CAP) return; total++;
      var parts = rows.slice(i, i + span), eng = parts.map(function (r) { return r.eng; }).join(' '), key = enKey(eng), gr = groups[key];
      if (!gr) { gr = groups[key] = { eng: eng, rich: parts.every(function (r) { return r.rich; }) ? [].concat.apply([], parts.map(function (r, k) { return k ? [[' ', false]].concat(r.rich) : r.rich; })) : null, heb: parts.map(function (r) { return r.heb; }).join(' '), hits: [], exact: false }; list.push(gr); }
      if (exact) gr.exact = true;
      gr.hits.push({ m: rows[i].m, daf: rows[i].daf, part: rows[i].part });
    }
    sets.forEach(function (rows) {
      for (var i = 0; i < rows.length && total < CAP; i++) {
        var r = rows[i]; if (!r.tok) r.tok = heTok(r.heb);
        var found = false;
        for (var st = 0; st <= r.tok.length - n; st++) if (seqAt(r.tok, st, qt)) { found = true; break; }
        if (found) { add(rows, i, 1, n === r.tok.length); continue; }
        if (n < 2 || !r.tok.length) continue;
        var joined = r.tok.slice(), span = 1;
        for (var j = i + 1; j < rows.length && span < 5; j++) {
          var nr = rows[j]; if (nr.daf !== r.daf || nr.part !== r.part) break;
          if (!nr.tok) nr.tok = heTok(nr.heb);
          joined = joined.concat(nr.tok); span++;
          var hit = false;
          for (var s2 = Math.max(0, r.tok.length - n + 1); s2 < r.tok.length; s2++) if (seqAt(joined, s2, qt)) { hit = true; break; }
          if (hit) { add(rows, i, span, false); break; }
          if (joined.length >= r.tok.length - 1 + n) break;
        }
      }
    });
    list.sort(function (a, b) { return (b.exact - a.exact) || (b.hits.length - a.hits.length); });
    return { groups: list, total: total };
  }
  /* English: the delivered amudim whose English has the words (a phrase may run on into the next line) */
  function engPhrase(sets, q) {
    var nq = enKey(q), groups = {}, list = [], total = 0;
    if (nq.length < 2) return { groups: [], total: 0 };
    var multi = nq.indexOf(' ') > -1;
    function add(rows, i, span, exact) {
      total++;
      var parts = rows.slice(i, i + span), eng = parts.map(function (r) { return r.eng; }).join(' '), key = enKey(eng), gr = groups[key];
      if (!gr) { gr = groups[key] = { eng: eng, rich: parts.every(function (r) { return r.rich; }) ? [].concat.apply([], parts.map(function (r, k) { return k ? [[' ', false]].concat(r.rich) : r.rich; })) : null, heb: parts.map(function (r) { return r.heb; }).join(' '), hits: [], exact: false }; list.push(gr); }
      if (exact) gr.exact = true;
      gr.hits.push({ m: rows[i].m, daf: rows[i].daf, part: rows[i].part });
    }
    sets.forEach(function (rows) {
      for (var i = 0; i < rows.length && total < 6000; i++) {
        var r = rows[i]; if (r.ne == null) r.ne = enKey(r.eng);
        if (r.ne.indexOf(nq) > -1) { add(rows, i, 1, r.ne === nq); continue; }
        if (!multi) continue;
        var nr = rows[i + 1]; if (!nr || nr.daf !== r.daf || nr.part !== r.part) continue;
        if (nr.ne == null) nr.ne = enKey(nr.eng);
        var both = r.ne + ' ' + nr.ne, at = both.indexOf(nq);
        if (at > -1 && at < r.ne.length) add(rows, i, 2, false);
      }
    });
    list.sort(function (a, b) { return (b.exact - a.exact) || (b.hits.length - a.hits.length); });
    return { groups: list, total: total };
  }
  TOOLS.rend = function () {
    var b = card('How we rendered it', '<a class="x lnk" target="_blank" rel="noopener" href="' + esc(SITE + '/SitePages/Guide.aspx' + (S.pick ? '?rendered=' + encodeURIComponent(S.pick) : '')) + '">Guide ↗</a>');
    b.innerHTML = '<div class="row"><input type="search" dir="rtl" class="he" placeholder="Hebrew phrase…"><button class="btn pri" type="button" data-k="go">Show</button></div><div class="res"></div>';
    var inp = $('input', b);
    inp.value = S.pick && HEB.test(S.pick) ? hebOnly(S.pick) : '';
    function go() { rendRun(b, inp.value.trim()); }
    inp.addEventListener('keydown', function (e) { if (e.key === 'Enter') go(); });
    $('[data-k=go]', b).addEventListener('click', go);
    FOLLOW.rend = function () { if (!isHeb(S.pick)) return; inp.value = hebOnly(S.pick); go(); };
    if (inp.value) go(); else inp.focus();
  };
  async function rendRun(b, q) {
    var res = $('.res', b); if (!q) { res.innerHTML = ''; return; }
    if (!(await need(['sp'], res, function () { rendRun(b, q); }))) return;
    res.innerHTML = '<p class="mut"><span class="spin"></span> Reading the delivered amudim…</p>';
    try {
      var sets = await corpus(function (m) { res.innerHTML = '<p class="mut"><span class="spin"></span> ' + esc(m) + '</p>'; });
      var r = phraseSearch(sets, q);
      if (!r.groups.length) { res.innerHTML = '<p class="mut">Not found in the delivered amudim (' + esc(CORP.idx.masechtos.map(function (x) { return x.name; }).join(', ')) + '). Try fewer words.</p>'; return; }
      res.innerHTML = '<p class="mut">' + r.total + ' time' + (r.total === 1 ? '' : 's') + ', ' + r.groups.length + ' rendering' + (r.groups.length === 1 ? '' : 's') + ', most used first.</p>' + r.groups.slice(0, 60).map(function (g, i) {
        var eng = g.rich ? g.rich.map(function (s) { return s[1] ? '<em>' + esc(s[0]) + '</em>' : esc(s[0]); }).join('') : esc(g.eng);
        var where = g.hits.slice(0, 6).map(function (h) { return h.m + ' ' + h.daf; }).join(' · ') + (g.hits.length > 6 ? ' · +' + (g.hits.length - 6) : '');
        return '<div class="hit"><div class="meta"><span class="tag' + (g.exact ? ' ok' : '') + '">×' + g.hits.length + '</span><span>' + esc(where) + '</span></div><div class="txt he" dir="rtl" lang="he">' + esc(shortT(g.heb, 160)) + '</div><div class="txt">' + eng + '</div>' +
          '<div class="acts"><button class="btn" type="button" data-c="' + i + '">Copy the English</button></div></div>';
      }).join('');
      $$('[data-c]', res).forEach(function (x) { x.addEventListener('click', function () { copy(r.groups[+x.dataset.c].eng, x); }); });
    } catch (e) { res.innerHTML = '<p class="mut">The Guide’s index did not load (' + esc(e.message || e) + ').</p>'; }
  }

  /* ---------- ASK CLAUDE ---------- */
  TOOLS.ai = function () {
    var b = card('Ask Claude', '<button class="x lnk" type="button" data-k="new">New chat</button>');
    b.innerHTML = '<div class="chat"></div><textarea rows="4" placeholder="Ask about the words you picked, a sentence, a comment… (Ctrl+Enter sends)"></textarea>' +
      '<div class="row"><button class="btn pri" type="button" data-k="send">Ask</button><button class="btn" type="button" data-k="para">Add the paragraph</button><button class="btn" type="button" data-k="edit">Suggest edits to it</button></div>' +
      '<p class="mut">Claude answers through the team’s relay with the house lists. It sees only what you send, and it never changes the document.</p>';
    var ta = $('textarea', b), log = $('.chat', b);
    if (S.pick && ta.value.indexOf(S.pick) < 0) ta.value = '“' + S.pick + '”\n\n';
    function draw() {
      log.innerHTML = S.chat.map(function (m) { return '<div class="msg ' + (m.role === 'user' ? 'u' : 'c') + '" dir="auto">' + gLinks(m.role === 'user' ? hebSpan(m.content) : mdLite(hebSpan(m.content))) + '</div>'; }).join('');
      $$('[data-g]', log).forEach(function (a) { a.addEventListener('click', function () { open('ws', '#/workshop/g-' + a.dataset.g); }); });
    }
    async function send(text) {
      text = String(text || '').trim(); if (!text) return;
      if (!(await need(['id'], log, function () { send(text); }))) return;
      S.chat.push({ role: 'user', content: (S.chat.length ? '' : '[' + (S.doc && S.doc.amud || 'Aleh Zayis Gemara') + (S.doc && S.doc.name ? ', ' + S.doc.name : '') + '] ') + text });
      S.chat = S.chat.slice(-14); draw(); ta.value = '';
      var wait = el('div', 'msg c', '<span class="spin"></span> Thinking…'); log.appendChild(wait);
      try { var a = await relay(S.chat, 'ask'); S.chat.push({ role: 'assistant', content: a }); draw(); }
      catch (e) { S.chat.pop(); draw(); ta.value = text; log.appendChild(el('div', 'msg c', '<span style="color:var(--bad)">' + esc(e.message || e) + '</span>')); }
    }
    $('[data-k=send]', b).addEventListener('click', function () { send(ta.value); });
    ta.addEventListener('keydown', function (e) { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) send(ta.value); });
    $('[data-k=para]', b).addEventListener('click', function () { if (S.para) ta.value += (ta.value ? '\n\n' : '') + S.para; else status('Pick words in a paragraph first.'); });
    $('[data-k=edit]', b).addEventListener('click', function () { var t = S.para || ta.value.trim(); if (t) send('Suggest edits to this passage from ' + (S.doc && S.doc.amud || 'the amud') + ', by the house rules. Keep the Hebrew exactly as it is.\n\n' + t); });
    $('[data-k=new]', b.parentNode).addEventListener('click', function () { S.chat = []; draw(); });
    draw(); ta.focus();
  };
  /* Claude's light Markdown (already escaped): **bold**, *italics*, "- " bullets */
  function mdLite(h) {
    return h.replace(/\*\*([^*\n]+?)\*\*/g, '<b>$1</b>').replace(/(^|[\s(])\*([^*\s][^*\n]*?)\*(?=[\s.,;:!?)]|$)/gm, '$1<i>$2</i>')
      .replace(/^[ \t]*[-•][ \t]+/gm, '• ').replace(/^#{1,4}[ \t]+(.*)$/gm, '<b>$1</b>');
  }
  /* [g:id] in an answer: the grammar card in the English Workshop */
  function gLinks(h) { return h.replace(/\[g:([a-z0-9\-]+)\]/gi, '<button type="button" class="lnk" data-g="$1">grammar card</button>'); }

  /* ---------- CHAIM LEVY: suggested edits, applied as tracked changes ---------- */
  TOOLS.cl = function () {
    var b = card('Chaim Levy · suggested edits');
    if (!S.para) { b.innerHTML = '<p>Select a few words in a paragraph (or click into it and double-click a word), then press <b>Chaim Levy</b>: he suggests edits to that paragraph, aimed at what you picked.</p><p class="mut"><b>Apply</b> writes an edit into the document as a tracked change, which you accept or reject as usual. The Hebrew is never changed.</p>'; return; }
    clRun(b, S.para, S.pick);
  };
  async function clRun(b, para, focus) {
    focus = focus && para.replace(/\s+/g, ' ').indexOf(focus.replace(/\s+/g, ' ').trim()) > -1 ? focus.trim() : '';
    if (!(await need(['id'], b, function () { clRun(b, para, focus); }))) return;
    b.innerHTML = '<p class="mut"><span class="spin"></span> Chaim Levy is reading the paragraph…</p>';
    var prompt = 'You are Chaim Levy, the Aleh Zayis Gemara editor. Suggest edits to this paragraph from ' + (S.doc && S.doc.amud || 'an amud') + ' by the house rules (English only; never change any Hebrew). ' +
      (focus && focus !== para ? 'The editor selected these words; look at them first and at what is near them: "' + focus + '". ' : '') +
      'Answer ONLY with JSON: {"edits":[{"find":"exact text from the paragraph, unique, at most 12 words","replace":"the new text","why":"short reason"}]} and at most 8 edits; {"edits":[]} if it is fine.\n\nPARAGRAPH:\n' + para;
    var txt;
    try { txt = await relay([{ role: 'user', content: prompt }], 'ask'); }
    catch (e) { b.innerHTML = '<p style="color:var(--bad)">Chaim Levy could not answer (' + esc(e.message || e) + ').</p>'; return; }
    var m = /\{[\s\S]*\}/.exec(txt), E = [];
    try { E = (JSON.parse(m ? m[0] : '{}').edits || []).filter(function (e) { return e && e.find && para.indexOf(e.find) > -1 && para.indexOf(e.find) === para.lastIndexOf(e.find) && e.find !== e.replace && !HEB.test(e.find + (e.replace || '')); }); } catch (e) { }
    if (!E.length) { b.innerHTML = '<p>Chaim Levy has nothing to change in this paragraph.</p>'; return; }
    var ok = canTrack();
    b.innerHTML = '<p class="mut" style="margin-top:0">' + (ok ? '<b>Apply</b> writes the edit into the document as a tracked change' + (pref('clComment') ? ', with his reason as a comment' : '') + '. Accept or reject it in Word as usual.' : 'This version of Word cannot write tracked changes from an add-in: copy the new text instead.') + '</p>' +
      E.map(function (e, i) { return '<div class="hit" data-i="' + i + '"><div dir="auto"><del>' + hebSpan(e.find) + '</del> → <ins>' + hebSpan(e.replace || '') + '</ins></div><div class="mut">' + esc(String(e.why || '').replace(/\s*\[g:[^\]]*\]/g, '')) + '</div>' +
        '<div class="acts"><button class="btn pri" type="button" data-k="ap"' + (ok ? '' : ' disabled') + '>Apply</button><button class="btn" type="button" data-k="go">Show</button><button class="btn" type="button" data-k="cp">Copy the new text</button></div></div>'; }).join('') +
      (E.length > 1 && ok ? '<div class="row"><button class="btn" type="button" data-k="all">Apply all</button></div>' : '');
    function one(h, e) {
      var ap = $('[data-k=ap]', h);
      if (ap.disabled) return Promise.resolve();
      ap.disabled = true; ap.textContent = 'Applying…';
      return applyEdit(e, para).then(function () { ap.textContent = 'Applied'; h.style.opacity = .6; }, function (er) { ap.textContent = 'Not applied'; h.appendChild(el('div', 'mut', esc(er.message || er))); });
    }
    $$('.hit', b).forEach(function (h) {
      var e = E[+h.dataset.i];
      $('[data-k=cp]', h).addEventListener('click', function () { copy(e.replace || '', this); });
      $('[data-k=go]', h).addEventListener('click', function () { findIn(para, e.find, true).then(null, function (er) { status(er.message || String(er), true); }); });
      $('[data-k=ap]', h).addEventListener('click', function () { one(h, e); });
    });
    var all = $('[data-k=all]', b);
    if (all) all.addEventListener('click', async function () { all.disabled = true; var hs = $$('.hit', b); for (var i = 0; i < hs.length; i++) await one(hs[i], E[+hs[i].dataset.i]); });
  }
  /* the one place in the document where "find" sits inside the paragraph the suggestions were made for */
  async function findIn(para, find, select) {
    return run(async function (ctx) {
      var rs = ctx.document.body.search(wq(find), { matchCase: true }); rs.load('items/text');
      await ctx.sync();
      var ps = rs.items.map(function (r) { var p = r.paragraphs.getFirst(); p.load('text'); return p; });
      await ctx.sync();
      var key = para.replace(/\s+/g, ' ').trim(), hits = rs.items.filter(function (r, i) { return clean(ps[i].text).replace(/\s+/g, ' ').trim() === key; });
      if (!hits.length) throw new Error('That paragraph changed since Chaim Levy read it: pick it again.');
      if (hits.length > 1) throw new Error('That text is in the paragraph twice: apply it by hand.');
      if (select) { hits[0].select(); await ctx.sync(); }
      return true;
    });
  }
  async function applyEdit(e, para) {
    if (!canTrack()) throw new Error('This Word cannot track an add-in’s change.');
    return run(async function (ctx) {
      var doc = ctx.document; doc.load('changeTrackingMode');
      var rs = doc.body.search(wq(e.find), { matchCase: true }); rs.load('items/text');
      await ctx.sync();
      var ps = rs.items.map(function (r) { var p = r.paragraphs.getFirst(); p.load('text'); return p; });
      await ctx.sync();
      var key = para.replace(/\s+/g, ' ').trim(), idx = [];
      rs.items.forEach(function (r, i) { if (clean(ps[i].text).replace(/\s+/g, ' ').trim() === key) idx.push(i); });
      if (!idx.length) throw new Error('The paragraph changed since Chaim Levy read it (or this edit is in already): pick it again.');
      if (idx.length > 1) throw new Error('That text is in the paragraph twice: apply it by hand.');
      var r = rs.items[idx[0]], p = ps[idx[0]], hebBefore = hebOnly(p.text);
      if (HEB.test(r.text)) throw new Error('That would touch Hebrew: not applied.');
      var prev = doc.changeTrackingMode, off = !prev || /^off$/i.test(prev);
      if (off) doc.changeTrackingMode = 'TrackAll';
      var nr = r.insertText(e.replace || '', 'Replace');
      if (pref('clComment') && e.why) { try { nr.insertComment('Chaim Levy: ' + String(e.why).replace(/\s*\[g:[^\]]*\]/g, '')); } catch (x) { } }
      await ctx.sync();
      if (off) { doc.changeTrackingMode = prev || 'Off'; await ctx.sync(); }
      var p2 = nr.paragraphs.getFirst(); p2.load('text'); await ctx.sync();
      if (hebOnly(p2.text) !== hebBefore) status('Check the Hebrew of that paragraph: Word changed it (the edit itself had no Hebrew).', true, 0);
      return true;
    });
  }

  /* ======================================================================================================================
     1.1.0 (YB 21 Dec 2026: "make this workshop almost replace using the sharepoint by supplying everything an editor needs
     in one place"; Guide search with Hebrew searched without nikkud, the Shtender's sources on the picked words, the amud's
     history of the picked words, submitting the amud and opening the next one, keyboard shortcuts, a help section).
     ====================================================================================================================== */

  /* ---------- shared helpers ---------- */
  var siteReady = false;
  function siteSetup() {
    if (siteReady || !window.MDYDesk || !window.MDYSitePages) return;
    siteReady = true;
    MDYDesk.setup({ siteUrl: SITE, token: function () { return token('sp', false); } });
    MDYSitePages.setup({ idToken: function (force) { return token('id', false, force); } });
  }
  function unpointed(s) { return String(s || '').replace(/\u05BE/g, ' ').replace(/[\u0591-\u05C7]/g, '').replace(/\s+/g, ' ').trim(); }
  var FIN = { 'ך': 'כ', 'ם': 'מ', 'ן': 'נ', 'ף': 'פ', 'ץ': 'צ' };
  function bare(w) { return String(w || '').replace(/<[^>]*>/g, '').replace(/[\u0591-\u05C7]/g, '').replace(/[^\u05D0-\u05EA]/g, '').replace(/[ךםןףץ]/g, function (c) { return FIN[c]; }); }
  function bareToks(s) { return String(s || '').replace(/\u05BE/g, ' ').split(/\s+/).map(bare).filter(Boolean); }
  function loose(w) { return w.length > 2 ? w[0] + w.slice(1).replace(/[וי]/g, '') : w; }
  function folderApi(p) { return "/_api/web/GetFolderByServerRelativePath(decodedurl='" + encodeURIComponent(String(p).replace(/'/g, "''")) + "')"; }
  async function spBuf(path) { return (await sp(fileApi(path) + '/$value', { raw: true })).arrayBuffer(); }
  async function spJsonFile(path) { return (await sp(fileApi(path) + '/$value', { raw: true })).json(); }
  function stripHtml(s) { var t = document.createElement('div'); t.innerHTML = String(s || ''); return (t.textContent || '').replace(/\s+/g, ' ').trim(); }
  /* Sefaria's text with its bold (the dibbur hamaschil) kept and everything else as plain text */
  function boldText(s) {
    var t = String(s || '').replace(/<b>([\s\S]*?)<\/b>/gi, '\u0001$1\u0002').replace(/<br\s*\/?>/gi, ' ');
    return hebSpan(stripHtml(t)).replace(/\u0001/g, '<b>').replace(/\u0002/g, '</b>');
  }
  function parseAmud(t) {
    var m = /^\s*(.+?)\s+0*(\d{1,3})([ab])(?:\s*\(\s*(\d)\s*\))?\s*$/i.exec(String(t || '').replace(/\s*\(now[^)]*\)\s*$/, ''));
    return m ? { mas: m[1].trim(), daf: +m[2], side: m[3].toLowerCase(), part: m[4] ? +m[4] : null } : null;
  }
  function sameAmud(t, a) { var b = parseAmud(t); a = typeof a === 'string' ? parseAmud(a) : a; return !!(a && b && b.mas.toLowerCase() === a.mas.toLowerCase() && b.daf === a.daf && b.side === a.side && (b.part || null) === (a.part || null)); }
  function pool(items, n, fn) {
    var i = 0, out = new Array(items.length);
    function one() { if (i >= items.length) return Promise.resolve(); var k = i++; return Promise.resolve(fn(items[k], k)).then(function (v) { out[k] = v; }, function (e) { out[k] = { err: e }; }).then(one); }
    var w = []; for (var j = 0; j < Math.min(n, items.length); j++) w.push(one());
    return Promise.all(w).then(function () { return out; });
  }
  /* word-level differences (the Guide's edits look-up does the same): '=' same, '-' gone, '+' new */
  function wtoks(x) { return String(x || '').match(/\S+/g) || []; }
  function wkey(w) { return w.replace(/[‘’]/g, "'").replace(/[“”]/g, '"').replace(/^[^A-Za-z0-9'\u05D0-\u05EA\u0591-\u05C7]+|[^A-Za-z0-9'\u05D0-\u05EA\u0591-\u05C7]+$/g, '') || w; }
  function wdiff(a, b) {
    var A = wtoks(a), B = wtoks(b), n = A.length, m = B.length;
    if (n * m > 160000) return [['-', A], ['+', B]];
    var ka = A.map(wkey), kb = B.map(wkey), L = [], i, j;
    for (i = 0; i <= n; i++) L[i] = new Int32Array(m + 1);
    for (i = n - 1; i >= 0; i--) for (j = m - 1; j >= 0; j--) L[i][j] = ka[i] === kb[j] && A[i] === B[j] ? L[i + 1][j + 1] + 1 : Math.max(L[i + 1][j], L[i][j + 1]);
    var out = [];
    function push(op, w) { if (out.length && out[out.length - 1][0] === op) out[out.length - 1][1].push(w); else out.push([op, [w]]); }
    i = 0; j = 0;
    while (i < n && j < m) {
      if (A[i] === B[j]) { push('=', B[j]); i++; j++; }
      else if (L[i + 1][j] >= L[i][j + 1]) push('-', A[i++]); else push('+', B[j++]);
    }
    while (i < n) push('-', A[i++]);
    while (j < m) push('+', B[j++]);
    return out;
  }
  function diffHtml(ops) {
    return ops.map(function (o) { var t = hebSpan(o[1].join(' ')); return o[0] === '=' ? t : o[0] === '-' ? '<del>' + t + '</del>' : '<ins>' + t + '</ins>'; }).join(' ');
  }
  function diffCount(ops) { var n = 0; ops.forEach(function (o) { if (o[0] !== '=') n += o[1].length; }); return n; }
  /* mark the picked words inside a passage (nikkud and capitals ignored), as escaped HTML */
  function markIn(text, q) {
    text = String(text || ''); q = String(q || '').replace(/\s+/g, ' ').trim();
    if (!q) return hebSpan(text);
    var fm = foldMap(text), fq = fold(q), at = fq ? fm.f.indexOf(fq) : -1;
    if (at < 0) return hebSpan(text);
    var s = fm.map[at], e = fm.map[at + fq.length - 1] + 1;
    while (e < text.length && /[\u0591-\u05C7]/.test(text[e])) e++;
    return hebSpan(text.slice(0, s)) + '<mark>' + hebSpan(text.slice(s, e)) + '</mark>' + hebSpan(text.slice(e));
  }
  function more(box, items, render, first, unit) {
    first = first || 4;
    function draw(all) {
      box.innerHTML = items.slice(0, all ? 60 : first).map(render).join('') +
        (!all && items.length > first ? '<button type="button" class="lnk wa-more">Show ' + Math.min(items.length, 60) + ' ' + (unit || 'results') + '</button>' : '');
      var b = $('.wa-more', box); if (b) b.addEventListener('click', function () { draw(true); });
    }
    draw(false);
  }

  /* ---------- a docx's paragraphs as the file reads with every tracked change accepted ---------- */
  var WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  function docxText(node) {
    var s = '';
    (function walk(n) {
      for (var i = 0; i < n.childNodes.length; i++) {
        var c = n.childNodes[i]; if (c.nodeType !== 1) continue;
        var ln = c.localName;
        if (ln === 't') s += c.textContent;
        else if (ln === 'tab') s += '\t';
        else if (ln === 'br' || ln === 'cr') s += ' ';
        else if (ln === 'del' || ln === 'delText' || ln === 'instrText' || ln === 'moveFrom' || ln === 'footnoteReference' || ln === 'commentReference') continue;
        else walk(c);
      }
    })(node);
    return s;
  }
  function docxEntries(xml) {
    var doc = new DOMParser().parseFromString(xml, 'application/xml'), body = doc.getElementsByTagNameNS(WNS, 'body')[0], out = [], heading = '';
    function styleOf(p) { var ps = p.getElementsByTagNameNS(WNS, 'pStyle')[0]; return ps ? (ps.getAttributeNS(WNS, 'val') || ps.getAttribute('w:val') || '') : ''; }
    function each(cn) {
      for (var i = 0; i < cn.childNodes.length; i++) {
        var n = cn.childNodes[i]; if (n.nodeType !== 1) continue;
        if (n.localName === 'sdt') { var sc = n.getElementsByTagNameNS(WNS, 'sdtContent')[0]; if (sc) each(sc); continue; }
        if (n.localName === 'p') {
          var t = docxText(n).replace(/\u00a0/g, ' '), st = styleOf(n);
          if (!t.trim()) continue;
          if (/^(heading|title|berschrift)/i.test(st) || /^[1-6]$/.test(st)) { heading = t.trim(); out.push({ kind: 'h', text: heading }); continue; }
          var cells = t.indexOf('\t') > -1 ? t.split(/\t+/).map(function (x) { return x.trim(); }).filter(Boolean) : null;
          out.push({ kind: 'p', text: t.replace(/\t+/g, '   ').trim(), cells: cells && cells.length > 1 ? cells : null, heading: heading });
        } else if (n.localName === 'tbl') {
          var trs = n.getElementsByTagNameNS(WNS, 'tr');
          for (var r = 0; r < trs.length; r++) {
            var tcs = [];
            for (var k = 0; k < trs[r].childNodes.length; k++) { var tc = trs[r].childNodes[k]; if (tc.nodeType === 1 && tc.localName === 'tc') tcs.push(docxText(tc).replace(/\s+/g, ' ').trim()); }
            if (tcs.some(Boolean)) out.push({ kind: 'row', cells: tcs.filter(Boolean), text: tcs.filter(Boolean).join(' · '), heading: heading });
          }
        }
      }
    }
    if (body) each(body);
    out.forEach(function (e) { e.n = fold(e.text); });
    return out;
  }
  async function docxXml(buf) {
    if (!window.JSZip) throw new Error('The Word-file reader did not load.');
    var z = await JSZip.loadAsync(buf), f = z.file('word/document.xml');
    if (!f) throw new Error('not a Word file');
    return f.async('string');
  }

  /* ---------- GUIDE: every look-up of the site's Guide page at once (Hebrew searched without nikkud) ---------- */
  var GD = { res: null, docs: {}, edits: null, hdr: {}, lines: {} };
  var GDOCS = [
    { key: 'spell', label: 'Spelling (Transliteration list)', match: /translit/i, table: true },
    { key: 'def', label: 'Definitions', match: /definition/i },
    { key: 'rule', label: 'House Rulings: what’s our rule on it?', match: /rulings/i },
    { key: 'style', label: 'Style Guide', match: /style guide/i }
  ];
  var SKIP_HEADS = /^(search words|notes to claude|open questions from claude|recent changes|start here)/i;
  async function resFiles() {
    if (!GD.res) GD.res = ((await sp(folderApi('/Shared Documents/' + (C.resourcesFolder || 'Resources')) + '/Files?$select=Name,ServerRelativeUrl,TimeLastModified,Length')).value || [])
      .filter(function (f) { return /\.docx$/i.test(f.Name) && !/^~/.test(f.Name); });
    return GD.res;
  }
  async function guideDoc(d) {
    if (GD.docs[d.key]) return GD.docs[d.key];
    GD.docs[d.key] = (async function () {
      var fs = (await resFiles()).filter(function (f) { return d.match.test(f.Name); });
      if (!fs.length) return null;
      fs.sort(function (a, b) { return a.TimeLastModified < b.TimeLastModified ? 1 : -1; });
      var f = fs[0], tag = f.TimeLastModified + '|' + f.Length, k = 'doc:' + f.Name, hit = await idbGet(k);
      if (hit && hit.tag === tag) return { file: f, entries: hit.data };
      var entries = docxEntries(await docxXml(await spBuf(f.ServerRelativeUrl)));
      idbPut(k, { tag: tag, data: entries.map(function (e) { return { kind: e.kind, text: e.text, cells: e.cells, heading: e.heading }; }) });
      return { file: f, entries: entries };
    })();
    GD.docs[d.key]['catch'](function () { delete GD.docs[d.key]; });
    return GD.docs[d.key];
  }
  function searchDoc(doc, q, d) {
    var nq = fold(q).trim(); if (!nq) return [];
    var ws = nq.split(/\s+/).filter(Boolean), hits = [];
    doc.entries.forEach(function (e) {
      if (e.kind === 'h') return;
      if (e.n == null) e.n = fold(e.text);
      if (!d.table && SKIP_HEADS.test(e.heading || '')) return;
      if (d.table && !(e.cells && e.cells.length > 1) && e.kind !== 'row') return;
      if (!ws.every(function (w) { return e.n.indexOf(w) > -1; })) return;
      var cells = (e.cells || []).map(fold), sc = 3;
      if (cells.some(function (c) { return c === nq; })) sc = 0; else if (cells.some(function (c) { return c.indexOf(nq) === 0; })) sc = 1; else if (e.n.indexOf(nq) > -1) sc = 2;
      hits.push({ e: e, sc: sc });
    });
    hits.sort(function (a, b) { return a.sc - b.sc; });
    return hits.slice(0, 60).map(function (h) { return h.e; });
  }
  async function corpusPart(key, field) {
    if (!CORP.idx) CORP.idx = await assetJson('corpus-index.json');
    var out = [];
    for (var i = 0; i < CORP.idx.masechtos.length; i++) {
      var e = CORP.idx.masechtos[i], fn = e[field];
      if (!fn) continue;
      if (!GD[key][e.name]) {
        var raw = await assetJson(fn);
        GD[key][e.name] = raw.map(function (r) { return { m: e.name, daf: r[0], text: r[1] || '', rich: Array.isArray(r[2]) ? r[2] : null, kind: r[3], part: r[5] || 1 }; });
      }
      out.push(GD[key][e.name]);
    }
    return out;
  }
  /* headers and English-only lines: grouped by wording, the closest wording first, then the most used */
  function textSearch(sets, q) {
    var nq = enKey(q); if (nq.length < 2) return [];
    var map = {}, list = [];
    sets.forEach(function (rows) {
      rows.forEach(function (h) {
        if (h.ne == null) h.ne = enKey(h.text);
        var at = h.ne.indexOf(nq); if (at < 0) return;
        var sc = h.ne === nq ? 3 : at === 0 ? 2 : /[^a-z0-9']/.test(h.ne[at - 1]) ? 1 : 0, gr = map[h.ne];
        if (!gr) { gr = map[h.ne] = { text: h.text, rich: h.rich, items: [], sc: sc }; list.push(gr); }
        gr.sc = Math.max(gr.sc, sc); gr.items.push(h);
      });
    });
    list.sort(function (a, b) { return b.sc - a.sc || b.items.length - a.items.length; });
    return list;
  }
  function richOrText(rich, text) { return rich ? rich.map(function (s) { return s[1] ? '<em>' + hebSpan(s[0]) + '</em>' : hebSpan(s[0]); }).join('') : hebSpan(text); }
  function whereList(hits) { return hits.slice(0, 6).map(function (h) { return h.m + ' ' + h.daf + (h.part > 1 ? ' (' + h.part + ')' : ''); }).join(' · ') + (hits.length > 6 ? ' · +' + (hits.length - 6) : ''); }
  function guideQuery(t) { t = String(t || '').trim(); return isHeb(t) ? unpointed(hebOnly(t)) : t.replace(/^[^\w\u0590-\u05FF’']+|[^\w\u0590-\u05FF’']+$/g, ''); }
  TOOLS.guide = function () {
    var b = card('Guide', '<a class="x lnk" target="_blank" rel="noopener" data-k="gp">Guide page ↗</a>');
    b.innerHTML = '<div class="row"><input type="search" dir="auto" placeholder="A word or phrase, English or Hebrew…"><button class="btn pri" type="button" data-k="go">Search</button></div><p class="mut" data-k="nk" style="margin:0"></p><div class="res"></div>';
    var inp = $('input', b), gp = $('[data-k=gp]', b.parentNode);
    function go() {
      var raw = inp.value.trim(), q = HEB.test(raw) ? unpointed(raw) : raw;
      if (q !== raw) inp.value = q;
      var pointed = /[\u0591-\u05C7]/.test(raw) || (HEB.test(raw) && raw === guideQuery(S.pick) && /[\u0591-\u05C7]/.test(S.pick || ''));
      $('[data-k=nk]', b).textContent = pointed ? 'Searching without nikkud, as the Guide does.' : '';
      gp.href = SITE + '/SitePages/Guide.aspx' + (q && HEB.test(q) ? '?rendered=' + encodeURIComponent(q) : '');
      guideRun(b, q);
    }
    inp.value = guideQuery(S.pick);
    inp.addEventListener('keydown', function (e) { if (e.key === 'Enter') go(); });
    $('[data-k=go]', b).addEventListener('click', go);
    FOLLOW.guide = function () { inp.value = guideQuery(S.pick); go(); };
    if (inp.value) go(); else { gp.href = SITE + '/SitePages/Guide.aspx'; inp.focus(); }
  };
  async function guideRun(b, q) {
    var res = $('.res', b); if (!q) { res.innerHTML = ''; return; }
    if (!(await need(['sp'], res, function () { guideRun(b, q); }))) return;
    var he = HEB.test(q), seq = (guideRun.seq = (guideRun.seq || 0) + 1);
    var secs = [['rend', 'How was this phrase rendered?']].concat(he ? [] : [['hdr', 'Which header was used?'], ['line', 'English with no Hebrew before it']])
      .concat(GDOCS.map(function (d) { return [d.key, d.label]; })).concat([['edit', 'How do editors usually change this?']]);
    res.innerHTML = secs.map(function (s) { return '<section class="gsec" data-s="' + s[0] + '"><h4>' + esc(s[1]) + ' <span class="tag"><span class="spin"></span></span></h4><div class="gb"></div></section>'; }).join('') + '<p class="mut" data-k="none"></p>';
    var none = [];
    if (!res.__cp) { res.__cp = 1; res.addEventListener('click', function (e) { var x = e.target.closest && e.target.closest('[data-c]'); if (x) copy(x.getAttribute('data-c'), x); }); }
    function fill(key, items, render, unit) {
      if (seq !== guideRun.seq) return;
      var sec = $('.gsec[data-s="' + key + '"]', res); if (!sec) return;
      if (!items || !items.length) { none.push($('h4', sec).firstChild.textContent.trim()); sec.remove(); $('[data-k=none]', res).textContent = 'Nothing in: ' + none.join(' · ') + '.'; return; }
      $('.tag', sec).textContent = items.length >= 60 ? '60+' : String(items.length);
      more($('.gb', sec), items, render, 3, unit);
    }
    function failed(key, e) { var sec = $('.gsec[data-s="' + key + '"]', res); if (sec) { $('.tag', sec).textContent = '!'; $('.gb', sec).innerHTML = '<p class="mut">Did not load (' + esc(e.message || e) + ').</p>'; } }
    var copyBtn = function (t) { return '<button class="btn" type="button" data-c="' + esc(t) + '">Copy</button>'; };
    /* rendered: the delivered amudim */
    corpus().then(function (sets) {
      var r = phraseSearch(sets, q);
      fill('rend', r.groups, function (g) {
        return '<div class="hit"><div class="meta"><span class="tag' + (g.exact ? ' ok' : '') + '">×' + g.hits.length + '</span><span>' + esc(whereList(g.hits)) + '</span></div><div class="txt he" dir="rtl" lang="he">' + markIn(shortT(g.heb, 160), he ? q : '') + '</div><div class="txt">' + (g.rich ? richOrText(g.rich, g.eng) : markIn(g.eng, he ? '' : q)) + '</div><div class="acts">' + copyBtn(g.eng) + '</div></div>';
      }, 'renderings');
    }, function (e) { failed('rend', e); });
    if (!he) {
      corpusPart('hdr', 'hfile').then(function (sets) {
        fill('hdr', textSearch(sets, q), function (g) { return '<div class="hit"><div class="meta"><span class="tag">×' + g.items.length + '</span><span>' + esc(whereList(g.items)) + '</span></div><div class="txt"><b>' + richOrText(g.rich, g.text) + '</b></div></div>'; }, 'headers');
      }, function (e) { failed('hdr', e); });
      corpusPart('lines', 'lfile').then(function (sets) {
        fill('line', textSearch(sets, q), function (g) { return '<div class="hit"><div class="meta"><span class="tag">×' + g.items.length + '</span><span>' + esc(whereList(g.items)) + '</span></div><div class="txt">' + richOrText(g.rich, shortT(g.text, 260)) + '</div></div>'; }, 'lines');
      }, function (e) { failed('line', e); });
    }
    GDOCS.forEach(function (d) {
      guideDoc(d).then(function (doc) {
        if (!doc) return fill(d.key, []);
        fill(d.key, searchDoc(doc, q, d), function (e) {
          var body = e.cells && e.cells.length > 1 ? '<b>' + markIn(e.cells[0], q) + '</b> · ' + e.cells.slice(1).map(function (c) { return markIn(c, q); }).join(' · ') : markIn(e.text, q);
          return '<div class="hit">' + (e.heading ? '<div class="meta"><span>' + esc(shortT(e.heading, 80)) + '</span></div>' : '') + '<div class="txt" dir="auto">' + body + '</div></div>';
        }, 'entries');
      }, function (e) { failed(d.key, e); });
    });
    (GD.edits ? Promise.resolve(GD.edits) : assetJson('edits-index.json').then(function (j) {
      GD.edits = (j.rows || []).map(function (r) { return { m: r[0], daf: r[1], who: r[2], heb: r[3], pre: r[4], fin: r[5], ch: !!r[6] }; });
      return GD.edits;
    })).then(function (rows) {
      var f = fold(q), list = rows.filter(function (r) {
        if (he) { if (r.hb == null) r.hb = fold(r.heb); return r.hb.indexOf(f) > -1; }
        if (r.np == null) r.np = fold(r.pre); return r.np.indexOf(f) > -1;
      });
      list.sort(function (a, b) { return b.ch - a.ch; });
      fill('edit', list.slice(0, 60), function (r) {
        return '<div class="hit"><div class="meta"><span class="tag' + (r.ch ? ' fix' : ' ok') + '">' + (r.ch ? 'changed' : 'kept') + '</span><span>' + esc(r.m + ' ' + r.daf + (r.who ? ' · ' + r.who : '')) + '</span></div>' + (r.heb ? '<div class="txt he" dir="rtl" lang="he">' + esc(shortT(r.heb, 120)) + '</div>' : '') + '<div class="txt">' + (r.ch ? diffHtml(wdiff(r.pre, r.fin)) : markIn(r.fin, he ? '' : q)) + '</div></div>';
      }, 'passages');
    }, function (e) { failed('edit', e); });
  }

  /* ---------- SOURCES: the Shtender's sources (Sefaria, line by line) on the picked words, and the manuscripts ---------- */
  var SFX = 'https://www.sefaria.org', SEFNAME = { Berachos: 'Berakhot', Shabbos: 'Shabbat' };
  var MZ = '/Shared Documents/Claude/Mesivta/';
  var srcC = {}, txC = {};
  function sfFetch(u) { return (window.__mdyOrigFetch || fetch)(u).then(function (r) { if (!r.ok) throw new Error('Sefaria answered ' + r.status); return r.json(); }); }
  function amudBase(p) { return p.daf + p.side; }
  function sefAmud(mas, am) {
    var k = mas + ' ' + am; if (srcC[k]) return srcC[k];
    var ref = SEFNAME[mas] + '.' + am;
    srcC[k] = Promise.all([sfFetch(SFX + '/api/v3/texts/' + encodeURIComponent(ref)), sfFetch(SFX + '/api/links/' + encodeURIComponent(ref) + '?with_text=0')['catch'](function () { return []; })]).then(function (r) {
      var ver = (r[0].versions || []).filter(function (v) { return v.language === 'he' || v.actualLanguage === 'he'; })[0] || (r[0].versions || [])[0] || {};
      var segs = (ver.text || []).map(stripHtml), bySeg = {};
      (r[1] || []).forEach(function (l) {
        if (!l || !l.ref) return;
        var mm = new RegExp(am + ':(\\d+)(?:-(\\d+))?').exec(l.anchorRef || '') || /:(\d+)(?:-(\d+))?$/.exec(l.anchorRef || ''); if (!mm) return;
        var s0 = +mm[1], s1 = mm[2] ? +mm[2] : s0;
        for (var s = s0; s <= Math.min(s1, s0 + 40); s++) (bySeg[s] = bySeg[s] || []).push(l);
      });
      return { ref: SEFNAME[mas] + ' ' + am, segs: segs, toks: segs.map(bareToks), bySeg: bySeg };
    });
    srcC[k]['catch'](function () { delete srcC[k]; });
    return srcC[k];
  }
  /* the line(s) of the amud the words are on: the words in a row, else the line with most of them */
  function locate(T, q, lz) {
    var f = lz ? loose : function (x) { return x; }, qq = q.map(f), flat = [], at = [];
    T.forEach(function (t, i) { t.forEach(function (w) { flat.push(f(w)); at.push(i); }); });
    for (var s = 0; s + qq.length <= flat.length; s++) {
      var ok = true; for (var k = 0; k < qq.length; k++) if (flat[s + k] !== qq[k]) { ok = false; break; }
      if (ok) { var a = at[s], z = at[s + qq.length - 1], L = []; for (var x = a; x <= z; x++) L.push(x + 1); return { lines: L, exact: true }; }
    }
    return null;
  }
  function bestLine(T, q) {
    var best = -1, bn = 0, set = {}; q.forEach(function (w) { set[loose(w)] = 1; });
    T.forEach(function (t, i) { var n = 0, seen = {}; t.forEach(function (w) { var l = loose(w); if (set[l] && !seen[l]) { seen[l] = 1; n++; } }); if (n > bn) { bn = n; best = i; } });
    return best >= 0 && bn >= Math.max(2, Math.ceil(Object.keys(set).length * 0.5)) ? { lines: [best + 1], exact: false } : null;
  }
  var RISH = ['Rabbeinu Chananel', 'Rif', 'HaMaor', 'Rosh', 'Tosafot HaRosh', 'Tosafot Rid', 'Ramban', 'Chiddushei Ramban', 'Rashba', "Ra'ah", 'Ritva', 'Ran', 'Rabbeinu Yonah', 'Meiri', 'Shita Mekubetzet', 'Piskei Tosafot', "Chiddushei HaRa'ah", 'Rav Nissim Gaon', 'Tosafot Yeshanim', 'Nimukei Yosef', 'Yad Ramah', 'Rabbeinu Gershom', 'Tosafot HaRid', 'Tosafot Ri HaZaken', 'Tosafot Shantz', 'Sirilio', 'Shibolei HaLeket'];
  var SDROP = /Abraham Cohen|Steinsaltz|Reshimot Shiurim|Sha'arei Torat|Tziyyun LeNefesh|Kehati|Hartman|Peninei Halakhah|Mareh HaBazak|Footnotes|Notes and Corrections|Introductions to|English Explanation|Sources and References/;
  var KINDS = [['p', 'Pasuk'], ['r', 'Rashi'], ['t', 'Tosafos'], ['m', 'Rishonim'], ['a', 'Acharonim'], ['e', 'Ein Mishpat'], ['h', 'Poskim'], ['s', 'Masores HaShas'], ['f', 'Rif'], ['i', 'Ein Yaakov'], ['j', 'Yerushalmi']];
  function srcKind(l) {
    var c = l.category || '', ct = (l.collectiveTitle && l.collectiveTitle.en) || '', it = l.index_title || '';
    if (SDROP.test(it) || SDROP.test(ct)) return '';
    if (/^Jerusalem Talmud/.test(it)) return 'j';
    if (/^Rif /.test(it)) return 'f';
    if (/^Ein Yaakov/.test(it)) return 'i';
    if (/mesorat hashas/i.test(l.type || '')) return 's';
    if (c === 'Tanakh') return 'p';
    if (/ein mishpat/i.test(l.type || '') || c === 'Halakhah' && /^(Mishneh Torah|Shulchan Arukh|Tur|Sefer Mitzvot Gadol)/.test(it)) return 'e';
    if (c === 'Commentary' && ct === 'Rashi') return 'r';
    if (c === 'Commentary' && ct === 'Tosafot') return 't';
    if (c === 'Commentary') return RISH.indexOf(ct) >= 0 ? 'm' : 'a';
    if (c === 'Halakhah') return 'h';
    return '';
  }
  function srcTitle(l) { var he = l.collectiveTitle && l.collectiveTitle.he, k = srcKind(l); return k === 'p' || k === 'e' || k === 'h' || k === 's' ? (l.sourceHeRef || l.ref) : (he || (l.collectiveTitle && l.collectiveTitle.en) || l.index_title || l.ref); }
  function sefText(ref) {
    if (txC[ref]) return txC[ref];
    txC[ref] = sfFetch(SFX + '/api/v3/texts/' + encodeURIComponent(ref) + '?version=hebrew&version=english').then(function (j) {
      var V = j.versions || [], he = V.filter(function (v) { return v.language === 'he' || v.actualLanguage === 'he'; })[0], en = V.filter(function (v) { return v.language === 'en' || v.actualLanguage === 'en'; })[0];
      function flat(t) { return Array.isArray(t) ? [].concat.apply([], t.map(flat)) : t ? [String(t)] : []; }
      return { he: flat(he && he.text).join(' '), en: flat(en && en.text).join(' ') };
    });
    txC[ref]['catch'](function () { delete txC[ref]; });
    return txC[ref];
  }
  var mzIdx = null, gfC = {};
  async function girsaFor(mas, am, q) {
    var key = mas.toLowerCase(), k = key + '/' + am;
    if (!gfC[k]) gfC[k] = Promise.all([spJsonFile(MZ + key + '/w/' + am + '.json'), spJsonFile(MZ + key + '/fs/' + am + '.json')]);
    gfC[k]['catch'](function () { delete gfC[k]; });
    var r = await gfC[k], W = (r[0].w || []).map(bare), F = r[1] || {};
    var loc = locate([W], q) || locate([W], q, true); if (!loc) return null;
    /* the index range in our words: find the run again (locate gives lines, here the one "line" is the whole amud) */
    var i0 = -1, qq = q.map(loose), WW = W.map(loose);
    for (var s = 0; s + qq.length <= WW.length && i0 < 0; s++) { var ok = true; for (var j = 0; j < qq.length; j++) if (WW[s + j] !== qq[j]) { ok = false; break; } if (ok) i0 = s; }
    if (i0 < 0) return null;
    var i1 = i0 + q.length - 1, wit = {};
    (F.wit || []).forEach(function (w) { wit[w[0]] = w[1]; });
    var rows = (F.v || []).filter(function (v) { return v[0] >= i0 && v[0] <= i1; });
    return { rows: rows, wit: wit, words: r[0].w, t: F.t || '' };
  }
  function sigNames(sig, wit) {
    var L = Array.isArray(sig) ? sig : String(sig || '').split(/[\s,]+/).filter(Boolean);
    return L.map(function (s) { return wit[s] || s; });
  }
  TOOLS.src = function () {
    var D = S.doc || {}, b = card('Sources on the words', '<button class="x lnk" type="button" data-k="sht">Shtender</button>');
    $('[data-k=sht]', b.parentNode).addEventListener('click', function () { open('sht'); });
    FOLLOW.src = function () { srcRun(b); };
    srcRun(b);
  };
  async function srcRun(b) {
    var D = S.doc || {};
    if (!D.mas || !D.p || !SEFNAME[D.mas]) { b.innerHTML = '<p class="mut">This document’s name does not say which amud it is (e.g. BER17a…), so the Shtender cannot tell which daf to read.</p>'; return; }
    var hq = hebOnly(S.pick || ''), from = 'the words you picked';
    if (bareToks(hq).length < 1) { hq = hebOnly(S.para || ''); from = 'the Hebrew of this paragraph'; }
    var q = bareToks(hq);
    if (!q.length) { b.innerHTML = '<p>Pick words in the document: Hebrew words, or English in a paragraph with Hebrew in it. The Sources show what the Shtender has on that line of the daf.</p>'; return; }
    var am = amudBase(D.p);
    b.innerHTML = '<p class="mut"><span class="spin"></span> Reading ' + esc(D.mas + ' ' + am) + ' on Sefaria…</p>';
    var A; try { A = await sefAmud(D.mas, am); } catch (e) { b.innerHTML = '<p class="mut">Sefaria did not answer (' + esc(e.message || e) + '). <a target="_blank" rel="noopener" href="' + esc(SFX + '/' + SEFNAME[D.mas] + '.' + am + '?lang=bi&with=all') + '">Open the amud on Sefaria ↗</a></p>'; return; }
    var loc = locate(A.toks, q) || locate(A.toks, q, true) || (q.length > 1 ? bestLine(A.toks, q) : null);
    if (!loc && from === 'the words you picked' && S.para) { var q2 = bareToks(hebOnly(S.para)); if (q2.length) { loc = locate(A.toks, q2) || bestLine(A.toks, q2); if (loc) { q = q2; from = 'the Hebrew of this paragraph'; } } }
    if (!loc) { b.innerHTML = '<p class="mut">These words are not on ' + esc(D.mas + ' ' + am) + ' as Sefaria has the daf' + (D.p.part ? '' : '') + '. Pick a few words of the Gemara’s Hebrew.</p><div class="row"><button class="btn" type="button" data-k="sht">Open the Shtender</button></div>'; $('[data-k=sht]', b).addEventListener('click', function () { open('sht'); }); return; }
    var qs = {}; q.forEach(function (w) { qs[loose(w)] = 1; });
    var lineHtml = loc.lines.map(function (n) {
      return '<div class="txt he" dir="rtl" lang="he">' + String(A.segs[n - 1] || '').split(/\s+/).map(function (w) { var x = bare(w); return x && qs[loose(x)] ? '<mark>' + esc(w) + '</mark>' : esc(w); }).join(' ') + '</div>';
    }).join('');
    var links = [], seen = {};
    loc.lines.forEach(function (n) { (A.bySeg[n] || []).forEach(function (l) { if (!seen[l.ref]) { seen[l.ref] = 1; links.push(l); } }); });
    var by = {}; links.forEach(function (l) { var k = srcKind(l); if (k) (by[k] = by[k] || []).push(l); });
    var lineRef = A.ref + ':' + loc.lines[0] + (loc.lines.length > 1 ? '-' + loc.lines[loc.lines.length - 1] : '');
    var h = '<div class="hit" style="border:0;padding-top:0"><div class="meta"><b>' + esc(D.mas + ' ' + am) + ', line ' + loc.lines.join('–') + '</b><span>' + (loc.exact ? 'from ' + esc(from) : 'the closest line to ' + esc(from)) + '</span><a target="_blank" rel="noopener" href="' + esc(SFX + '/' + lineRef.replace(/ /g, '_').replace(/:/g, '.') + '?lang=bi&with=all') + '">Sefaria ↗</a></div>' + lineHtml + '</div>';
    h += '<div class="srck">' + KINDS.filter(function (k) { return by[k[0]]; }).map(function (k) { return '<button type="button" class="chip" data-g="' + k[0] + '">' + esc(k[1]) + ' <span>' + by[k[0]].length + '</span></button>'; }).join('') + '</div>';
    if (!links.length) h += '<p class="mut">Sefaria has no sources on this line.</p>';
    h += KINDS.filter(function (k) { return by[k[0]]; }).map(function (k) {
      return '<section class="gsec" data-g="' + k[0] + '"><h4>' + esc(k[1]) + ' <span class="tag">' + by[k[0]].length + '</span></h4>' + by[k[0]].map(function (l, i) {
        return '<details class="src" data-ref="' + esc(l.ref) + '"><summary><span class="he" dir="rtl" lang="he">' + esc(srcTitle(l)) + '</span> <span class="mut">' + esc(l.ref) + '</span><span class="dh" dir="rtl" lang="he"></span></summary><div class="srcb"><p class="mut"><span class="spin"></span></p></div></details>';
      }).join('') + '</section>';
    }).join('');
    h += '<section class="gsec" data-g="girsa"><h4>Girsa: how the manuscripts read these words <span class="tag"><span class="spin"></span></span></h4><div class="gb"></div></section>';
    b.innerHTML = h;
    $$('.srck .chip', b).forEach(function (c) { c.addEventListener('click', function () { var s = $('.gsec[data-g="' + c.dataset.g + '"]', b); if (s) s.scrollIntoView({ block: 'start', behavior: 'smooth' }); }); });
    function fillText(d) {
      if (d.__f) return d.__f; var ref = d.getAttribute('data-ref');
      d.__f = sefText(ref).then(function (t) {
        $('.srcb', d).innerHTML = (t.he ? '<div class="txt he" dir="rtl" lang="he">' + boldText(t.he) + '</div>' : '') + (t.en ? '<div class="txt en">' + boldText(t.en) + '</div>' : '') +
          '<div class="acts"><a class="btn" target="_blank" rel="noopener" href="' + esc(SFX + '/' + ref.replace(/ /g, '_').replace(/:/g, '.') + '?lang=bi') + '">Sefaria ↗</a><button class="btn" type="button" data-k="cp">Copy</button></div>';
        $('[data-k=cp]', d).addEventListener('click', function () { copy(stripHtml(t.he) + (t.en ? '\n\n' + stripHtml(t.en) : ''), this); });
        return t;
      }, function (e) { d.__f = null; $('.srcb', d).innerHTML = '<p class="mut">Sefaria did not answer (' + esc(e.message || e) + ').</p>'; });
      return d.__f;
    }
    $$('details.src', b).forEach(function (d) { d.addEventListener('toggle', function () { if (d.open) fillText(d); }); });
    /* Rashi and Tosafos: read the dibbur hamaschil of each, and put the ones on the picked words first, open */
    ['r', 't'].forEach(function (k) {
      var sec = $('.gsec[data-g="' + k + '"]', b); if (!sec) return;
      var ds = $$('details.src', sec).slice(0, 14);
      pool(ds, 4, function (d) { return fillText(d); }).then(function () {
        var hits = [];
        ds.forEach(function (d) {
          var bb = $('.srcb .he b', d), dh = bb ? bb.textContent : '';
          if (!dh) { var he = $('.srcb .he', d), ht = he ? he.textContent : ''; var cut = ht.search(/\s[\u2013\u2014-]\s|[.:]/); dh = cut > 0 && cut < 90 ? ht.slice(0, cut) : ''; }
          if (dh) $('.dh', d).textContent = ' · ' + shortT(dh, 50);
          var dt = bareToks(dh), n = 0; dt.forEach(function (w) { if (qs[loose(w)]) n++; });
          if (dt.length && n >= Math.min(2, dt.length, q.length)) hits.push(d);
        });
        hits.reverse().forEach(function (d) { d.classList.add('on'); d.parentNode.insertBefore(d, $('details.src', sec)); });
        if (hits.length) { hits[hits.length - 1].open = true; $('h4 .tag', sec).textContent = hits.length + ' on these words · ' + ds.length; }
      });
    });
    var gs = $('.gsec[data-g=girsa]', b);
    girsaFor(D.mas, am, q).then(function (G) {
      if (!G || !G.rows.length) { $('.tag', gs).textContent = '0'; $('.gb', gs).innerHTML = '<p class="mut">' + (G ? 'The manuscripts read these words as our text does.' : 'Not matched to the Shtender’s text of the amud.') + '</p>'; return; }
      $('.tag', gs).textContent = G.rows.length;
      more($('.gb', gs), G.rows, function (v) {
        var rd = (v[2] || []).map(function (x) { return '<div><span class="he" dir="rtl" lang="he">' + (x[0] ? esc(x[0]) : '<i>missing</i>') + '</span> <span class="mut">' + esc(sigNames(x[1], G.wit).join(', ')) + '</span></div>'; }).join('');
        return '<div class="hit"><div class="meta"><b class="he" dir="rtl" lang="he">' + esc(G.words[v[0]] || v[1] || '') + '</b>' + (v[3] ? '<span class="tag">adds after it</span>' : '') + '</div>' + rd + '</div>';
      }, 4, 'words');
    }, function () { $('.tag', gs).textContent = '–'; $('.gb', gs).innerHTML = '<p class="mut">The Shtender has no manuscript readings for this amud yet.</p>'; });
  }

  /* ---------- SHTENDER: the site's Shtender in the pane, at this amud ---------- */
  var BOX = {};
  function parkAll(keep) { Object.keys(BOX).forEach(function (k) { if (k !== keep && BOX[k] && BOX[k].parentNode !== hold) hold.appendChild(BOX[k]); }); }
  var hold = null;
  TOOLS.sht = async function () {
    var D = S.doc || {};
    var b = card('Shtender' + (D.amud ? ' · ' + D.amud : ''), '<a class="x lnk" target="_blank" rel="noopener" href="' + esc(SITE + '/SitePages/Shtender.aspx' + (D.amud ? '?amud=' + encodeURIComponent(D.amud) : '')) + '">Open on the site ↗</a>');
    if (!(await need(['sp'], b, function () { open('sht'); }))) return;
    siteSetup();
    var box = BOX.sht || (BOX.sht = el('div', 'wa-sht'));
    b.parentNode.replaceChild(box, b);
    if (!box.firstChild) box.innerHTML = '<p class="mut" style="padding:10px"><span class="spin"></span> Opening the Shtender…</p>';
    try {
      await MDYSitePages.show('shtender', box, { amud: D.amud || '' });
      $$(':scope > p.mut', box).forEach(function (x) { x.remove(); });
    } catch (e) { box.innerHTML = '<p class="mut" style="padding:10px">The Shtender did not open (' + esc(e.message || e) + ').</p>'; }
  };
  /* ---------- HISTORY: this paragraph in every file of the amud, stage by stage, with what changed each time ---------- */
  var STAGE_RANK = { writers: 1, editors: 2, mevakrim: 3, 'final editing': 4, proofreading: 5, final: 6 };
  var HSKIP = /^(archive|resources|graphics|forms|old|_)/i;
  var hC = {};
  async function walkFolder(path, depth, out) {
    var d = await sp(folderApi(path) + '?$select=Name&$expand=Files,Folders');
    (d.Files || []).forEach(function (f) { out.push({ Name: f.Name, path: f.ServerRelativeUrl, mod: f.TimeLastModified, len: +f.Length || 0 }); });
    if (depth <= 0) return;
    var subs = (d.Folders || []).filter(function (x) { return !HSKIP.test(x.Name); });
    await pool(subs, 6, function (x) { return walkFolder(x.ServerRelativeUrl, depth - 1, out); });
  }
  async function amudFiles(D) {
    var k = D.mas + '|' + D.p.daf + D.p.side + '|' + (D.p.part || '');
    var c = hC[k]; if (c && Date.now() - c.at < 300000) return c.p;
    var p = (async function () {
      var F = await masFolder(D.mas); if (!F) throw new Error('There is no folder for ' + D.mas + ' in the library.');
      var top = ((await sp(folderApi(F.ServerRelativeUrl) + '/Folders?$select=Name,ServerRelativeUrl')).value || []).filter(function (x) { return !HSKIP.test(x.Name) && x.Name !== 'Forms'; });
      var all = [];
      await pool(top, 4, function (st) { var L = []; return walkFolder(st.ServerRelativeUrl, 3, L).then(function () { L.forEach(function (f) { f.stage = st.Name; }); all = all.concat(L); }); });
      var mine = all.filter(function (f) {
        if (!/\.docx$/i.test(f.Name) || /^~/.test(f.Name)) return false;
        var q = parseName(f.Name); if (!q || q.daf !== D.p.daf || q.side !== D.p.side) return false;
        return !D.p.part || !q.part || q.part === D.p.part;
      });
      mine.forEach(function (f) { f.rank = STAGE_RANK[f.stage.toLowerCase()] || 7; f.where = f.path.replace(F.ServerRelativeUrl + '/', '').replace(/\/[^\/]*$/, '').replace(/\//g, ' › '); });
      mine.sort(function (a, b) { return a.rank - b.rank || (a.mod < b.mod ? -1 : 1); });
      return mine;
    })();
    hC[k] = { at: Date.now(), p: p };
    p['catch'](function () { delete hC[k]; });
    return p;
  }
  var paraC = {};
  async function fileParas(f) {
    var k = f.path + '|' + f.mod; if (paraC[k]) return paraC[k];
    paraC[k] = spBuf(f.path).then(docxXml).then(function (xml) { return docxEntries(xml).filter(function (e) { return e.kind !== 'h' || true; }).map(function (e) { return e.text; }); });
    paraC[k]['catch'](function () { delete paraC[k]; });
    return paraC[k];
  }
  /* how alike two paragraphs are: the Hebrew counts double (it stays while the English is edited) */
  function bag(t) {
    var m = {}, n = 0;
    bareToks(hebOnly(t)).forEach(function (w) { m['h' + w] = (m['h' + w] || 0) + 2; n += 2; });
    (fold(t.replace(/[\u0590-\u05FF\uFB1D-\uFB4F]+/g, ' ')).match(/[a-z0-9']+/g) || []).forEach(function (w) { m['e' + w] = (m['e' + w] || 0) + 1; n++; });
    return { m: m, n: n };
  }
  function likeness(A, B) { var c = 0; Object.keys(A.m).forEach(function (k) { if (B.m[k]) c += Math.min(A.m[k], B.m[k]); }); return A.n + B.n ? 2 * c / (A.n + B.n) : 0; }
  TOOLS.hist = function () {
    var b = card('History of this paragraph', '<button class="x lnk" type="button" data-k="all">Every file ›</button>');
    $('[data-k=all]', b.parentNode).addEventListener('click', function () { var D = S.doc || {}; window.open(SITE + '/' + (C.historyPage || 'SitePages/History.aspx') + (D.amud ? '?amud=' + encodeURIComponent(D.amud) : ''), '_blank', 'noopener'); });
    FOLLOW.hist = function () { if (S.histPara !== S.para) histRun(b); };
    histRun(b);
  };
  async function histRun(b) {
    var D = S.doc || {};
    if (!D.mas || !D.p) { b.innerHTML = '<p class="mut">This document’s name does not say which amud it is (e.g. BER17a…), so its other files cannot be found.</p>'; return; }
    if (!S.para) { b.innerHTML = '<p>Click into a paragraph (or pick words in it). History shows that paragraph in every file of ' + esc(D.amud) + ': the writer’s draft, each editor’s, the mevaker’s, the final, with what changed at each step.</p>'; return; }
    if (!(await need(['sp'], b, function () { histRun(b); }))) return;
    var para = S.para, pick = S.pick, seq = (histRun.seq = (histRun.seq || 0) + 1);
    S.histPara = para;
    b.innerHTML = '<p class="mut"><span class="spin"></span> Finding every file of ' + esc(D.amud) + '…</p>';
    var files;
    try { files = await amudFiles(D); } catch (e) { b.innerHTML = '<p class="mut">The library did not answer (' + esc(e.message || e) + ').</p>'; return; }
    if (seq !== histRun.seq) return;
    files = files.filter(function (f) { return !D.path || f.path.toLowerCase() !== D.path.toLowerCase(); }).slice(-24);
    if (!files.length) { b.innerHTML = '<p class="mut">No other files of ' + esc(D.amud) + ' in the stage folders.</p>'; return; }
    b.innerHTML = '<p class="mut"><span class="spin"></span> Reading ' + files.length + ' file' + (files.length === 1 ? '' : 's') + '…</p>';
    var target = bag(para);
    var got = await pool(files, 4, function (f) {
      return fileParas(f).then(function (P) {
        var best = null, bs = 0;
        P.forEach(function (t, i) { var s = likeness(target, bag(t)); if (s > bs) { bs = s; best = i; } });
        if (best == null || bs < 0.35) return { f: f, text: null, score: bs };
        /* a paragraph Word split in two in an older file: take its neighbour too when that brings it closer */
        var t = P[best], n2 = P[best + 1] ? t + ' ' + P[best + 1] : null;
        if (n2 && likeness(target, bag(n2)) > bs + 0.05) t = n2;
        return { f: f, text: t, score: bs };
      });
    });
    if (seq !== histRun.seq) return;
    var V = got.filter(function (g) { return g && !g.err; });
    V.push({ f: { Name: D.name || 'This document', where: 'Open in Word now', stage: 'now', mod: new Date().toISOString(), now: true }, text: para, score: 1 });
    var mode = store().histMode || 'chg';
    function draw() {
      var prev = null, shown = 0;
      var h = '<div class="tabs"><button type="button" data-m="chg"' + (mode === 'chg' ? ' class="on"' : '') + '>What changed</button><button type="button" data-m="plain"' + (mode === 'plain' ? ' class="on"' : '') + '>As written</button><button type="button" data-m="first"' + (mode === 'first' ? ' class="on"' : '') + '>First vs now</button></div>';
      var first = V.filter(function (v) { return v.text; })[0];
      if (mode === 'first') {
        h += first && first !== V[V.length - 1] ? '<div class="hit"><div class="meta"><b>' + esc(first.f.stage) + '</b><span>' + esc(first.f.where) + '</span><span>→ now</span></div><div class="txt" dir="auto">' + diffHtml(wdiff(first.text, para)) + '</div></div>' : '<p class="mut">Only this document has the paragraph.</p>';
      } else {
        V.forEach(function (v) {
          var f = v.f, meta = '<div class="meta"><span class="tag stg">' + esc(f.stage) + '</span><b>' + esc(shortT(f.where || '', 60)) + '</b><span>' + esc(f.now ? '' : fmtTime(f.mod)) + '</span>' + (f.path ? '<a target="_blank" rel="noopener" href="' + esc(SITE + encodeURI(f.path) + '?web=1') + '" title="' + esc(f.Name) + '">open ↗</a>' : '') + '</div>';
          if (!v.text) { h += '<div class="hit gone">' + meta + '<div class="mut">This paragraph is not in ' + esc(f.Name) + '.</div></div>'; return; }
          var body, tag = '';
          if (mode === 'chg' && prev) { var ops = wdiff(prev, v.text), n = diffCount(ops); body = n ? diffHtml(ops) : hebSpan(v.text); tag = n ? '<span class="tag fix">' + n + ' word' + (n === 1 ? '' : 's') + ' changed</span>' : '<span class="tag ok">no change</span>'; }
          else body = markIn(v.text, pick);
          h += '<div class="hit' + (f.now ? ' now' : '') + '">' + meta.replace('</div>', tag + '</div>') + '<div class="txt" dir="auto">' + body + '</div></div>';
          prev = v.text; shown++;
        });
      }
      h += '<p class="mut">' + V.length + ' versions: the stage folders of ' + esc(D.amud) + ', oldest stage first, as each file reads with its tracked changes accepted.</p>';
      b.innerHTML = h;
      $$('.tabs button', b).forEach(function (x) { x.addEventListener('click', function () { mode = x.dataset.m; save('histMode', mode); draw(); }); });
    }
    draw();
  }

  /* ---------- MY DESK in the pane (the site's own desk, live), its hand-in form, the next amud ---------- */
  var deskP = null, deskInfoP = null;
  function deskMount() {
    if (deskP) return deskP;
    deskP = (async function () {
      await token('sp', false);
      siteSetup();
      var box = BOX.desk || (BOX.desk = el('div', 'wa-desk'));
      if (!box.parentNode) hold.appendChild(box);
      if (!box._cw) { box._cw = 1; box.addEventListener('click', deskClick, true); }   /* 1.2.0: Open on a sheet opens my copy */
      var host = el('div'); box.innerHTML = ''; box.appendChild(host);
      if (TEST && TEST.deskMount) await TEST.deskMount(host); else await MDYDesk.mount(host);
      return host;
    })();
    deskP['catch'](function () { deskP = null; });
    return deskP;
  }
  /* the desk's folders (deadlines) and sheets (amudim), once it has drawn */
  function deskRead(root) {
    var out = [], who = '';
    $$('.dkdesk h3.dkwhoh, .dkdesk section.dkfolder', root).forEach(function (n) {
      if (n.tagName === 'H3') { who = n.textContent.replace(/^Also on your desk:\s*/, '').trim(); return; }
      if (n.classList.contains('dkgfx') || n.classList.contains('dkgp')) return;
      var t = n.querySelector('.dktabt'), due = n.querySelector('.dkdue');
      var F = { who: who, title: t ? t.textContent.trim() : '', due: due ? due.textContent.trim() : '', sheets: [] };
      $$('article.dksheet', n).forEach(function (s) {
        var am = s.querySelector('.dkam'), sg = s.querySelector('.dkstage'), dl = s.querySelector('.dkdl');
        F.sheets.push({ el: s, id: s.getAttribute('data-id') || '', amud: am ? am.textContent.trim() : '', stage: sg ? sg.textContent.replace(/\s*▾\s*$/, '').trim() : '', later: s.classList.contains('later'), due: dl ? dl.textContent.trim() : '' });
      });
      out.push(F);
    });
    return out;
  }
  function deskInfo(fresh) {
    if (deskInfoP && !fresh) return deskInfoP;
    deskInfoP = deskMount().then(function (host) {
      return new Promise(function (ok, no) {
        var n = 0, seen = -1, still = 0;
        (function look() {
          var drawn = host.querySelector('.dkdesk section.dkfolder, .dkdesk .dkclear');
          if (!drawn) { if (n++ < 120) return setTimeout(look, 400); return no(new Error('My Desk did not open')); }
          var c = host.querySelectorAll('article.dksheet').length;
          if (c !== seen) { seen = c; still = 0; } else still++;
          if (still < 3 && n++ < 140) return setTimeout(look, 400);
          ok(deskRead(host));
        })();
      });
    });
    deskInfoP['catch'](function () { deskInfoP = null; });
    return deskInfoP;
  }
  function findSheet(F, a) {
    for (var i = 0; i < F.length; i++) for (var k = 0; k < F[i].sheets.length; k++) if (sameAmud(F[i].sheets[k].amud, a)) return { f: F[i], s: F[i].sheets[k], i: k };
    return null;
  }
  function nextSheet(F, a) {
    var h = a ? findSheet(F, a) : null, pick = null;
    if (h) { var L = h.f.sheets; for (var k = h.i + 1; k < L.length && !pick; k++) if (!L[k].later) pick = { f: h.f, s: L[k] }; }
    if (!pick) F.forEach(function (f) { if (/also on your desk/i.test(f.who)) return; f.sheets.forEach(function (s) { if (!pick && !s.later && !(a && sameAmud(s.amud, a))) pick = { f: f, s: s }; }); });
    return pick;
  }
  TOOLS.desk = async function (arg) {
    var b = card('My Desk', '<a class="x lnk" target="_blank" rel="noopener" href="' + esc(SITE + '/SitePages/My-Desk.aspx') + '">Open on the site ↗</a>');
    if (!(await need(['sp'], b, function () { open('desk', arg); }))) return;
    var box = BOX.desk || (BOX.desk = el('div', 'wa-desk'));
    if (!box.firstChild) box.innerHTML = '<p class="mut" style="padding:10px"><span class="spin"></span> Opening your desk…</p>';
    b.parentNode.replaceChild(box, b);
    try { await deskMount(); } catch (e) { box.innerHTML = '<p class="mut" style="padding:10px">My Desk did not open (' + esc(e.message || e) + ').</p>'; deskP = null; return; }
    if (arg === 'sheet' && S.doc && S.doc.amud) deskInfo().then(function (F) { var h = findSheet(F, S.doc.amud); if (h) flash(h.s.el); });
  };
  function flash(n) {
    var p = n.closest('details'); if (p) p.open = true;
    n.scrollIntoView({ block: 'center', behavior: 'smooth' });
    n.style.outline = '4px solid #d6aa47'; n.style.outlineOffset = '3px';
    setTimeout(function () { n.style.outline = ''; n.style.outlineOffset = ''; }, 4000);
  }
  /* the amud bar: stage and deadline from the desk, Submit, Next amud */
  function drawBar(info) {
    var bar = $('#waBar'); if (!bar) return;
    if (info == null && S.doc && S.doc.amud && !spOk) info = 'out';
    var D = S.doc || {}, s = info && info.s, f = info && info.f;
    var line = D.amud ? (s ? '<b>' + esc(s.stage || '') + '</b>' + (s.due || f.due ? ' · ' + esc(s.due || f.due) : '') + (f.title ? ' · ' + esc(shortT(f.title, 40)) : '') : (info === false ? 'Not on your desk' : info === 'out' ? 'Sign in to see its stage and deadline' : '<span class="spin"></span> reading your desk…')) : 'Open an amud’s file to see its stage and deadline';
    bar.innerHTML = '<div class="ab-l" title="' + esc(s ? s.stage + ' · ' + (s.due || f.due || '') + ' · ' + (f.title || '') : '') + '">' + line + '</div><div class="ab-b">' +
      '<button type="button" data-a="desk" title="My Desk in the pane (Ctrl+Alt+Shift+D)">Desk</button>' +
      (D.amud ? '<button type="button" data-a="submit" title="Hand this amud in through My Desk (Ctrl+Alt+Shift+U)">Submit</button>' : '') +
      '<button type="button" data-a="next" title="Open the next amud on your desk (Ctrl+Alt+Shift+N)"' + (S.nextHot ? ' class="hot"' : '') + '>Next ›</button></div>';
    $$('button', bar).forEach(function (x) { x.addEventListener('click', function () { act(x.dataset.a); }); });
  }
  var spOk = false;   /* signed in to the site (silently or by Sign in) */
  function barRefresh(fresh) {
    if (!S.doc || !S.doc.amud) { drawBar(null); return; }
    if (!spOk) { drawBar('out'); return; }
    drawBar(undefined);
    deskInfo(fresh).then(function (F) { var h = findSheet(F, S.doc.amud); S.sheet = h; drawBar(h || false); }, function () { drawBar(false); });
  }
  async function nextAmud() {
    if (!(await signedOrAsk('next'))) return;
    status('Looking at your desk…', false, 0);
    var F; try { F = await deskInfo(true); } catch (e) { status('My Desk did not open (' + (e.message || e) + ').', true); return; }
    var n = nextSheet(F, S.doc && S.doc.amud);
    if (!n) { status('Nothing else is on your desk now.', false, 8000); return; }
    var link = n.s.el.querySelector('a[href*="Open-Amud"], a[href*="sourcedoc="], a[href$=".docx"], a[href*=".docx?"]');
    var url = link ? link.href : SITE + '/' + (C.openAmudPage || 'SitePages/Open-Amud.aspx') + '?amud=' + encodeURIComponent(n.s.amud);
    S.nextHot = false; drawBar(S.sheet || null);
    /* 1.2.0: my own copy of it, on my shelf (Settings can switch this off) */
    if (pref('copyOpen')) { var src = link ? await linkFile(link.getAttribute('href')) : null; return openAsCopy(n.s.amud, src); }
    status('Opening ' + n.s.amud + (n.s.stage ? ' (' + n.s.stage + ')' : '') + '…', false, 8000);
    window.open(url, '_blank', 'noopener');
  }
  async function signedOrAsk(k) {
    try { await token('sp', false); return true; }
    catch (e) { open('signin', k); return false; }
  }
  TOOLS.signin = function (k) {
    var b = card('Sign in');
    need(['sp'], b, function () { act(k); });
  };

  /* the document's own bytes, as Word has it now */
  function docBytes() {
    if (TEST) return Promise.resolve(TEST.fileBytes());
    return new Promise(function (ok, no) {
      Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, function (ar) {
        if (ar.status === Office.AsyncResultStatus.Failed) return no(new Error(ar.error && ar.error.message || 'Word did not give the file'));
        var f = ar.value, n = f.sliceCount, parts = [];
        (function next(i) {
          f.getSliceAsync(i, function (sr) {
            if (sr.status === Office.AsyncResultStatus.Failed) { try { f.closeAsync(); } catch (e) { } return no(new Error(sr.error && sr.error.message || 'Word stopped giving the file')); }
            parts[i] = new Uint8Array(sr.value.data);
            if (i + 1 < n) return next(i + 1);
            try { f.closeAsync(); } catch (e) { }
            var len = parts.reduce(function (a, p) { return a + p.length; }, 0), out = new Uint8Array(len), at = 0;
            parts.forEach(function (p) { out.set(p, at); at += p.length; });
            ok(out.buffer);
          });
        })(0);
      });
    });
  }

  /* ---------- the Hebrew guard (the Editing Workshop's, space_lint.py HEB_TAIL_SPLIT): Word for the web saves a nikkud mark
     or a closing bracket of a Hebrew word as a run of its own; the copy handed in is repaired, nothing else changes ---------- */
  var GMARKS = /^[\u0591-\u05BD\u05BF\u05C1\u05C2\u05C4\u05C5\u05C7]+$/;
  function xunesc(s) { return s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, function (m, g) { if (g[0] === '#') return String.fromCodePoint(g[1] === 'x' || g[1] === 'X' ? parseInt(g.slice(2), 16) : parseInt(g.slice(1), 10)); return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[g.toLowerCase()]; }); }
  function gcnt(s, c) { return s.split(c).length - 1; }
  function xparse(xml) {
    var re = /<(\/?)([A-Za-z_][\w.\-]*(?::[\w.\-]+)?)((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>|<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>/g, m, stack = [], els = [], kids = {};
    while ((m = re.exec(xml))) {
      if (!m[2]) continue;
      if (m[1]) { var top = stack.pop(); if (top == null) throw new Error('XML out of balance'); els[top].end = m.index + m[0].length; els[top].innerEnd = m.index; continue; }
      var e = { name: m[2], start: m.index, innerStart: m.index + m[0].length, parent: stack.length ? stack[stack.length - 1] : -1, i: els.length };
      els.push(e); (kids[e.parent] = kids[e.parent] || []).push(e.i);
      if (m[4]) { e.end = e.innerEnd = m.index + m[0].length; e.empty = true; } else stack.push(e.i);
    }
    if (stack.length) throw new Error('XML out of balance');
    return { els: els, kids: kids };
  }
  function runFacts(xml, P, ri) {
    var t = [], del = 0, rtl = false;
    (P.kids[ri] || []).forEach(function (ci) {
      var c = P.els[ci];
      if (c.name === 'w:t') t.push(c); else if (c.name === 'w:delText') del++;
      else if (c.name === 'w:rPr') (P.kids[ci] || []).forEach(function (pi) { var p = P.els[pi]; if (p.name === 'w:rtl' || p.name === 'w:rtlCs') rtl = rtl || !/w:val\s*=\s*["'](0|false|off)["']/.test(xml.slice(p.start, p.innerStart)); });
    });
    return { t: t, del: del, rtl: rtl, text: t.map(function (x) { return xunesc(xml.slice(x.innerStart, x.innerEnd)); }).join('') };
  }
  function guardFind(xml) {
    var P = xparse(xml), out = [];
    Object.keys(P.kids).forEach(function (pk) {
      var sib = P.kids[pk];
      for (var k = 0; k < sib.length; k++) {
        var e = P.els[sib[k]]; if (e.name !== 'w:r') continue;
        var f = runFacts(xml, P, e.i);
        if (f.rtl || f.t.length !== 1 || f.del || !f.text) continue;
        var s = f.text;
        var pv = k > 0 && P.els[sib[k - 1]].name === 'w:r' ? runFacts(xml, P, sib[k - 1]) : null;
        var nx = k + 1 < sib.length && P.els[sib[k + 1]].name === 'w:r' ? runFacts(xml, P, sib[k + 1]) : null;
        var pOk = pv && pv.rtl && pv.t.length && HEB.test(pv.text), nOk = nx && nx.rtl && nx.t.length && HEB.test(nx.text);
        var tg = null, where = null;
        if (pOk && (GMARKS.test(s) || (s === ']' && gcnt(pv.text, '[') > gcnt(pv.text, ']')) || (s === ')' && gcnt(pv.text, '(') > gcnt(pv.text, ')')))) { tg = pv; where = 'end'; }
        if (!tg && nOk && ((s === '(' && gcnt(nx.text, ')') > gcnt(nx.text, '(')) || (s === '[' && gcnt(nx.text, ']') > gcnt(nx.text, '[')))) { tg = nx; where = 'start'; }
        if (!tg) continue;
        out.push({ where: where, run: [e.start, e.end], raw: xml.slice(f.t[0].innerStart, f.t[0].innerEnd), tgT: where === 'end' ? tg.t[tg.t.length - 1] : tg.t[0] });
      }
    });
    return out;
  }
  function guardRepair(xml) {
    var hits = guardFind(xml), ed = [];
    hits.forEach(function (h) {
      var t = h.tgT, op = xml.slice(t.start, t.innerStart), nop = /xml:space\s*=/.test(op) ? op : op.replace(/^<w:t/, '<w:t xml:space="preserve"');
      if (t.empty) ed.push({ a: t.start, b: t.end, s: nop.replace(/\s*\/>$/, '>') + h.raw + '</w:t>' });
      else if (h.where === 'end') { ed.push({ a: t.start, b: t.innerStart, s: nop }); ed.push({ a: t.innerEnd, b: t.innerEnd, s: h.raw }); }
      else ed.push({ a: t.start, b: t.innerStart, s: nop + h.raw });
      ed.push({ a: h.run[0], b: h.run[1], s: '' });
    });
    ed.sort(function (x, y) { return y.a - x.a || y.b - x.b; });
    var out = xml; ed.forEach(function (e) { out = out.slice(0, e.a) + e.s + out.slice(e.b); });
    return { xml: out, n: hits.length };
  }
  function allText(xml) { var a = [], re = /<w:(t|delText)(?:\s[^>]*)?>([\s\S]*?)<\/w:\1>/g, m; while ((m = re.exec(xml))) a.push(xunesc(m[2])); return a.join(''); }
  function tagCount(xml) { var c = {}; ['w:p', 'w:ins', 'w:del', 'w:commentRangeStart', 'w:footnoteReference', 'w:footnote', 'w:tbl', 'w:drawing'].forEach(function (t) { c[t] = (xml.match(new RegExp('<' + t + '[ >/]', 'g')) || []).length; }); return c; }
  /* the repaired file and how many splits, or null when there is nothing to repair (or the repair could not be proved) */
  async function guardBytes(buf) {
    if (!window.JSZip) return null;
    var z = await JSZip.loadAsync(buf), n = 0, names = ['word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml'];
    for (var i = 0; i < names.length; i++) {
      var f = z.file(names[i]); if (!f) continue;
      var x0 = await f.async('string'), r = guardRepair(x0); if (!r.n) continue;
      if (allText(x0) !== allText(r.xml) || guardFind(r.xml).length) return null;
      var c0 = tagCount(x0), c1 = tagCount(r.xml); if (Object.keys(c0).some(function (t) { return c0[t] !== c1[t]; })) return null;
      z.file(names[i], r.xml); n += r.n;
    }
    if (!n) return null;
    return { buf: await z.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' }), n: n };
  }

  /* ---------- SUBMIT: My Desk's hand-in form in the pane, with this amud and this document filled in ---------- */
  var DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  async function submitDoc() {
    var D = S.doc || {};
    if (!D.amud) { status('This document’s name does not say which amud it is, so hand it in from My Desk.', true, 8000); open('desk'); return; }
    if (!(await signedOrAsk('submit'))) return;
    open('desk');
    status('Reading the document from Word…', false, 0);
    var buf;
    try { buf = await docBytes(); } catch (e) { status('Word did not give the document (' + (e.message || e) + '). Hand it in on My Desk by hand.', true, 12000); return; }
    var fixed = null; try { fixed = await guardBytes(buf); } catch (e) { fixed = null; }
    if (fixed) buf = fixed.buf;
    status('My Desk: filling in ' + D.amud + '…', false, 0);
    await deskMount().catch(function () { });
    deskFill(buf, D.name || (D.amud + '.docx'), D.amud, function (err, sent) {
      if (err) { status('Fill in My Desk by hand: ' + err + '.', true, 15000); return; }
      if (!sent) { status('Check the stage and the name, add a note, and press Send.' + (fixed ? ' (The Hebrew guard repaired ' + fixed.n + ' split nikkud mark' + (fixed.n === 1 ? '' : 's') + ' in the copy handed in.)' : ''), false, 20000); return; }
      S.nextHot = true; deskInfoP = null; barRefresh(true);
      if (inCopies(D.path)) markSent(D.name, sent);
      status('Handed in: ' + sent + '. Next › opens the next amud on your desk.', false, 20000);
    });
  }
  function deskFill(buf, name, label, done) {
    var want = parseAmud(label), n = 0, triedAll = false, d = BOX.desk || document;
    function opt(sel) { return [].filter.call(sel.options, function (o) { return o.value && sameAmud(String(o.textContent).trim(), want); })[0]; }
    (function step() {
      var sel = d.querySelector('#dkAmud');
      if (!sel) { if (n++ < 120) return setTimeout(step, 250); return done('My Desk did not open'); }
      var o = opt(sel);
      if (!o) {
        var all = d.querySelector('input.dkall');
        if (all && !all.checked && !triedAll) { triedAll = true; all.click(); }
        if (n++ < 60) return setTimeout(step, 250); return done(label + ' is not in the desk’s hand-in list');
      }
      if (sel.value !== o.value) { sel.value = o.value; sel.dispatchEvent(new Event('change', { bubbles: true })); sel.dispatchEvent(new Event('input', { bubbles: true })); }
      var k = 0;
      (function fileStep() {
        var fin = d.querySelector('input.dkfin');
        if (!fin) { if (k++ < 60) return setTimeout(fileStep, 250); return done('the desk’s file box did not appear'); }
        try { var file = new File([buf], name, { type: DOCX }), dt = new DataTransfer(); dt.items.add(file); fin.files = dt.files; fin.dispatchEvent(new Event('change', { bubbles: true })); }
        catch (e) { return done('this Word would not pass the file across'); }
        var form = d.querySelector('.dkform'); if (form) form.scrollIntoView({ block: 'start', behavior: 'smooth' });
        done(null, null);
        var w = 0, t = setInterval(function () {
          var ok = d.querySelector('.dkdone');
          if (ok) { clearInterval(t); var bb = ok.querySelector('p b'); done(null, bb ? bb.textContent : name); }
          else if (++w > 1800) clearInterval(t);
        }, 1000);
      })();
    })();
  }

  /* ---------- COMMENTS in this document (WordApi 1.4) ---------- */
  TOOLS.notes = async function () {
    var b = card('Comments in this document');
    var can = false; try { can = TEST ? !!TEST.comments : Office.context.requirements.isSetSupported('WordApi', '1.4'); } catch (e) { }
    if (!can) { b.innerHTML = '<p class="mut">This version of Word does not let an add-in read comments. Use Review › Comments.</p>'; return; }
    b.innerHTML = '<p class="mut"><span class="spin"></span> Reading the comments…</p>';
    var L;
    try {
      L = await run(async function (ctx) {
        var cs = ctx.document.body.getComments(); cs.load('items/id,items/content,items/authorName,items/creationDate,items/resolved,items/replies/items/content,items/replies/items/authorName');
        await ctx.sync();
        var rs = cs.items.map(function (c) { var r = c.getRange(); r.load('text'); return r; });
        await ctx.sync();
        return cs.items.map(function (c, i) { return { id: c.id, text: c.content, who: c.authorName, at: c.creationDate, done: c.resolved, on: clean(rs[i].text), replies: (c.replies && c.replies.items || []).map(function (r) { return { who: r.authorName, text: r.content }; }) }; });
      });
    } catch (e) { b.innerHTML = '<p class="mut">Word did not give the comments (' + esc(e.message || e) + ').</p>'; return; }
    var show = store().cmShow || 'open';
    function draw() {
      var list = L.filter(function (c) { return show === 'all' || !c.done; });
      b.innerHTML = '<div class="tabs"><button type="button" data-s="open"' + (show === 'open' ? ' class="on"' : '') + '>Open (' + L.filter(function (c) { return !c.done; }).length + ')</button><button type="button" data-s="all"' + (show === 'all' ? ' class="on"' : '') + '>All (' + L.length + ')</button></div>' +
        (list.length ? list.map(function (c, i) {
          return '<div class="hit click" data-id="' + esc(c.id) + '"><div class="meta"><b>' + esc(c.who || '') + '</b><span>' + esc(c.at && new Date(c.at).getFullYear() > 2000 ? fmtTime(c.at) : '') + '</span>' + (c.done ? '<span class="tag ok">resolved</span>' : '') + '</div>' + (c.on ? '<div class="mut" dir="auto">on “' + hebSpan(shortT(c.on, 90)) + '”</div>' : '') + '<div class="txt" dir="auto">' + hebSpan(c.text) + '</div>' +
            c.replies.map(function (r) { return '<div class="rep" dir="auto"><b>' + esc(r.who || '') + ':</b> ' + hebSpan(r.text) + '</div>'; }).join('') + '</div>';
        }).join('') : '<p class="mut">No ' + (show === 'open' ? 'open ' : '') + 'comments.</p>');
      $$('.tabs button', b).forEach(function (x) { x.addEventListener('click', function () { show = x.dataset.s; save('cmShow', show); draw(); }); });
      $$('.hit[data-id]', b).forEach(function (h) { h.addEventListener('click', function () { var id = h.dataset.id; run(async function (ctx) { var cs = ctx.document.body.getComments(); cs.load('items/id'); await ctx.sync(); var c = cs.items.filter(function (x) { return x.id === id; })[0]; if (c) { c.getRange().select(); await ctx.sync(); } }).then(null, function (e) { status(e.message || String(e), true); }); }); });
    }
    draw();
  };

  /* ======================================================================================================================
     1.2.0 (YB 21 Dec 2026: "when i open an amud on my desk it should automatical open a copy like the workshop on the site, and
     save it to my shelf" ... "this should be an option whenever someone opens an online version to create a copy and put on the
     shelf"): the site Editing Workshop's working copies, from Word.
     Each editor's copies live in Shared Documents › Claude › Workshop copies › <their folder> (only they and the site owners can open it),
     with shelf.json beside them ({items:{name:{src,srcMod,made,amud,sent}}}), exactly as the site's workshop keeps them, so the
     same copy shows on the site's shelf and here. A copy keeps the original's name, so My Desk's own hand-in form names and files
     it as usual. The original is never written.
       Open Amud on the desk in the pane, and Next ›   make (or reuse) my copy of the amud's latest file and open it
       the banner on an original                        "Make my copy": the same, for the document that is open
       My shelf                                         every copy: open, delete (to the site's Recycle bin), handed in or not
     ====================================================================================================================== */
  var COPIES = '/Shared Documents/Claude/Workshop copies', SHELF_FILE = 'shelf.json';
  /* site user id -> the editor's folder (both sign-ins of each person), the same table as the site's mdy-editshop.js */
  var COPY_FOLDER = { 11: "R' Bressler", 31: "R' Bressler", 28: "R' Waldman", 95: "R' Waldman", 19: "R' Goodman", 96: "R' Goodman", 18: "R' Muller", 97: "R' Muller",
    23: "R' Ochs", 90: "R' Ochs", 83: "R' Rosenfeld", 53: "R' Rosenfeld", 22: "R' Langer", 88: "R' Langer", 16: "R' Spetner", 91: "R' Spetner",
    21: "R' Prager", 92: "R' Prager", 20: "R' Shonek", 93: "R' Shonek", 40: "R' Revah", 98: "R' Revah", 50: 'Mrs. Mayer', 105: 'Mrs. Mayer',
    45: "R' Schneider", 13: "R' Greenes", 89: "R' Greenes", 30: "R' Szimonowitz" };
  var FSEL = '?$select=Name,ServerRelativeUrl,UniqueId,TimeLastModified,Length';
  var meP = null;
  function me() {
    if (!meP) {
      meP = sp('/_api/web/currentuser?$select=Id,Title,Email').then(function (u) {
        var nm = COPY_FOLDER[u.Id];
        return { id: u.Id, title: u.Title, email: u.Email, folder: nm ? COPIES + '/' + nm : null, folderName: nm || '' };
      });
      meP['catch'](function () { meP = null; });
    }
    return meP;
  }
  function inCopies(p) { return String(p || '').toLowerCase().indexOf(COPIES.toLowerCase() + '/') === 0; }
  function sq(p) { return encodeURIComponent(p).replace(/'/g, "''"); }
  async function fileMeta(path) { return sp(fileApi(path) + FSEL); }
  async function copyFiles(folder) {
    var d = await sp(folderApi(folder) + '/Files' + FSEL);
    return (d.value || []).filter(function (x) { return /\.docx$/i.test(x.Name) && !/^~/.test(x.Name); });
  }
  /* the shelf file; a missing file is an empty shelf, any other failure stops (so a write never drops the others' entries) */
  async function shelfRead(folder) {
    try {
      var r = await sp(fileApi(folder + '/' + SHELF_FILE) + '/$value', { raw: true }), o = null;
      try { o = JSON.parse(await r.text()); } catch (e) { o = null; }
      return o && o.items ? o : { v: 1, items: {} };
    } catch (e) {
      var d = await sp(folderApi(folder) + "/Files?$select=Name&$filter=Name eq '" + SHELF_FILE + "'");
      if (!(d.value || []).length) return { v: 1, items: {} };
      throw e;
    }
  }
  async function shelfPut(folder, fn) {
    var o = await shelfRead(folder);
    fn(o.items); o.v = 1;
    await sp(folderApi(folder) + "/Files/AddUsingPath(decodedurl='" + sq(SHELF_FILE) + "',overwrite=true)", { method: 'POST', headers: { 'Content-Type': 'application/octet-stream' }, body: JSON.stringify(o, null, 1) });
    return o;
  }
  async function copyTo(from, to, over) {
    try { await sp(fileApi(from) + "/copyTo(strNewUrl='" + sq(to) + "',bOverWrite=" + (over ? 'true' : 'false') + ')', { method: 'POST' }); }
    catch (e) { throw new Error(e.status === 403 ? 'your account cannot write to your copies folder' : 'the copy failed (' + (e.status || e.message || e) + ')'); }
  }

  /* the amud's latest file, read and ordered as the site's Open Amud page does (later stage first, the right part, the longer
     name, the newest save) */
  var WX_STAGES = [
    [/^writers\//i, 10, 'Writer'], [/^editors\/(chaim levy|claude)/i, 20, 'AI edit'], [/^editors\/r' muller/i, 40, 'Content edit'], [/^editors\//i, 30, 'First edit'],
    [/^mevakrim\/r' kramer/i, 60, 'R’ Kramer'], [/^mevakrim\/claude/i, 12, 'AI check'], [/^mevakrim\//i, 50, 'Mevaker'], [/^proofreading\/r' waldman/i, 70, 'Overseeing edit'],
    [/^proofreading\/ready/i, 75, 'Ready for proofreader'], [/^proofreading\/claude/i, 15, 'AI proofread'], [/^proofreading\//i, 80, 'Proofread'], [/^final editing\/claude/i, 14, 'AI check'], [/^final editing\/r' (waldman|bressler)/i, 72, 'Final edit'], [/^final editing\//i, 74, 'Mevaker review'],
    [/^final(\/|$)/i, 90, 'Final']
  ];
  var WX_STAGE_DIRS = { writers: 1, editors: 1, mevakrim: 1, proofreading: 1, 'final editing': 1, final: 1 };
  var WX_SKIP_DIR = /^(\.|_|forms$|graphics$|source texts?$|reports$|archive)/i;
  function wxStageOf(rel) {
    for (var i = 0; i < WX_STAGES.length; i++) if (WX_STAGES[i][0].test(rel + '/')) return { rank: WX_STAGES[i][1], label: WX_STAGES[i][2] };
    return { rank: 5, label: rel.split('/')[0] };
  }
  var treeC = {};
  function masTree(mUrl) {
    var c = treeC[mUrl]; if (c && Date.now() - c.at < 120000) return c.p;
    var p = (async function () {
      var out = [];
      async function walk(url, rel, depth) {
        var f; try { f = await sp(folderApi(url) + '?$expand=Files,Folders&$select=Folders/Name,Folders/ServerRelativeUrl,Files/Name,Files/ServerRelativeUrl,Files/UniqueId,Files/TimeLastModified,Files/Length'); } catch (e) { return; }
        (f.Files || []).forEach(function (x) {
          if (!/\.docx$/i.test(x.Name) || /^~/.test(x.Name)) return;
          var q = parseName(x.Name); if (!q) return;
          x.rel = rel; x.st = wxStageOf(rel); x.p = q; out.push(x);
        });
        if (depth >= 3) return;
        var subs = (f.Folders || []).filter(function (d) { return !WX_SKIP_DIR.test(d.Name) && (depth > 0 || WX_STAGE_DIRS[d.Name.toLowerCase()]); });
        await pool(subs, 6, function (d) { return walk(d.ServerRelativeUrl, rel ? rel + '/' + d.Name : d.Name, depth + 1); });
      }
      await walk(mUrl, '', 0);
      return out;
    })();
    treeC[mUrl] = { at: Date.now(), p: p };
    p['catch'](function () { delete treeC[mUrl]; });
    return p;
  }
  function wxChain(n) { return String(n).replace(/\.[^.]+$/, '').split(/[_ .]+/).length; }
  async function latestFile(label) {
    var a = parseAmud(label); if (!a) return null;
    var F = await masFolder(a.mas); if (!F) throw new Error('there is no folder for ' + a.mas + ' in the library');
    var files = (await masTree(F.ServerRelativeUrl)).filter(function (x) { return x.p.daf === a.daf && x.p.side === a.side && (!a.part || !x.p.part || x.p.part === a.part); });
    files.sort(function (x, y) {
      return y.st.rank - x.st.rank || ((y.p.part === a.part) - (x.p.part === a.part)) || wxChain(y.Name) - wxChain(x.Name) || String(y.TimeLastModified).localeCompare(String(x.TimeLastModified));
    });
    return files[0] || null;
  }
  /* a desk link -> the file it opens (a direct file, or Doc.aspx?sourcedoc={id}); null = the amud's latest file */
  async function linkFile(h) {
    h = String(h || '');
    var m = /sourcedoc=(?:%7B|\{)([0-9a-f\-]{36})/i.exec(h);
    if (m) return sp("/_api/web/GetFileById('" + m[1] + "')" + FSEL)['catch'](function () { return null; });
    if (/\.docx(\?|#|$)/i.test(h)) { var p = ''; try { p = decodeURIComponent(new URL(h, SITE).pathname); } catch (e) { return null; } return fileMeta(p)['catch'](function () { return null; }); }
    return null;
  }

  /* a small choice in the pane */
  function choose(title, msg, opts) {
    return new Promise(function (ok) {
      S.tool = null; drawActs(); parkAll('');
      var b = card(title);
      b.innerHTML = '<p></p><div class="row"></div>';
      $('p', b).textContent = msg;
      opts.forEach(function (o, i) { var x = el('button', 'btn' + (i ? '' : ' pri'), esc(o[1])); x.type = 'button'; x.addEventListener('click', function () { ok(o[0]); }); $('.row', b).appendChild(x); });
    });
  }
  /* make (or reuse) my copy of src, put it on my shelf; {file, how: 'new'|'kept', folder} or {none} (no copies folder) */
  async function makeCopy(src, label) {
    var u = await me();
    if (!u.folder) return { none: true };
    var target = u.folder + '/' + src.Name, have = null;
    try { have = await fileMeta(target); } catch (e) { have = null; }
    var sh = await shelfRead(u.folder), e0 = sh.items[src.Name], how = 'kept';
    if (!have) {
      try { await copyTo(src.ServerRelativeUrl, target, false); how = 'new'; }
      catch (e) { try { have = await fileMeta(target); } catch (x) { throw e; } }
    } else if (e0 && e0.src === src.ServerRelativeUrl && e0.srcMod && new Date(src.TimeLastModified) > new Date(e0.srcMod)) {
      var k = await choose('Your copy of ' + (label || src.Name), 'The original changed since you made your copy (it was saved ' + fmtTime(src.TimeLastModified) + ').', [['keep', 'Keep working on my copy'], ['fresh', 'Start a new copy from the latest file']]);
      if (k === 'fresh') { await copyTo(src.ServerRelativeUrl, target, true); how = 'new'; }
    }
    await shelfPut(u.folder, function (it) {
      var x = it[src.Name] || {};
      if (how === 'new') x = { src: src.ServerRelativeUrl, srcMod: src.TimeLastModified, made: new Date().toISOString() };
      if (label) x.amud = label;
      it[src.Name] = x;
    });
    return { file: await fileMeta(target), how: how, folder: u.folder };
  }
  function docLink(f) { return SITE + '/_layouts/15/Doc.aspx?sourcedoc=%7B' + String(f.UniqueId).replace(/[{}]/g, '') + '%7D&action=edit'; }
  function wordLink(f) { return 'ms-word:ofe|u|' + SITE + encodeURI(f.ServerRelativeUrl); }
  function onWeb() { var p = platform(); return !p || /online/i.test(p); }
  /* open a file: Word for the web in a new tab (in Word on the web), else the Word app; the card keeps both links */
  function openFile(f, label, how) {
    var u = onWeb() ? docLink(f) : wordLink(f);
    try { window.open(u, '_blank', 'noopener'); } catch (e) { }
    S.tool = 'shelf'; drawActs(); parkAll('');
    var c = inCopies(f.ServerRelativeUrl), b = card(c ? 'Your copy' + (label ? ' of ' + label : '') : 'Opening ' + (label || f.Name));
    b.innerHTML = '<p>' + (c ? (how === 'new' ? 'Your own copy is made and on your shelf. ' : 'This copy is on your shelf. ') + 'The original stays as it was.' : 'This is the amud’s own file.') + '</p>' +
      '<p class="mut">' + esc(f.Name) + '</p>' +
      '<p class="mut">It opens in a new ' + (onWeb() ? 'tab' : 'window') + '. If nothing opened, use a link:</p>' +
      '<div class="row"><a class="btn pri" target="_blank" rel="noopener" href="' + esc(docLink(f)) + '">Open in the browser</a><a class="btn" href="' + esc(wordLink(f)) + '">Open in the Word app</a></div>' +
      (c ? '<p class="mut">When you are done, <b>Submit</b> (in the bar) hands your copy in through My Desk, as from the site’s Editing Workshop.</p><div class="row"><button class="btn" type="button" data-k="shelf">My shelf</button></div>' : '');
    var s = $('[data-k=shelf]', b); if (s) s.addEventListener('click', function () { open('shelf'); });
  }
  async function openAsCopy(label, src) {
    if (!(await signedOrAsk('desk'))) return;
    status('Finding ' + (label || 'the file') + '…', false, 0);
    try { if (!src) src = await latestFile(label); }
    catch (e) { status('Could not look up ' + label + ' (' + (e.message || e) + ').', true, 12000); return; }
    if (!src) { status('There is no Word file for ' + label + ' yet.', true, 10000); return; }
    if (inCopies(src.ServerRelativeUrl)) { status(''); openFile(src, label, 'kept'); return; }
    status('Making your copy of ' + (label || src.Name) + '…', false, 0);
    var r;
    try { r = await makeCopy(src, label); }
    catch (e) { status('Could not make your copy (' + (e.message || e) + '). Opening the original instead.', true, 15000); openFile(src, label); return; }
    if (r.none) { status('You have no Workshop copies folder yet, so the original opens. Ask R’ Bressler to add you.', true, 15000); openFile(src, label); return; }
    status(r.how === 'new' ? 'Your copy of ' + (label || src.Name) + ' is on your shelf.' : 'Opening your copy from your shelf.', false, 10000);
    openFile(r.file, label, r.how);
    return true;
  }
  /* the desk in the pane: its Open links open my copy */
  function deskClick(e) {
    if (!pref('copyOpen')) return;
    var a = e.target && e.target.closest ? e.target.closest('a[href]') : null; if (!a) return;
    var sh = a.closest('article.dksheet'); if (!sh || a.closest('section.dkgfx, section.dken, section.dkgp')) return;
    var h = a.getAttribute('href') || '';
    if (!/Open-Amud\.aspx|Doc\.aspx\?sourcedoc=|\.docx(\?|#|$)/i.test(h)) return;
    var am = sh.querySelector('.dkam'), label = am ? am.textContent.trim() : '';
    if (!parseAmud(label)) return;
    e.preventDefault(); e.stopPropagation();
    linkFile(h).then(function (src) { openAsCopy(label, src); });
  }
  function markSent(name, sentAs) {
    me().then(function (u) {
      if (!u.folder) return;
      return shelfPut(u.folder, function (it) { var x = it[name] || {}; x.sent = { at: new Date().toISOString(), name: sentAs }; it[name] = x; });
    })['catch'](function () { });
  }

  /* the line above Picked: on an original, the offer to make my copy; on my copy, that it is mine */
  function drawCopy() {
    var box = $('#waCopy'); if (!box) return;
    var D = S.doc || {};
    if (!D.path) { box.innerHTML = ''; return; }
    if (inCopies(D.path)) {
      box.className = 'wa-copy mine';
      box.innerHTML = '<span>✎ <b>Your copy.</b> Only you can see it; the original stays as it was.</span><button type="button" class="lnk" data-k="shelf">My shelf</button>';
    } else {
      var hid = false; try { hid = sessionStorage.getItem('mdyWAnocopy') === D.path; } catch (e) { }
      if (S.copyMade) { box.className = 'wa-copy offer'; box.innerHTML = '<span><b>Your copy is open in its own ' + (onWeb() ? 'tab' : 'window') + '.</b> This one is still the original: close it so you don’t edit the original by mistake.</span><button type="button" class="lnk" data-k="shelf">My shelf</button>'; }
      else if (!pref('copyOffer') || hid || !D.amud) { box.innerHTML = ''; box.className = 'wa-copy'; return; }
      else {
      box.className = 'wa-copy offer';
      box.innerHTML = '<span><b>This is the original.</b> Work on your own copy instead: it goes on your shelf, as in the site’s Editing Workshop.</span>' +
        '<span class="cb"><button type="button" class="btn pri" data-k="mk">Make my copy</button><button type="button" class="lnk" data-k="no">Not now</button></span>';
      }
    }
    $$('[data-k]', box).forEach(function (x) { x.addEventListener('click', function () {
      var k = x.dataset.k;
      if (k === 'shelf') return open('shelf');
      if (k === 'no') { try { sessionStorage.setItem('mdyWAnocopy', D.path); } catch (e) { } drawCopy(); return; }
      if (k === 'mk') { x.disabled = true; fileMeta(D.path).then(function (src) { return openAsCopy(D.amud, src).then(function (ok) { if (ok) { S.copyMade = true; drawCopy(); } }); }, function (e) { status('Could not read this file on the site (' + (e.message || e) + ').', true, 10000); }).then(function () { x.disabled = false; }); }
    }); });
  }

  /* ---------- MY SHELF: my copies ---------- */
  TOOLS.shelf = async function () {
    var b = card('My shelf', '<a class="x lnk" target="_blank" rel="noopener" href="' + esc(SITE + '/SitePages/My-Desk.aspx') + '">On the site ↗</a>');
    if (!(await need(['sp'], b, function () { open('shelf'); }))) return;
    b.innerHTML = '<p class="mut"><span class="spin"></span> Reading your shelf…</p>';
    var u, L, sh;
    try { u = await me(); if (!u.folder) { b.innerHTML = '<p>You have no Workshop copies folder yet. Ask R’ Bressler to add you.</p>'; return; } L = await copyFiles(u.folder); sh = await shelfRead(u.folder); }
    catch (e) { b.innerHTML = '<p class="mut">Your shelf did not open (' + esc(e.message || e) + ').</p>'; return; }
    var D = S.doc || {}, it = sh.items;
    if (!L.length) { b.innerHTML = '<p>Your shelf is empty.</p><p class="mut">Open an amud from your desk (or press Next ›) and your own copy is made and put here. On an original, <b>Make my copy</b> does the same.</p>'; return; }
    L.sort(function (x, y) { return String(y.TimeLastModified).localeCompare(String(x.TimeLastModified)); });
    b.innerHTML = '<p class="mut" style="margin-top:0">Only you can see these. The same shelf as on the site’s My Desk and Editing Workshop.</p>' + L.map(function (f, i) {
      var e = it[f.Name] || {}, now = D.path && D.path.toLowerCase() === f.ServerRelativeUrl.toLowerCase();
      return '<div class="hit' + (now ? ' now' : '') + '" data-i="' + i + '"><div class="meta"><b>' + esc(e.amud || f.Name) + '</b>' + (e.sent ? '<span class="tag ok">handed in ' + esc(fmtTime(e.sent.at)) + '</span>' : '') + (now ? '<span class="tag">open now</span>' : '') + '<span class="chg"></span></div>' +
        '<div class="mut">' + esc(f.Name) + ' · saved ' + esc(fmtTime(f.TimeLastModified)) + (e.made ? ' · made ' + esc(fmtTime(e.made)) : '') + '</div>' +
        '<div class="acts">' + (now ? '' : '<button class="btn pri" type="button" data-k="open">Open</button>') + (now ? '' : '<button class="btn" type="button" data-k="del">Delete</button>') + '</div></div>';
    }).join('');
    $$('.hit', b).forEach(function (h) {
      var f = L[+h.dataset.i], e = it[f.Name] || {};
      var o = $('[data-k=open]', h); if (o) o.addEventListener('click', function () { openFile(f, e.amud, 'kept'); });
      var d = $('[data-k=del]', h);
      if (d) d.addEventListener('click', async function () {
        if (!d.dataset.sure) { d.dataset.sure = '1'; d.textContent = 'Sure? Delete it'; d.classList.add('pri'); setTimeout(function () { if (d.isConnected && d.dataset.sure) { delete d.dataset.sure; d.textContent = 'Delete'; d.classList.remove('pri'); } }, 6000); return; }
        d.disabled = true; d.textContent = 'Deleting…';
        try {
          if (!inCopies(f.ServerRelativeUrl) || f.ServerRelativeUrl.toLowerCase().indexOf(u.folder.toLowerCase() + '/') !== 0) throw new Error('only drafts on your shelf can be deleted');
          await sp(fileApi(f.ServerRelativeUrl) + '/recycle()', { method: 'POST' });
          await shelfPut(u.folder, function (x) { delete x[f.Name]; })['catch'](function () { });
          h.innerHTML = '<p class="mut">Deleted ' + esc(f.Name) + '. The site’s Recycle bin keeps it for 93 days.</p>';
        } catch (er) { d.disabled = false; d.textContent = 'Delete'; delete d.dataset.sure; status('Not deleted: ' + (er.message || er) + '.', true, 10000); }
      });
      /* has the original changed since the copy was made? */
      if (e.src && e.srcMod) fileMeta(e.src).then(function (s) { if (new Date(s.TimeLastModified) > new Date(e.srcMod)) $('.chg', h).innerHTML = '<span class="tag fix" title="Saved ' + esc(fmtTime(s.TimeLastModified)) + '">the original changed since</span>'; }, function () { });
    });
  };

  /* ---------- KEYBOARD: the same keys in the pane and (from the 1.1 manifest) in the document ---------- */
  var KEYS = [
    ['F', 'find', 'Find the picked words in this document'], ['E', 'all', 'Everywhere: every amud of the masechta'], ['G', 'guide', 'Search the Guide (Hebrew without nikkud)'],
    ['M', 'src', 'Sources: the Shtender’s mefarshim on the words'], ['H', 'hist', 'History of this paragraph, stage by stage'], ['L', 'look', 'Look up / Rendered / Check'],
    ['A', 'ai', 'Ask Claude'], ['C', 'cl', 'Chaim Levy’s edits'], ['T', 'sht', 'The Shtender at this amud'], ['D', 'desk', 'My Desk'],
    ['U', 'submit', 'Submit (hand in) this amud'], ['N', 'next', 'Next amud on my desk'], ['K', 'help', 'Help and shortcuts']
  ];
  function act(k) {
    if (k === 'look') return open(lookKind()[0]);
    if (k === 'submit') return submitDoc();
    if (k === 'next') return nextAmud();
    if (k === 'desk') return open('desk', 'sheet');
    if (TOOLS[k]) return open(k);
  }
  function keyDown(e) {
    if (!(e.ctrlKey || e.metaKey) || !e.altKey || !e.shiftKey) return;
    var L = (e.code && /^Key[A-Z]$/.test(e.code) ? e.code.slice(3) : String(e.key || '').toUpperCase());
    var k = KEYS.filter(function (x) { return x[0] === L; })[0];
    if (!k) return;
    e.preventDefault(); e.stopPropagation();
    act(k[1]);
  }
  /* from the document (manifest 1.1: shared runtime + shortcuts.json): read the selection first, then run the tool */
  function wireActions() {
    try {
      if (!window.Office || !Office.actions || !Office.actions.associate) return;
      Office.actions.associate('azgShow', function (ev) { showPane(); done(ev); });
      KEYS.forEach(function (k) {
        Office.actions.associate('azg_' + k[1], function (ev) {
          showPane();
          pickUp(true).then(function () { act(k[1]); }, function () { act(k[1]); });
          done(ev);
        });
      });
    } catch (e) { }
    function done(ev) { try { if (ev && ev.completed) ev.completed(); } catch (x) { } }
  }
  function showPane() { try { if (Office.addin && Office.addin.showAsTaskpane) Office.addin.showAsTaskpane(); } catch (e) { } }

  /* ---------- MORE ---------- */
  TOOLS.more = function () {
    var D = S.doc || {}, b = card('More');
    var L = [
      ['sht', 'Shtender', 'The daf, the Mesivta and every source for ' + (D.amud || 'the amud') + ', here in the pane'],
      ['desk', 'My Desk', 'Your desk, as on the site: deadlines, hand-in, notes'],
      ['shelf', 'My shelf', 'Your own copies of amudim (the site’s Workshop copies): open or delete them'],
      ['notes', 'Comments in this document', 'Every Word comment and reply; click one to go to it'],
      ['note', 'Add it to my notes', 'Your own notes on this amud, kept on this computer'],
      ['fbk', 'Feedback about this', 'Goes to R’ Bressler, with the amud and the phrase filled in'],
      ['acl', 'Ask Chaim Levy (chat) ↗', 'The site’s Ask Chaim Levy page, with what you picked'],
      ['eng', 'English Workshop', 'Dictionaries, grammar cards, the passage check'],
      ['gfx', 'Graphics for this amud ↗', 'Its graphics: ideas, drafts, approvals (Graphics page)'],
      ['dl', 'Deadlines ↗', 'Every deadline, in your own time zone'],
      ['oq', 'Open Questions ↗', 'Ask the team, vote, see what was settled'],
      ['shop', 'Editing Workshop page ↗', 'This amud on the site’s Editing Workshop'],
      ['set', 'Settings', ''], ['help', 'Help and keyboard shortcuts', '']
    ];
    b.innerHTML = L.map(function (x) { return '<div class="hit click" data-k="' + x[0] + '"><b>' + esc(x[1]) + '</b>' + (x[2] ? '<div class="mut">' + esc(x[2]) + '</div>' : '') + '</div>'; }).join('');
    $$('.hit', b).forEach(function (h) { h.addEventListener('click', function () {
      var k = h.dataset.k;
      if (k === 'acl') return window.open(SITE + '/SitePages/Ask-Chaim-Levy.aspx' + (S.pick ? '?q=' + encodeURIComponent(S.pick) : ''), '_blank', 'noopener');
      if (k === 'gfx') return window.open(SITE + '/SitePages/Graphics.aspx' + (D.p ? '?gtab=amud' : ''), '_blank', 'noopener');
      if (k === 'dl') return window.open(SITE + '/SitePages/Deadlines.aspx', '_blank', 'noopener');
      if (k === 'oq') return window.open(SITE + '/SitePages/Open-Questions.aspx', '_blank', 'noopener');
      if (k === 'desk') return open('desk', 'sheet');
      if (k === 'shop') return window.open(SITE + '/SitePages/Editing-Workshop.aspx' + (D.amud ? '?amud=' + encodeURIComponent(D.amud) + (D.path ? '&file=' + encodeURIComponent(D.path) : '') : ''), '_blank', 'noopener');
      if (k === 'eng') return open('ws', '#/workshop/look');
      open(k);
    }); });
  };
  TOOLS.note = function () {
    var k = (S.doc && S.doc.amud) || 'general', all = store().notes || {};
    if (S.pick && S.tool === 'note' && S.noteFrom !== S.pick) { all[k] = (all[k] ? all[k].replace(/\s+$/, '') + '\n\n' : '') + S.pick; save('notes', all); S.noteFrom = S.pick; }
    var b = card('My notes · ' + k);
    b.innerHTML = '<p class="mut" style="margin-top:0">Kept on this computer only. For the team, use a Word comment or Open Questions.</p><textarea rows="12"></textarea><div class="row"><button class="btn" type="button" data-k="cp">Copy</button></div>';
    var ta = $('textarea', b); ta.value = all[k] || '';
    ta.addEventListener('input', function () { var a = store().notes || {}; a[k] = ta.value; save('notes', a); });
    $('[data-k=cp]', b).addEventListener('click', function () { copy(ta.value, this); });
  };
  TOOLS.fbk = function () {
    var b = card('Feedback'), D = S.doc || {}, ph = S.pick || '';
    var cat = ph ? 'AI Improvement' : 'General Feedback';
    b.innerHTML = '<p class="mut" style="margin-top:0">Goes to R’ Bressler only, like the Feedback page. For an AI improvement, say what was wrong and what it should be.</p>' +
      '<div class="fbf"><label>Category<select data-k="cat">' + FB_CATS.map(function (c) { return '<option' + (c === cat ? ' selected' : '') + '>' + esc(c) + '</option>'; }).join('') + '</select></label>' +
      '<label>Amud<input data-k="amud" type="text"></label><label>Phrase<textarea data-k="ph" rows="2" dir="auto"></textarea></label>' +
      '<label>Summary (one line)<input data-k="sum" type="text" maxlength="250" placeholder="What is this about?"></label>' +
      '<label>Details<textarea data-k="det" rows="5" placeholder="What happened, and what should it be?"></textarea></label>' +
      '<label>Urgency<select data-k="urg"><option>Low</option><option selected>Normal</option><option>High</option></select></label>' +
      '<div class="row"><button class="btn pri" type="button" data-k="send">Send feedback</button><span class="mut" data-k="msg"></span></div></div>';
    $('[data-k=amud]', b).value = D.amud || ''; $('[data-k=ph]', b).value = ph;
    $('[data-k=send]', b).addEventListener('click', async function () {
      var btn = this, msg = $('[data-k=msg]', b), v = function (k) { return $('[data-k=' + k + ']', b).value.trim(); };
      var det = v('det'), sum = v('sum'), p = v('ph'), am = v('amud');
      if (!det && !p) { msg.textContent = 'Write a few words under Details first.'; return; }
      if (!(await need(['sp'], msg, null))) return;
      if (!sum) sum = (v('cat') === 'AI Improvement' ? 'AI: ' : '') + (am ? am + ': ' : '') + (p ? '“' + shortT(p.replace(/\s+/g, ' '), 80) + '”' : shortT(det.replace(/\s+/g, ' '), 90));
      var body = { __metadata: { type: 'SP.Data.TeamFeedbackListItem' }, Title: sum.slice(0, 250), Category: v('cat'), Masechta: 'Not specific', Amud: am.slice(0, 250), Urgency: v('urg'), FbStatus: 'New', LoggedOn: new Date().toISOString(),
        Details: (p ? 'Phrase: ' + p + '\n\n' : '') + (det || '(no details)') + '\n\n— Sent from the Editing Workshop in Word' + (D.name ? ' · file: ' + D.name : '') };
      btn.disabled = true; btn.textContent = 'Sending…'; msg.textContent = '';
      try {
        await sp("/_api/web/lists(guid'" + FB_LIST + "')/items", { method: 'POST', headers: { 'Content-Type': 'application/json;odata=verbose' }, body: JSON.stringify(body) });
        b.innerHTML = '<p><b>Thank you. Your feedback was sent.</b></p><p class="mut">It reached R’ Bressler with the amud' + (p ? ' and the phrase' : '') + '. Only he can see it.</p>';
      } catch (e) { btn.disabled = false; btn.textContent = 'Send feedback'; msg.textContent = (e.status === 403 ? 'You cannot add feedback here; use the Feedback page' : (e.message || e)) + '.'; }
    });
  };
  TOOLS.set = function () {
    var b = card('Settings');
    b.innerHTML = '<div class="set"><label><input type="checkbox" data-p="follow"><span><b>Follow my selection.</b> While Find, Everywhere, Look up or Rendered is open, picking new words runs it again.</span></label>' +
      '<label><input type="checkbox" data-p="copyOpen"><span><b>Open my own copy.</b> Opening an amud from the desk here, or Next ›, makes your copy (or reuses it), puts it on your shelf and opens it, as the site’s Editing Workshop does.</span></label>' +
      '<label><input type="checkbox" data-p="copyOffer"><span><b>Offer to make my copy</b> when the document open is an amud’s original file.</span></label>' +
      '<label><input type="checkbox" data-p="clComment"><span><b>Mark Chaim Levy’s edits with a comment</b> (“Chaim Levy: …”, his reason). Word writes tracked changes under your own name; the comment shows they were his.</span></label></div>' +
      '<p class="mut">Editing Workshop in Word ' + VERSION + (A.mode ? ' · sign-in: ' + (A.mode === 'naa' ? 'Office' : A.mode === 'dialog' ? 'window' : A.mode) : '') + (A.user ? ' · ' + esc(A.user) : '') + ' · ' + esc(platform()) + '</p>' +
      (A.lastErr ? '<p class="mut">Last sign-in error: ' + esc(A.lastErr) + '</p>' : '') +
      '<div class="row"><button class="btn" type="button" data-k="win">Sign in with a window instead</button></div>' +
      (fresh('sp') || fresh('id') ? '<div class="row"><button class="btn" type="button" data-k="out">Sign out of the add-in</button></div>' : '');
    $$('[data-p]', b).forEach(function (c) { c.checked = !!pref(c.dataset.p); c.addEventListener('change', function () { setPref(c.dataset.p, c.checked); }); });
    $('[data-k=win]', b).addEventListener('click', function () { A.mode = 'dialog'; signIn(this).then(function () { TOOLS.set(); }); });
    var o = $('[data-k=out]', b); if (o) o.addEventListener('click', function () { A.tok = {}; A.name = A.user = ''; keepTok(); drawWho(); TOOLS.set(); });
  };
  TOOLS.help = function () {
    var b = card('Help · how to use the Workshop in Word');
    var tools = [
      ['Find', 'this document, body and side notes. Nikkud and capitals are ignored unless you tick the box. Click a hit to go to it.'],
      ['Everywhere', 'every amud of the masechta, or only its Finals, through the site’s search (a few minutes behind the saves).'],
      ['Guide', 'every look-up of the Guide page at once: how the phrase was rendered, headers, the Transliteration list, Definitions, House Rulings, the Style Guide and how editors usually change it. Hebrew is searched without nikkud by itself.'],
      ['Sources', 'the Shtender’s sources on the line of the daf your words are on: pasuk, Rashi and Tosafos (the ones on your words first, opened), Rishonim, Acharonim, Ein Mishpat, Masores HaShas, and how the manuscripts read those words. English words work too: the pane takes the Hebrew of their paragraph.'],
      ['History', 'this paragraph in every file of the amud, from the writer’s draft through each editor, the mevaker and the final: what changed at each step, the text as each one wrote it, or the first draft against now.'],
      ['Look up · Check · Rendered', 'English: the English Workshop’s dictionaries and house lists (one to three words) or its passage check (more). Hebrew: how the delivered amudim rendered it.'],
      ['Ask Claude', 'the team’s Claude, with the house lists. It sees only what you send and never changes the document.'],
      ['Chaim Levy', 'suggested edits to the paragraph, aimed at your words. Apply writes one in as a tracked change; Hebrew is never changed.'],
      ['⋯ More', 'the Shtender at this amud, comments in this document, your notes, feedback to R’ Bressler, Ask Chaim Levy, the Editing Workshop page and more.']
    ];
    b.innerHTML = '<details class="hs" open><summary>Getting started</summary><ol><li>Open an amud’s file in Word. Its name tells the pane which amud it is (BER17a…), shown under the title.</li><li>Press <b>Sign in</b> once with your Aleh Zayis account. Word remembers it.</li><li><b>Pick words</b> in the document: double-click a word or drag over a phrase. They show under Picked.</li><li>Press a button below them. With <i>Follow my selection</i> on (Settings), picking new words runs the open tool again.</li></ol></details>' +
      '<details class="hs" open><summary>The tools</summary>' + tools.map(function (t) { return '<p><b>' + esc(t[0]) + '</b>: ' + esc(t[1]) + '</p>'; }).join('') + '</details>' +
      '<details class="hs"><summary>Your amud: the bar under the title</summary><p>It shows the amud’s stage and deadline from your desk. <b>Desk</b> opens your own My Desk in the pane, the same as on the site. <b>Submit</b> hands this document in through My Desk’s own form: the amud and the file are filled in for you; check the stage, add a note and press Send. Before it is handed in, the Hebrew guard repairs nikkud marks Word for the web split off (only in the copy handed in). <b>Next ›</b> opens the next amud on your desk, in a new tab.</p></details>' +
      '<details class="hs" open><summary>Your own copy and your shelf</summary><p>Opening an amud from the desk in the pane, or pressing <b>Next ›</b>, makes your own copy of its latest file (or opens the one you already have) and puts it on your shelf, the same shelf as on the site. The original is never touched. When the document open is an original, the line under the title offers <b>Make my copy</b>. <b>Submit</b> from your copy hands it in through My Desk as usual. ⋯ › My shelf lists your copies. Settings can switch both off.</p></details>' +
      '<details class="hs" open><summary>Keyboard shortcuts</summary><p class="mut">Ctrl+Alt+Shift with a letter (on a Mac, ⌘+⌥+⇧). They work in the pane, and in the document once R’ Bressler has put up the add-in’s newest file.</p><table class="keys">' +
      KEYS.map(function (k) { return '<tr><td><kbd>Ctrl</kbd>+<kbd>Alt</kbd>+<kbd>Shift</kbd>+<kbd>' + k[0] + '</kbd></td><td>' + esc(k[2]) + '</td></tr>'; }).join('') + '<tr><td><kbd>Ctrl</kbd>+<kbd>Alt</kbd>+<kbd>Shift</kbd>+<kbd>W</kbd></td><td>Open this pane (from the document)</td></tr><tr><td><kbd>Ctrl</kbd>+<kbd>Enter</kbd></td><td>Send to Claude (in Ask Claude)</td></tr></table></details>' +
      '<details class="hs"><summary>Signing in and your account</summary><p>Use your Aleh Zayis account (…@alehzayismdy.onmicrosoft.com) in Word: the Workshop button is then on the Home tab by itself (in Word in the browser it may sit under the ⋯ at the right end of the ribbon). Signed in to Word with a personal account? Word in the browser can still take it: download <a target="_blank" rel="noopener" href="https://yaakov-bressler.github.io/mdy-team-app/word/manifest.xml">the add-in file</a>, then Home › Add-ins › More Settings › Upload My Add-in and choose it (once per browser).</p><p>The pane only reads or changes what you already can on the site. It reads the document when you pick words or press a button. Chaim Levy’s edits go in only when you press Apply, as tracked changes under your name.</p></details>' +
      '<details class="hs"><summary>When something does not work</summary><p>Settings (⚙) shows the version and the sign-in. “Sign in with a window instead” helps when Word’s own sign-in hangs. A tool that fails says so in the dark line at the bottom. Feedback (⋯ › Feedback) goes to R’ Bressler with the amud and the words filled in.</p></details>';
  };

  /* ---------- start ---------- */
  function shell() {
    top = $('.wa-top'); picked = $('#waPicked'); acts = $('#waActs'); panel = $('#waPanel'); statusEl = $('#waStatus'); hold = $('#waHold');
    document.addEventListener('keydown', keyDown, true);
    $('#waSet').addEventListener('click', function () { open('set'); });
    S.doc = docInfo();
    $('#waAmud').textContent = S.doc.amud || S.doc.name || '';
    $('#waAmud').title = S.doc.name || '';
    drawPicked(); drawActs(); drawWho(); drawBar(null); drawCopy();
    S.tool = null;
    panel.innerHTML = '';
    TOOLS.help(); S.tool = null; drawActs();
  }
  async function start() {
    wireActions();
    shell();
    await authInit();
    drawWho();
    /* signed in already (Office's own sign-in): no button to press */
    try { await token('sp', false); spOk = true; await token('id', false); } catch (e) { }
    drawWho();
    /* signed in: read the desk out of sight for the amud bar (its stage and deadline) */
    if (spOk) setTimeout(function () { barRefresh(); }, 1500);
    try {
      if (TEST) TEST.onSelection(onSelection);
      else Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onSelection);
    } catch (e) { }
    pickUp();
  }
  window.MDYWordAddin = { version: VERSION, _t: { parseName: parseName, docInfo: docInfo, phraseSearch: phraseSearch, fold: fold, foldMap: foldMap, clean: clean, isHeb: isHeb, wdiff: wdiff, guardRepair: guardRepair, guardFind: guardFind, locate: locate, bareToks: bareToks, docxEntries: docxEntries, likeness: function (a, b) { return likeness(bag(a), bag(b)); }, deskRead: deskRead, nextSheet: nextSheet, parseAmud: parseAmud, unpointed: unpointed } };
  /* a tool that fails out of sight (an error no card shows) says so in the status line instead of spinning */
  window.addEventListener('unhandledrejection', function (e) { var r = e.reason || {}; status('Something went wrong: ' + (r.message || r), true, 15000); });
  window.addEventListener('error', function (e) { if (e && e.message) status('Something went wrong: ' + e.message, true, 15000); });
  if (TEST) { if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start(); }
  else Office.onReady(function () { start(); });
})();
