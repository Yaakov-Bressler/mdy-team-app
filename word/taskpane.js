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
  var VERSION = '1.0.4';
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
  var PREF_DEF = { follow: true, clComment: false };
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
        try { took(naaResult(kind, await withTimeout(A.pca.acquireTokenPopup(req), 90000))); return fresh(kind); }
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
    try { await token('sp', true); await token('id', true); status('Signed in as ' + (A.name || A.user) + '.'); return true; }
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
  async function pickUp() {
    var s; try { s = await readSelection(); } catch (e) { return; }
    var t = s.text.replace(/\s+/g, ' ').trim();
    if (t.length < 1 || t.length > 2000 || t === S.pick) return;
    S.pick = t; S.para = s.para; S.at = Date.now();
    drawPicked(); drawActs();
    if (pref('follow') && S.tool && FOLLOW[S.tool]) FOLLOW[S.tool]();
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
    var B = [['find', 'Find', 'Find it in this document'], ['all', 'Everywhere', 'Find it in every amud of the masechta'], lookKind(),
      ['ai', 'Ask Claude', 'Ask Claude about it'], ['cl', 'Chaim Levy', 'Chaim Levy suggests edits to this paragraph; you choose what goes in, as tracked changes'], ['more', '⋯', 'More: note, feedback, Ask Chaim Levy, Shtender…']];
    acts.innerHTML = B.map(function (b) { return '<button type="button" data-x="' + b[0] + '" title="' + esc(b[2]) + '"' + (S.tool === b[0] ? ' class="on"' : '') + '>' + esc(b[1]) + '</button>'; }).join('');
    $$('button', acts).forEach(function (b) { b.addEventListener('click', function () { open(b.dataset.x); }); });
  }
  var TOOLS = {}, FOLLOW = {};
  function open(k, arg) {
    S.tool = k; drawActs();
    if (k !== 'look' && k !== 'check' && k !== 'ws') wsPark();
    panel.innerHTML = '';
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
  function wsPark() { if (wsBox && wsBox.parentNode) wsBox.parentNode.removeChild(wsBox); }
  async function wsShow(hash, after) {
    var b = card('English Workshop', '<a class="x lnk" target="_blank" rel="noopener" href="' + esc(SITE + '/SitePages/English-Workshop.aspx') + '">Open on the site ↗</a>');
    if (!(await need(['sp', 'id'], b, function () { open(S.tool); }))) return;
    if (!wsBox) { wsBox = el('div', 'wa-ws'); wsBox.innerHTML = '<p class="mut" style="padding:10px"><span class="spin"></span> Opening the English Workshop…</p>'; }
    b.parentNode.replaceChild(wsBox, b);
    /* Office.js switches off history.replaceState/pushState in the pane (they are null there): set the hash itself */
    if (location.hash !== hash) location.hash = hash;
    if (!S.wsMounted) {
      try {
        MDYDesk.setup({ siteUrl: SITE, token: function () { return token('sp', false); } });
        MDYSitePages.setup({ idToken: function (force) { return token('id', false, force); } });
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

  /* ---------- MORE ---------- */
  TOOLS.more = function () {
    var D = S.doc || {}, b = card('More');
    var L = [
      ['note', 'Add it to my notes', 'Your own notes on this amud, kept on this computer'],
      ['fbk', 'Feedback about this', 'Goes to R’ Bressler, with the amud and the phrase filled in'],
      ['acl', 'Ask Chaim Levy (chat) ↗', 'The site’s Ask Chaim Levy page, with what you picked'],
      ['eng', 'English Workshop', 'Dictionaries, grammar cards, the passage check'],
      ['sht', 'Shtender ↗', 'The daf, the Mesivta and the sources for ' + (D.amud || 'the amud')],
      ['shop', 'Editing Workshop page ↗', 'This amud on the site’s Editing Workshop'],
      ['set', 'Settings', ''], ['help', 'How this works', '']
    ];
    b.innerHTML = L.map(function (x) { return '<div class="hit click" data-k="' + x[0] + '"><b>' + esc(x[1]) + '</b>' + (x[2] ? '<div class="mut">' + esc(x[2]) + '</div>' : '') + '</div>'; }).join('');
    $$('.hit', b).forEach(function (h) { h.addEventListener('click', function () {
      var k = h.dataset.k;
      if (k === 'acl') return window.open(SITE + '/SitePages/Ask-Chaim-Levy.aspx' + (S.pick ? '?q=' + encodeURIComponent(S.pick) : ''), '_blank', 'noopener');
      if (k === 'sht') return window.open(SITE + '/SitePages/Shtender.aspx' + (D.amud ? '?amud=' + encodeURIComponent(D.amud) : ''), '_blank', 'noopener');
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
    var b = card('How this works');
    b.innerHTML = '<p><b>Pick words in the document</b> (double-click a word, or drag over a phrase). They show under <b>Picked</b>, and the buttons work on them:</p>' +
      '<p><b>Find</b> this document (click a hit to go to it) · <b>Everywhere</b> in the masechta or its Finals · <b>Look up</b> an English word, <b>Check</b> a passage, or for Hebrew <b>Rendered</b>: how the delivered amudim put it · <b>Ask Claude</b> · <b>Chaim Levy</b>: suggested edits to the paragraph.</p>' +
      '<p><b>Chaim Levy’s Apply</b> writes the edit as a tracked change (Track Changes is turned on for it and put back as it was). Nothing is applied without your click, and an edit that would touch Hebrew is refused.</p>' +
      '<p class="mut">The pane reads the document only when you pick words or press a button. Sign-in is your Aleh Zayis account, the same as the site and the Team App.</p>';
  };

  /* ---------- start ---------- */
  function shell() {
    top = $('.wa-top'); picked = $('#waPicked'); acts = $('#waActs'); panel = $('#waPanel'); statusEl = $('#waStatus');
    $('#waSet').addEventListener('click', function () { open('set'); });
    S.doc = docInfo();
    $('#waAmud').textContent = S.doc.amud || S.doc.name || '';
    $('#waAmud').title = S.doc.name || '';
    drawPicked(); drawActs(); drawWho();
    S.tool = null;
    panel.innerHTML = '';
    TOOLS.help(); S.tool = null; drawActs();
  }
  async function start() {
    shell();
    await authInit();
    drawWho();
    /* signed in already (Office's own sign-in): no button to press */
    try { await token('sp', false); await token('id', false); } catch (e) { }
    drawWho();
    try {
      if (TEST) TEST.onSelection(onSelection);
      else Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onSelection);
    } catch (e) { }
    pickUp();
  }
  window.MDYWordAddin = { version: VERSION, _t: { parseName: parseName, docInfo: docInfo, phraseSearch: phraseSearch, fold: fold, foldMap: foldMap, clean: clean, isHeb: isHeb } };
  /* a tool that fails out of sight (an error no card shows) says so in the status line instead of spinning */
  window.addEventListener('unhandledrejection', function (e) { var r = e.reason || {}; status('Something went wrong: ' + (r.message || r), true, 15000); });
  window.addEventListener('error', function (e) { if (e && e.message) status('Something went wrong: ' + e.message, true, 15000); });
  if (TEST) { if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start(); }
  else Office.onReady(function () { start(); });
})();
