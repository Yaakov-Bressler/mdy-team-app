/* MDYShell: the team site itself, as the Team App (YB, 23 Dec 2026: "The site is way better then the app, can you make the app
   match the site way more?").

   Before this, most of the app's screens (Tracker, Guide, Deadlines, Graphics, Recent uploads, Files, Contacts, Home) were the
   app's own copies of the site's pages, so they fell behind every time the site changed. Now the app draws the site's pages:

   - It reads each page as it is saved on the site (Site Pages, CanvasContent1: its sections, texts and web parts) and lays it
     out the way SharePoint does, with the same element names, so the site's own scripts find what they look for.
   - The web parts are the live MDY Lookup bundle (desk.js loads it), each in its own mode: the Workflow board, the Guide's
     look-ups, Deadlines, Graphics, My Desk, The Volume, Amud History, Ask Chaim Levy.
   - The site's menu, page headers, search (Ctrl K), Help, and the scripts of single pages (Home's look, Snapshot, Files, My Pace,
     Open Questions, the shelf on My Desk) come from the site's mdy-site.js, run as on the site.
   So a change to a page, the menu or a script of the site shows in the app with no app update.

   How the scripts run unchanged: they expect to be on alehzayisgemara.sharepoint.com. The app runs them with their own "location"
   and "history" (LOC and HIST below), which say which site page is on the screen; going to another page of the site changes the
   app's screen instead. Script files, pictures and sounds of the site are fetched with the person's own sign-in.

   Nothing here gives anyone more than the site does: every call is made as the person who is signed in.
   What still opens on the site itself: the Editing Workshop (Word inside the page), Deploy, editing a page.
   If the site's code cannot be loaded, the app falls back to its own older screens (app.js). */
var MDYShell = (function () {
  'use strict';

  var C = window.MDY_CONFIG || {};
  var SITE = String(C.siteUrl || '').replace(/\/$/, ''), HOST = SITE.replace(/^https?:\/\//, '');
  var APP = '/SiteAssets/MDYLookup/app/', PATH = '/SitePages/';
  var real = window.location, realHist = window.history;
  var BASE = new URL('./', real.href).pathname;      /* the app's own folder */
  var A = null;                       /* what app.js hands over: actions, feedbackForm, me */
  var ready = null, up = false, hooked = false, off = false;

  /* ---------- routes: #/workflow?m=Berachos  <->  /SitePages/Workflow.aspx?m=Berachos ---------- */
  var ALIAS = { home: 'Home', desk: 'My-Desk', workflow: 'Workflow', guide: 'Guide', deadlines: 'Deadlines', graphics: 'Graphics',
    snapshot: 'Recent-Uploads', files: 'Files', contacts: 'Contacts', ask: 'Ask-Chaim-Levy', questions: 'Open-Questions', volume: 'The-Volume',
    history: 'History', help: 'Help', feedback: 'Feedback', pace: 'My-Pace', amud: 'Open-Amud', shtender: 'Shtender', workshop: 'English-Workshop' };
  var OLD = { tracker: 'workflow', recent: 'snapshot', more: 'home' };            /* the app's earlier addresses */
  var ON_SITE = { 'editing-workshop': 1, deploy: 1 };                              /* need the site itself */
  var BACK = {};
  Object.keys(ALIAS).forEach(function (k) { BACK[ALIAS[k].toLowerCase()] = k; });
  BACK.mesivta = 'shtender';

  function pageOf(u) { var m = /^\/sitepages\/([^\/]+)\.aspx$/i.exec(dec(u.pathname)); return m ? m[1] : ''; }
  function dec(s) { try { return decodeURIComponent(s); } catch (e) { return s; } }
  function inApp(u) {
    if (u.hostname.toLowerCase() !== HOST.toLowerCase()) return false;
    var p = pageOf(u);
    if (!p || ON_SITE[p.toLowerCase()]) return false;
    return u.searchParams.get('full') !== '1' && !/^edit$/i.test(u.searchParams.get('Mode') || u.searchParams.get('mode') || '');
  }
  function routeOf(u) {
    var p = pageOf(u), k = BACK[p.toLowerCase()], q = new URLSearchParams(u.search);
    q['delete']('env');
    if (k === 'shtender') return '/shtender' + (q.get('amud') || q.get('a') ? '/' + encodeURIComponent(q.get('amud') || q.get('a')) : '');
    if (k === 'workshop') { var h = u.hash.replace(/^#\/?/, ''); return '/workshop' + (h ? '/' + h : ''); }
    q = q.toString();
    return '/' + (k || 'page/' + encodeURIComponent(p)) + (q ? '?' + q : '') + (u.hash && u.hash !== '#' ? u.hash : '');
  }
  /* the app's route as an address on the site; null = a screen of the app's own (Submit) */
  function urlOf(route) {
    var r = String(route || '').replace(/^\/?/, ''), hash = '', q = '', i = r.indexOf('#');
    if (i > -1) { hash = r.slice(i); r = r.slice(0, i); }
    i = r.indexOf('?');
    if (i > -1) { q = r.slice(i + 1); r = r.slice(0, i); }
    var parts = r.split('/'), name = (parts[0] || 'home').toLowerCase(), page;
    name = OLD[name] || name;
    if (name === 'page') page = dec(parts[1] || '');
    else page = ALIAS[name];
    if (!page || !/^[\w \-.]+$/.test(page)) return null;
    var u = new URL(SITE + PATH + page + '.aspx');
    u.search = q;
    if (name === 'files' && parts[1] && !u.searchParams.get('folder')) u.searchParams.set('folder', dec(parts.slice(1).join('/')));
    if (name === 'shtender' && parts[1]) u.searchParams.set('amud', dec(parts.slice(1).join('/')));
    if (name === 'workshop' && parts[1]) hash = '#' + parts.slice(1).join('/');
    u.searchParams.set('env', 'WebView');
    u.hash = hash;
    return u;
  }

  /* ---------- the site's address, as its scripts see it ---------- */
  var V = new URL(SITE + PATH + 'Home.aspx?env=WebView');
  var tabOpen = window.open.bind(window);
  function openOut(url) {
    /* a new tab right after a tap; otherwise (a page that sends you on by itself) the browser would block one, so this tab goes */
    var ua = navigator.userActivation;
    if (ua && !ua.isActive) real.href = url; else tabOpen(url, '_blank', 'noopener');
  }
  function go(to, replace) {
    var u; try { u = new URL(String(to), V.href); } catch (e) { return; }
    if (!/^https?:$/.test(u.protocol)) { real.href = u.href; return; }              /* ms-word:, mailto:, tel: */
    if (u.origin === V.origin && action(u)) return;
    if (inApp(u)) {
      var r = '#' + routeOf(u);
      if (u.pathname.toLowerCase() === V.pathname.toLowerCase() && u.search === V.search && u.hash !== V.hash) { setHash(u.hash); return; }
      if (replace) { realHist.replaceState(null, '', r); A.route(); }
      else if (real.hash === r) A.route();
      else real.hash = r;
      return;
    }
    openOut(u.href);
  }
  function setHash(h) {
    var was = V.href;
    V.hash = h;
    if (V.href === was) return;
    realHist.pushState(realHist.state, '', '#' + routeOf(V));
    toFragment();
  }
  function toFragment() {
    var id = dec(V.hash.slice(1)), el = id && document.getElementById(id);
    if (!el) return;
    var d = el.closest('details'); if (d) d.open = true;
    el.scrollIntoView({ block: 'start' });
  }
  function moved(state, url, how) {
    if (url != null) {
      var u; try { u = new URL(String(url), V.href); } catch (e) { return; }
      if (u.origin === V.origin) V = u;
    }
    realHist[how](state, '', inApp(V) ? '#' + routeOf(V) : undefined);
    lastRoute = real.hash;
  }
  var LOC = {
    assign: function (u) { go(u); }, replace: function (u) { go(u, true); }, reload: function () { real.reload(); },
    toString: function () { return V.href; }
  };
  Object.defineProperty(LOC, 'href', { get: function () { return V.href; }, set: function (u) { go(u); } });
  Object.defineProperty(LOC, 'hash', { get: function () { return V.hash; }, set: function (h) { setHash(String(h).charAt(0) === '#' ? h : '#' + h); } });
  Object.defineProperty(LOC, 'search', { get: function () { return V.search; }, set: function (s) { var u = new URL(V.href); u.search = s; go(u.href); } });
  ['pathname', 'host', 'hostname', 'origin', 'protocol', 'port'].forEach(function (k) { Object.defineProperty(LOC, k, { get: function () { return V[k]; } }); });
  var HIST = {
    replaceState: function (s, t, u) { moved(s, u, 'replaceState'); },
    pushState: function (s, t, u) { moved(s, u, 'pushState'); },
    back: function () { realHist.back(); }, forward: function () { realHist.forward(); }, go: function (n) { realHist.go(n); }
  };
  Object.defineProperty(HIST, 'state', { get: function () { return realHist.state; } });
  Object.defineProperty(HIST, 'length', { get: function () { return realHist.length; } });
  window.__azgSite = { location: LOC, history: HIST };
  /* what a script declares at its top (var MDY = ...) stays global, as it is on the site */
  function wrap(text, name) {
    if (off) return text + '\n//# sourceURL=site/' + (name || 'script.js');
    var names = {}, re = /^(?:var|let|const)\s+(MDY\w*)\s*[=;]/gm, m;
    while ((m = re.exec(text))) names[m[1]] = 1;
    return '(function(location,history){' + text + '\n' + Object.keys(names).map(function (n) { return ';if(typeof ' + n + '!=="undefined")window.' + n + '=' + n; }).join('') +
      ';})(window.__azgSite.location,window.__azgSite.history);\n//# sourceURL=site/' + (name || 'script.js');
  }

  /* ---------- the menu's own "App" item, and what its lines do ---------- */
  function appNode() {
    var n = function (t, p) { return { Title: t, SimpleUrl: PATH + p + '.aspx', Nodes: [], IsHidden: false }; };
    return { Title: 'App', SimpleUrl: '', IsHidden: false, Nodes: [
      { Title: 'This app', SimpleUrl: '', IsHidden: false, Nodes: [n('Submit work', 'App-Submit'), n('Reload the app', 'App-Reload'), n('Open this page on the site', 'App-On-Site'),
        n('Feedback about this app', 'App-Feedback'), n('Sign out', 'App-Sign-Out')] }] };
  }
  function action(u) {
    var m = /^\/sitepages\/app-([a-z\-]+)\.aspx$/i.exec(u.pathname);
    if (!m) return false;
    var k = m[1].toLowerCase();
    if (k === 'submit') real.hash = '#/submit';
    else if (k === 'feedback') real.hash = '#/feedback?about=app';
    else if (k === 'reload') real.reload();
    else if (k === 'sign-out') A.signOut();
    else if (k === 'on-site') openOut(inApp(V) ? V.href : SITE);
    return true;
  }

  /* ---------- calls ---------- */
  function J(url) {
    return fetch(url, { headers: { Accept: 'application/json;odata=nometadata' } }).then(function (r) {
      if (!r.ok) { var e = new Error('The site answered ' + r.status + '.'); e.status = r.status; throw e; }
      return r.json();
    });
  }
  function answer(j) { return new Response(JSON.stringify(j), { status: 200, headers: { 'Content-Type': 'application/json' } }); }
  var admins = null;
  /* SharePoint tells an app's sign-in "not a site admin" even for one (the sign-in carries AllSites.Write, not full control).
     Snapshot shows everyone's desks to the site's owner only, from what every person may read anyway, so on that page the question
     is answered from the site's own list of admins. */
  function ownerAnswer(inner, input, init) {
    return inner(input, init).then(function (r) { return r.ok ? r.clone().json() : null; }).then(function (j) {
      if (j && j.IsSiteAdmin) return answer(j);
      admins = admins || J('/_api/web/siteusers?$filter=IsSiteAdmin eq true&$select=Email,LoginName');
      return Promise.all([admins, J('/_api/web/currentuser?$select=Email,LoginName')]).then(function (x) {
        var low = function (s) { return String(s || '').toLowerCase(); };
        return answer({ IsSiteAdmin: (x[0].value || []).some(function (a) { return low(a.LoginName) === low(x[1].LoginName); }) });
      }, function () { admins = null; return answer(j || { IsSiteAdmin: false }); });
    });
  }
  function wrapFetch() {
    var inner = window.fetch;
    window.fetch = function (input, init) {
      var url = typeof input === 'string' ? input : (input && input.url) || '';
      if (/^(https:\/\/[^\/]+)?\/_api\/navigation\/MenuState/i.test(url)) return inner(input, init).then(function (r) {
        return r.ok ? r.json().then(function (j) {
          var drop = function (ns) { return (ns || []).filter(function (n) { return String(n.SimpleUrl || '').indexOf(real.origin + BASE) !== 0; }).map(function (n) { if (n.Nodes) n.Nodes = drop(n.Nodes); return n; }); };
          if (j && j.Nodes) j.Nodes = drop(j.Nodes).concat([appNode()]);
          return answer(j);
        }) : r;
      });
      if (/currentuser\?\$select=IsSiteAdmin$/i.test(url) && pageOf(V).toLowerCase() === 'recent-uploads') return ownerAnswer(inner, input, init);
      return inner(input, init);
    };
    /* uploads with a progress bar (the Files page) */
    var X = XMLHttpRequest.prototype, xo = X.open, xs = X.send, xh = X.setRequestHeader;
    X.open = function (m, url) {
      var a = Array.prototype.slice.call(arguments), s = String(url);
      this._azg = /^\/(?!\/)/.test(s) && s.indexOf(BASE) !== 0 || s.indexOf(SITE + '/') === 0;
      if (this._azg && s.charAt(0) === '/') a[1] = SITE + s;
      return xo.apply(this, a);
    };
    X.setRequestHeader = function (k, v) { if (this._azg && /^x-requestdigest$/i.test(k)) return; return xh.call(this, k, v); };
    X.send = function (b) {
      var x = this;
      if (!x._azg) return xs.call(x, b);
      x.withCredentials = false;
      A.token().then(function (t) { xh.call(x, 'Authorization', 'Bearer ' + t); xs.call(x, b); }, function () { x.dispatchEvent(new Event('error')); });
    };
  }

  /* ---------- the site's files: scripts, pictures, sounds ---------- */
  var CACHE = 'azg-site-js', list = null, listAt = 0, texts = {};
  function versions() {
    if (list && Date.now() - listAt < 300000) return list;
    listAt = Date.now();
    list = J("/_api/web/GetFolderByServerRelativePath(decodedurl='" + APP.replace(/\/$/, '') + "')/Files?$select=Name,ETag,TimeLastModified&$top=500").then(function (j) {
      var o = {}; (j.value || []).forEach(function (f) { o[f.Name.toLowerCase()] = String(f.ETag || '') + f.TimeLastModified; }); return o;
    });
    list['catch'](function () { list = null; });
    return list;
  }
  /* a script of the site: kept on the device until the site has a newer one */
  async function scriptText(path) {
    var p = dec(path.replace(/[?#].*$/, '')), name = p.split('/').pop(), v = '', c = null, key = '';
    if (p.indexOf(APP) === 0) { try { v = (await versions())[name.toLowerCase()] || ''; } catch (e) { } }
    if (v) {
      key = real.origin + '/__site/' + encodeURIComponent(name) + '?v=' + encodeURIComponent(v);
      if (texts[key]) return texts[key];
      try { c = await caches.open(CACHE); var hit = await c.match(key); if (hit) return (texts[key] = await hit.text()); } catch (e) { c = null; }
    }
    var t = await MDYDesk.getText(p, true);
    if (v) texts[key] = t;
    if (c) {
      try {
        (await c.keys()).forEach(function (k) { if (k.url.indexOf('/__site/' + encodeURIComponent(name) + '?') > -1) c['delete'](k); });
        await c.put(key, new Response(t, { headers: { 'Content-Type': 'text/javascript' } }));
      } catch (e) { }
    }
    return t;
  }
  async function runScript(path) {
    var t = await scriptText(path), name = path.replace(/[?#].*$/, '').split('/').pop();
    (0, eval)(wrap(t, name));
  }
  var blobs = {};
  function blobUrl(src) {
    var api = MDYDesk._srcFile(src);
    if (!api) return Promise.reject(new Error('not a file'));
    return blobs[api] || (blobs[api] = fetch(api).then(function (r) { if (!r.ok) throw new Error(r.status); return r.blob(); })
      .then(function (b) { return URL.createObjectURL(b); })['catch'](function (e) { delete blobs[api]; throw e; }));
  }
  function siteFile(s) { return typeof s === 'string' && (/^\/(?!\/)/.test(s) && s.indexOf(BASE) !== 0 || s.indexOf(SITE + '/') === 0); }
  function hookElements() {
    /* <script src="/SiteAssets/..."> : fetched signed in and run with the site's address */
    var head = document.head, put = head.appendChild;
    head.appendChild = function (n) {
      if (n && n.tagName === 'SCRIPT' && siteFile(n.getAttribute('src'))) {
        var src = n.getAttribute('src').replace(SITE, '');
        n.removeAttribute('src'); n.type = 'text/plain'; n.setAttribute('data-site-src', src);
        put.call(head, n);
        runScript(src).then(function () { n.dispatchEvent(new Event('load')); }, function (e) {
          if (window.console) console.warn('A script of the site did not load: ' + src, e);
          n.dispatchEvent(new Event('error'));
        });
        return n;
      }
      if (n && n.tagName === 'STYLE') styleFiles(n);
      return put.call(head, n);
    };
    /* pictures and sounds a script makes itself (new Image(), new Audio()) */
    [[HTMLImageElement, 1], [HTMLMediaElement, 0]].forEach(function (x) {
      var d = Object.getOwnPropertyDescriptor(x[0].prototype, 'src');
      if (!d || !d.set) return;
      Object.defineProperty(x[0].prototype, 'src', { configurable: true, enumerable: d.enumerable,
        get: function () { return this._azgSrc || d.get.call(this); },
        set: function (v) {
          var el = this;
          el._azgSrc = '';
          if (!siteFile(String(v)) || !MDYDesk._srcFile(String(v))) { d.set.call(el, v); return; }
          el._azgSrc = String(v);
          blobUrl(String(v)).then(function (b) { if (el._azgSrc === String(v)) d.set.call(el, b); }, function () { if (el._azgSrc === String(v)) el.dispatchEvent(new Event('error')); });
        } });
    });
  }
  /* a script's window.open: a page of the site opens here, a file of the site at the site's address */
  function hookOpen() {
    window.open = function (url, target, how) {
      if (url) {
        var u; try { u = new URL(String(url), siteFile(String(url)) ? SITE : real.href); } catch (e) { return tabOpen(url, target, how); }
        if (u.origin === V.origin && inApp(u)) { go(u.href); return null; }
        url = u.href;
      }
      return tabOpen(url, target, how);
    };
  }
  /* Word's own preview (Amud History, "Word preview") may be framed by the site only */
  function watchFrames() {
    var fix = function (f) {
      if (!/\/_layouts\/15\/(Doc|WopiFrame)\.aspx/i.test(f.getAttribute('src') || '')) return;
      var p = el('p', 'azgNote azgFrame'), a = el('a');
      a.href = f.getAttribute('src').replace(/action=embedview/, 'action=default'); a.target = '_blank'; a.rel = 'noopener'; a.textContent = 'Open it in Word';
      p.appendChild(document.createTextNode('Word\u2019s own preview shows only on the site. ')); p.appendChild(a);
      f.replaceWith(p);
    };
    new MutationObserver(function (ms) {
      ms.forEach(function (m) { Array.prototype.forEach.call(m.addedNodes, function (n) {
        if (n.tagName === 'IFRAME') fix(n); else if (n.querySelectorAll) Array.prototype.forEach.call(n.querySelectorAll('iframe'), fix);
      }); });
    }).observe(document.body, { childList: true, subtree: true });
  }
  function styleFiles(st) {
    var re = /url\(\s*(['"]?)(\/(?:SiteAssets|Shared%20Documents|Shared Documents)\/[^'")]+)\1\s*\)/gi, m, seen = {};
    while ((m = re.exec(st.textContent))) seen[m[2]] = 1;
    Object.keys(seen).forEach(function (u) {
      blobUrl(u).then(function (b) { st.textContent = st.textContent.split(u).join(b); }, function () { });
    });
  }

  /* ---------- the pages, as saved on the site ---------- */
  var index = null, indexAt = 0;
  function pages() {
    if (index && Date.now() - indexAt < 120000) return index;
    indexAt = Date.now();
    index = J("/_api/web/lists/getbytitle('Site%20Pages')/items?$select=Id,Title,FileLeafRef,Modified&$top=500").then(function (j) {
      var o = {}; (j.value || []).forEach(function (p) { o[String(p.FileLeafRef).toLowerCase()] = p; }); return o;
    });
    index['catch'](function () { index = null; });
    return index;
  }
  function kept(name) { try { return JSON.parse(localStorage.getItem('azgPage:' + name) || 'null'); } catch (e) { return null; } }
  /* kept so a page opens at once next time; not the Contacts page (people's phone numbers). Signing out clears them (app.js). */
  function keep(name, o) { if (name === 'contacts') return; try { localStorage.setItem('azgPage:' + name, JSON.stringify(o)); } catch (e) { } }
  async function freshPage(name) {
    var p = (await pages())[name + '.aspx'];
    if (!p) { var e = new Error('The site has no page called ' + name + '.'); e.status = 404; throw e; }
    var k = kept(name);
    if (k && k.m === p.Modified) return k;
    var it = await J("/_api/web/lists/getbytitle('Site%20Pages')/items(" + p.Id + ')?$select=CanvasContent1');
    var o = { m: p.Modified, t: p.Title, c: it.CanvasContent1 || '' };
    keep(name, o);
    return o;
  }
  function parse(html) {
    var doc = new DOMParser().parseFromString(html, 'text/html'), zones = {};
    Array.prototype.forEach.call(doc.querySelectorAll('[data-sp-canvascontrol]'), function (n) {
      var c; try { c = JSON.parse(n.getAttribute('data-sp-controldata')); } catch (e) { return; }
      var p = c.position; if (!p || p.zoneIndex == null) return;
      var z = zones[p.zoneIndex] || (zones[p.zoneIndex] = { i: p.zoneIndex, em: 0, g: null, s: {} });
      if (c.zoneGroupMetadata && c.zoneGroupMetadata.type === 1) z.g = c.zoneGroupMetadata;
      var s = z.s[p.sectionIndex] || (z.s[p.sectionIndex] = { i: p.sectionIndex, f: p.sectionFactor, em: 0, c: [] });
      if (c.emphasis && c.emphasis.zoneEmphasis) s.em = c.emphasis.zoneEmphasis;
      var o = { id: c.id, i: p.controlIndex || 0 };
      if (c.controlType === 4) { var r = n.querySelector('[data-sp-rte]'); o.kind = 'text'; o.html = r ? safe(r) : ''; }
      else if (c.controlType === 3) {
        var w = n.querySelector('[data-sp-webpartdata]'), d = {};
        try { d = JSON.parse(w.getAttribute('data-sp-webpartdata')); } catch (e) { }
        o.title = d.title || ''; o.props = d.properties || {};
        var img = n.querySelector('[data-sp-prop-name="imageSource"]');
        if (o.title === 'Image') { o.kind = 'image'; o.src = img ? img.getAttribute('src') : ''; }
        else if (o.title === 'MDY Lookup') o.kind = 'mdy';
        else o.kind = 'other';
      } else return;
      s.c.push(o);
    });
    var by = function (a, b) { return a.i - b.i; };
    return Object.keys(zones).map(function (k) {
      var z = zones[k]; z.s = Object.keys(z.s).map(function (j) { z.s[j].c.sort(by); return z.s[j]; }).sort(by); return z;
    }).sort(by);
  }
  function safe(root) {
    Array.prototype.forEach.call(root.querySelectorAll('script,style,iframe,object,embed'), function (n) { n.remove(); });
    Array.prototype.forEach.call(root.querySelectorAll('*'), function (n) {
      Array.prototype.slice.call(n.attributes).forEach(function (a) { if (/^on/i.test(a.name) || /^(href|src)$/i.test(a.name) && /^\s*javascript:/i.test(a.value)) n.removeAttribute(a.name); });
    });
    return root.innerHTML;
  }
  function el(tag, cls, auto) { var n = document.createElement(tag); if (cls) n.className = cls; if (auto) n.setAttribute('data-automation-id', auto); return n; }
  /* headings get the address SharePoint gives them (Guide.aspx#look-it-up), for the "Jump to" lines */
  function slug(t) { return String(t).trim().toLowerCase().replace(/[^\p{L}\p{N}\s\-]/gu, '').replace(/\s+/g, '-'); }
  function anchors(t) {
    Array.prototype.forEach.call(t.querySelectorAll('h2,h3,h4'), function (h) { if (!h.id) { var s = slug(h.textContent); if (s) h.id = s; } });
  }
  /* the page laid out as SharePoint lays it out: same nesting, class names and data-automation-id */
  function build(zones) {
    var lay = el('div', 'azgCanvas', 'CanvasLayout'), parts = [];
    zones.forEach(function (z) {
      var outer = el('div', 'azgZone'), zone = el('div', 'CanvasZone', 'CanvasZone'), row = el('div', 'CanvasZoneSectionContainer', 'CanvasZone-SectionContainer');
      z.s.forEach(function (s) {
        var sec = el('div', 'CanvasSection CanvasSection--read' + (s.f ? '' : ' azgFull') + (s.em ? ' azgEm' + s.em : ''), 'CanvasSection');
        sec.style.setProperty('--f', String((s.f || 12) / 12));
        s.c.forEach(function (c) {
          var cz = el('div', 'ControlZone ControlZone--clean', 'CanvasControl'), box = el('div', 'ControlZone--control');
          cz.id = c.id; cz.appendChild(box); sec.appendChild(cz);
          if (c.kind === 'text') { var t = el('div', 'cke_editable rte--read', 'textBox'); t.innerHTML = c.html; anchors(t); box.appendChild(t); }
          else parts.push([c, box, cz]);
        });
        row.appendChild(sec);
      });
      zone.appendChild(row);
      if (z.g) {
        var d = el('details', 'azgGroup'), h = el('summary'); h.textContent = z.g.displayName || 'More'; h.id = slug(h.textContent);
        d.open = !!z.g.isExpanded; d.appendChild(h); d.appendChild(zone); outer.appendChild(d);
      } else outer.appendChild(zone);
      lay.appendChild(outer);
    });
    return { lay: lay, parts: parts };
  }
  function fill(p, cls) {
    var c = p[0], box = p[1], cz = p[2];
    if (c.kind === 'image') {
      var r = el('div', '', 'imageRead'), img = el('img'), a = null;
      img.alt = c.props.altText || ''; img.loading = 'lazy';
      if (c.src) img.setAttribute('src', c.src);
      if (c.props.linkUrl) { a = el('a'); a.href = c.props.linkUrl; a.appendChild(img); }
      var f = el('figure'); f.appendChild(a || img); r.appendChild(f); box.appendChild(r);
      return;
    }
    if (c.kind === 'mdy') {
      var host = el('div'); host.setAttribute('data-sp-feature-tag', 'MdyLookupWebPart web part (MDY Lookup)');
      box.appendChild(host);
      var wp = new cls();
      wp.context = { pageContext: { web: { absoluteUrl: SITE } } };
      wp.properties = { mode: c.props.mode || 'translit' };
      wp.domElement = host;
      try { wp.render(); } catch (e) { host.textContent = 'This part of the page did not open (' + (e && e.message || e) + ').'; if (window.console) console.error(e); }
      return;
    }
    if (/^list$/i.test(c.title) && pageOf(V).toLowerCase() === 'feedback') { box.classList.add('azgForm'); A.feedbackForm(box, V.searchParams.get('about') === 'app' ? 'app' : null); return; }
    if (/^document library$/i.test(c.title)) return;                      /* the site's own file manager takes its place (mdy-files.js) */
    var no = el('p', 'azgNote'); no.innerHTML = 'This part of the page shows on the site only. <a target="_blank" rel="noopener">Open the page on the site</a>';
    no.querySelector('a').setAttribute('data-azg-out', '1'); no.querySelector('a').href = V.href; box.appendChild(no);
    cz.classList.add('azgOther');
  }

  /* ---------- screens ---------- */
  var lastRoute = null, seq = 0, shownPage = '';
  function chrome(own, view) {
    document.documentElement.classList.toggle('shell-own', own);
    /* the app's own sheet (app.css) is on only for the app's own screens: a page of the site has the site's look */
    var css = document.getElementById('app-css'); if (css) css.media = own ? 'all' : 'not all';
    if (own) view.removeAttribute('data-site');
  }
  function tell() { try { window.dispatchEvent(new PopStateEvent('popstate', { state: realHist.state })); } catch (e) { } }
  function tab(k) {
    Array.prototype.forEach.call(document.querySelectorAll('#tabs-site a'), function (a) { if (a.getAttribute('data-tab') === k) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current'); });
  }
  function start(a) {
    if (ready) return ready;
    A = a; off = false;
    ready = (async function () {
      if (!hooked) { hooked = true; wrapFetch(); hookElements(); hookOpen(); watchFrames(); }
      window.__mdySiteLoading = true;       /* the bundle need not load mdy-site.js: it is run here */
      MDYDesk.watch();
      var u = urlOf(real.hash.slice(1)); if (u) V = u;
      var got = await Promise.all([MDYDesk.load(), scriptText(APP + 'mdy-site.js')]);
      (0, eval)(wrap(got[1], 'mdy-site.js'));
      if (!document.querySelector('nav.mdyS')) throw new Error('The site’s menu did not start.');
      window.addEventListener('click', onClick);
      up = true;
    })();
    ready['catch'](function () { ready = null; });
    return ready;
  }
  /* links to the site's pages stay in the app; Ctrl-click and the like still open the site */
  function onClick(e) {
    if (e.defaultPrevented || e.button !== 0 || e.ctrlKey || e.metaKey || e.shiftKey || e.altKey) return;
    var a = e.target && e.target.closest && e.target.closest('a[href]');
    if (!a || a.hasAttribute('download') || a.hasAttribute('data-azg-out') || a.closest('#tabs-site')) return;
    var h = a.getAttribute('href');
    if (/^#\//.test(h)) return;
    if (h.charAt(0) === '#') { e.preventDefault(); if (h.length > 1) setHash(h); return; }
    var u; try { u = new URL(h, V.href); } catch (x) { return; }
    if (u.origin !== V.origin || !(inApp(u) || /^\/sitepages\/app-/i.test(u.pathname))) return;
    e.preventDefault();
    var bar = document.querySelector('nav.mdyS'); if (bar) bar.classList.remove('open');
    go(u.href);
  }
  /* Home ends with its "Need a hand?" band: the help questions belong above it, whichever of the two scripts was ready first */
  function footLast(lay) {
    var q = lay.querySelector(':scope > .mdyHelp-inline'), f = lay.querySelector('.mdyH-footzone');
    while (f && f.parentElement !== lay) f = f.parentElement;
    if (q && f && (q.compareDocumentPosition(f) & 2)) lay.insertBefore(q, f);
  }
  /* true = shown here; false = a screen of the app's own (Submit), under the site's menu */
  async function show(route, view, title) {
    var u = urlOf(route), id = ++seq, page = u && pageOf(u).toLowerCase(), again = real.hash === lastRoute;
    lastRoute = real.hash;
    /* a step within the page ("Jump to"), or Back from one */
    if (u && !again && page === shownPage && u.search === V.search && u.hash !== V.hash && page !== 'shtender' && page !== 'english-workshop') { V = u; if (V.hash) toFragment(); else window.scrollTo(0, 0); return true; }
    chrome(!u, view);
    document.documentElement.setAttribute('data-page', u ? page : 'app');
    /* the Shtender keeps its amud in the app's address: gone once you leave it */
    if (real.search && page !== 'shtender') realHist.replaceState(realHist.state, '', BASE + real.hash);
    if (!(page === 'files' && shownPage === 'files')) window.scrollTo(0, 0);
    if (!u) {
      V = new URL(SITE + PATH + 'Submit-Work.aspx?env=WebView');
      shownPage = ''; tell(); tab(String(route).replace(/^\/?/, '').split(/[\/?#]/)[0]);
      return false;
    }
    /* Back and Forward inside the Files page: its own script follows the address */
    if (page === 'files' && shownPage === 'files' && !again && document.getElementById('mdyF')) { V = u; tell(); return true; }
    V = u; shownPage = page;
    var key = BACK[page] || '';
    tab(key);
    view.setAttribute('data-screen', key || 'page');
    view.setAttribute('data-site', '1');
    if (key === 'shtender' || key === 'workshop') { tell(); return A.module(key, String(route)); }
    var k = kept(page), drawn = '';
    title(k ? k.t : '');
    var draw = async function (p) {
      var b = await MDYDesk.load();
      if (id !== seq) return;
      drawn = p.c;
      title(p.t);
      var made = build(parse(p.c));
      view.innerHTML = '';
      view.appendChild(made.lay);
      made.parts.forEach(function (x) { fill(x, b.cls); });
      MDYDesk.fixTree(made.lay);
      tell();                                 /* the page is up: the site's scripts for it start now */
      if (V.hash) toFragment();
      if (page === 'feedback' && V.searchParams.get('about')) { var fm = made.lay.querySelector('.azgForm'); if (fm) fm.scrollIntoView({ block: 'center' }); }
      if (page === 'home') [1500, 4000, 9000].forEach(function (ms) { setTimeout(function () { footLast(made.lay); }, ms); });
    };
    if (k) await draw(k); else view.innerHTML = '<div class="loading">Opening…</div>';
    var p;
    try { p = await freshPage(page); } catch (e) { if (k) return true; throw e; }
    if (id === seq && p.c !== drawn) await draw(p);
    return true;
  }

  /* the app went back to its own screens: the desk code runs with the app's own address again */
  function stop() { off = true; up = false; var b = document.querySelector('nav.mdyS'); if (b) b.style.display = 'none'; }

  return { start: start, stop: stop, show: show, wrap: wrap, go: go, urlOf: urlOf, routeOf: routeOf, inApp: function (h) { try { return inApp(new URL(h, SITE + PATH)); } catch (e) { return false; } },
    isUp: function () { return up; }, url: function () { return V.href; } };
})();
