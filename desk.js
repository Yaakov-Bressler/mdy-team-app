/* MDYDesk: the site's own My Desk, run inside the Team App (YB, 29 Nov 2026: "make the my work in the app be fully in sync
   with the my desk page on the site").

   The app does not copy My Desk. It loads the live MDY Lookup bundle from the site (SiteAssets/MDYLookup/app), the same
   file every SharePoint page runs, and mounts its "desk" mode here. So whatever the site's My Desk does after any deploy,
   My work does too, with no app update.

   What this file adds around the bundle:
   - SharePoint REST calls go to the site with the person's own sign-in (a bearer token for SharePoint, AllSites.Write,
     delegated: the person can do only what the site already lets him do). Relative addresses ("/_api/...",
     "/SiteAssets/...") are sent to the site, not to github.io. The form digest header is dropped (a bearer token needs none).
   - Pictures and PDFs from the site (graphics, the daf pages, the logo) are fetched with that sign-in and shown from memory,
     since the browser would not send the SharePoint sign-in to them from the app.
   - Links to the site's own pages and files get the site's address and open in a new tab.
   - The site menu loader (mdy-site.js) and the Chaim Levy mascot are left out: the app has its own menu.
   - Listeners the desk adds to the window while it is open are removed when you leave My work. */
var MDYDesk = (function () {
  'use strict';

  var SITE = '', HOST = '', APPPATH = '', tokenFn = null, appLink = null, wrapFn = null;
  var bundle = null;          /* { build, cls } once loaded */
  var loadingP = null;
  var blobs = {};             /* site address -> Promise of an object URL */
  var wrapped = false;
  var CACHE = 'mdy-desk-bundle';

  function setup(o) {
    SITE = String(o.siteUrl || '').replace(/\/$/, '');
    HOST = SITE.replace(/^https?:\/\//, '').replace(/\/.*$/, '');
    APPPATH = new URL('./', location.href).pathname;
    tokenFn = o.token;
    if (o.appLink) appLink = o.appLink;
    if (o.wrap) wrapFn = o.wrap;      /* site-shell.js: the bundle runs with the site's address (23 Dec 2026) */
    wrapFetch();
  }

  function isSite(u) { return typeof u === 'string' && (u.indexOf('https://' + HOST + '/') === 0 || u === 'https://' + HOST); }
  function siteAbs(u) {
    if (typeof u !== 'string') return u;
    if (/^\/(?!\/)/.test(u) && u.indexOf(APPPATH) !== 0) return 'https://' + HOST + u;
    return u;
  }

  /* ---------- fetch: the bundle's SharePoint calls ---------- */
  function wrapFetch() {
    if (wrapped || typeof window.fetch !== 'function') return;
    wrapped = true;
    var orig = window.fetch.bind(window);
    window.__mdyOrigFetch = orig;
    window.fetch = async function (input, init) {
      var url = typeof input === 'string' ? input : (input && input.url) || '';
      var abs = siteAbs(url);
      if (!isSite(abs)) return orig(input, init);
      init = Object.assign({}, init || {});
      /* 20 Dec 2026: the site's page modules (English Workshop, My Pace) read files by their own address
         ("/SiteAssets/.../x.json?v=", "/Shared Documents/..."). SharePoint answers a signed-in app only through /_api,
         so a plain GET of a file goes there instead (the ?v= cache key is dropped: the fetch is not cached). */
      var meth = String(init.method || (typeof input !== 'string' && input && input.method) || 'GET').toUpperCase();
      var fp = abs.replace(/^https:\/\/[^\/]+/, '').replace(/[?#].*$/, '');
      if (meth === 'GET' && !/^\/_(api|layouts|vti_bin)\//i.test(fp) && /\.[a-z0-9]{1,5}$/i.test(fp) && !/\.aspx$/i.test(fp)) {
        abs = fileApi(fp);
        if (typeof input !== 'string') input = abs;
      }
      var h = new Headers(init.headers || (typeof input !== 'string' && input.headers) || {});
      h['delete']('X-RequestDigest');
      if (!h.has('Authorization')) h.set('Authorization', 'Bearer ' + (await tokenFn()));
      init.headers = h;
      init.credentials = 'omit';
      init.mode = 'cors';
      if (typeof input !== 'string' && input && !init.method) init.method = input.method;
      return orig(abs, init);
    };
  }

  /* ---------- the bundle ---------- */
  function fileApi(serverRel) {
    var p = decodeURIComponent(serverRel).replace(/'/g, "''");
    return SITE + "/_api/web/GetFileByServerRelativePath(decodedurl='" + encodeURIComponent(p) + "')/$value";
  }
  async function getText(serverRel, noCache) {
    var r = await fetch(fileApi(serverRel) + (noCache ? '?t=' + Date.now() : ''), { cache: 'no-store' });
    if (!r.ok) { var e = new Error('The site answered ' + r.status + ' for ' + serverRel); e.status = r.status; throw e; }
    return r.text();
  }
  function evalBundle(text) {
    var got = null, prev = window.define;
    var base = function () { };
    base.prototype = {};
    function BaseClientSideWebPart() { }
    var wpb = { BaseClientSideWebPart: BaseClientSideWebPart };
    window.define = function (name, deps, factory) {
      if (typeof deps === 'function') { factory = deps; deps = []; }
      got = factory(wpb);
    };
    window.define.amd = true;
    try { (0, eval)(wrapFn ? wrapFn(text, 'mdy-lookup-site.js') : text + '\n//# sourceURL=mdy-lookup-site.js'); }
    finally { if (prev === undefined) { try { delete window.define; } catch (e) { window.define = undefined; } } else window.define = prev; }
    var cls = got && (got['default'] || got);
    if (typeof cls !== 'function') throw new Error('The site’s desk code did not load (no web part in the bundle).');
    var m = /var BUILD = '([^']+)'/.exec(text);
    return { build: m ? m[1] : '', cls: cls, mod: got };
  }
  async function cacheGet(build) {
    try { var c = await caches.open(CACHE), hit = await c.match('bundle-' + build); return hit ? hit.text() : null; } catch (e) { return null; }
  }
  async function cachePut(build, text) {
    try {
      var c = await caches.open(CACHE), ks = await c.keys();
      await Promise.all(ks.map(function (k) { return c['delete'](k); }));
      await c.put('bundle-' + build, new Response(text, { headers: { 'Content-Type': 'text/javascript' } }));
    } catch (e) { /* optional */ }
  }
  async function liveBuild() {
    try { var j = JSON.parse(await getText('/SiteAssets/MDYLookup/app/build.json', true)); return j && j.build ? String(j.build) : ''; }
    catch (e) { if (e.status === 401 || e.status === 403) throw e; return ''; }
  }
  async function load(fresh) {
    if (bundle && !fresh) return bundle;
    if (loadingP && !fresh) return loadingP;
    loadingP = (async function () {
      var build = await liveBuild();
      if (bundle && build && bundle.build === build) return bundle;
      var text = build ? await cacheGet(build) : null;
      if (!text) {
        try { text = await getText('/SiteAssets/MDYLookup/app/mdy-lookup-r2.js', true); }
        catch (e) { if (e.status === 401 || e.status === 403) throw e; text = await getText('/SiteAssets/MDYLookup/app/mdy-lookup-1.0.2.js', true); }
      }
      var b = evalBundle(text);
      if (b.build) cachePut(b.build, text);
      bundle = b;
      return b;
    })();
    try { return await loadingP; } finally { loadingP = null; }
  }

  /* ---------- pictures, PDFs and links from the site ---------- */
  function srcFile(u) {
    /* getpreview.ashx needs the SharePoint cookie: show the file itself instead */
    var m = /\/_layouts\/15\/getpreview\.ashx\?path=([^&]+)/i.exec(u);
    if (m) { try { u = decodeURIComponent(m[1]); } catch (e) { } }
    var a = siteAbs(u);
    if (!isSite(a)) return null;
    var path = a.replace(/^https:\/\/[^\/]+/, '').replace(/[?#].*$/, '');
    if (/^\/_api\//i.test(path)) return a;
    if (/^\/_layouts\//i.test(path)) return null;
    return fileApi(path);
  }
  function blobFor(api) {
    if (!blobs[api]) blobs[api] = fetch(api).then(function (r) {
      if (!r.ok) throw new Error(r.status);
      return r.blob();
    }).then(function (b) {
      if (/\.svg(\b|\?|'|$)/i.test(api) && b.type !== 'image/svg+xml') b = new Blob([b], { type: 'image/svg+xml' });
      if (/\.pdf(\b|\?|'|$)/i.test(api) && b.type !== 'application/pdf') b = new Blob([b], { type: 'application/pdf' });
      return URL.createObjectURL(b);
    })['catch'](function (e) { delete blobs[api]; throw e; });
    return blobs[api];
  }
  function fixEl(n) {
    if (!n || n.nodeType !== 1) return;
    var tag = n.tagName;
    if (tag === 'IMG' || tag === 'IFRAME' || tag === 'SOURCE') {
      var s = n.getAttribute('src');
      if (s && !/^(blob:|data:)/.test(s) && n.getAttribute('data-mdyfix') !== s) {
        var api = srcFile(s);
        if (api) {
          n.setAttribute('data-mdyfix', s);
          n.setAttribute('data-mdysrc', s);
          if (tag === 'IMG') n.removeAttribute('src');
          blobFor(api).then(function (b) {
            if (n.getAttribute('data-mdysrc') !== s) return;
            n.setAttribute('data-mdyfix', b);
            n.setAttribute('src', b);
          }, function () { n.setAttribute('data-mdyfix', s); n.setAttribute('title', 'This picture could not be loaded from the site'); });
        }
      }
    }
    if (tag === 'A') {
      var h = n.getAttribute('href');
      /* 20 Dec 2026: links to the site pages the app has as screens of its own (Shtender, English Workshop, My Pace)
         stay in the app */
      var inApp = h && appLink ? appLink(siteAbs(h)) : '';
      if (inApp) {
        if (h !== inApp) { n.setAttribute('href', inApp); n.removeAttribute('target'); n.removeAttribute('rel'); }
        return;
      }
      if (h && /^\/(?!\/)/.test(h) && h.indexOf(APPPATH) !== 0) {
        n.setAttribute('href', 'https://' + HOST + h);
        if (!n.getAttribute('target')) { n.setAttribute('target', '_blank'); n.setAttribute('rel', 'noopener'); }
      } else if (h && isSite(h) && !n.getAttribute('target') && !n.hasAttribute('download')) {
        n.setAttribute('target', '_blank'); n.setAttribute('rel', 'noopener');
      }
    }
  }
  function fixTree(root) {
    if (!root || !root.querySelectorAll) return;
    fixEl(root);
    var all = root.querySelectorAll('img[src],iframe[src],source[src],a[href]');
    for (var i = 0; i < all.length; i++) fixEl(all[i]);
  }
  var obs = null;
  function watch() {
    if (obs) return;
    obs = new MutationObserver(function (ms) {
      ms.forEach(function (m) {
        if (m.type === 'attributes') fixEl(m.target);
        else for (var i = 0; i < m.addedNodes.length; i++) fixTree(m.addedNodes[i]);
      });
    });
    /* the whole page: the desk puts its file chooser, picture viewer and notes on document.body */
    obs.observe(document.body, { subtree: true, childList: true, attributes: true, attributeFilter: ['src', 'href'] });
  }

  /* ---------- listeners the desk adds while open ---------- */
  var added = [], hooked = null;
  function hookListeners() {
    if (hooked) return;
    hooked = [window.addEventListener, document.addEventListener];
    window.addEventListener = function (t, f, o) { added.push([window, t, f, o]); return hooked[0].call(window, t, f, o); };
    document.addEventListener = function (t, f, o) { added.push([document, t, f, o]); return hooked[1].call(document, t, f, o); };
  }
  function unhook() {
    if (!hooked) return;
    window.addEventListener = hooked[0]; document.addEventListener = hooked[1]; hooked = null;
    added.forEach(function (a) { try { a[0].removeEventListener(a[1], a[2], a[3]); } catch (e) { } });
    added = [];
  }

  /* ---------- mount ---------- */
  async function mount(host, opt) {
    opt = opt || {};
    var b = await load(!!opt.fresh);
    leave();
    window.__mdySiteLoading = true;   /* no mdy-site.js (the site's menu): the app has its own */
    window.__mdyFun = 1;              /* no Chaim Levy mascot or site tour */
    watch();
    hookListeners();
    host.classList.add('dkhost');
    var wp = new b.cls();
    wp.context = { pageContext: { web: { absoluteUrl: SITE } } };
    wp.properties = { mode: 'desk' };
    wp.domElement = host;
    wp.render();
    fixTree(host);
    return b.build;
  }
  function leave() {
    unhook();
    var ch = document.querySelectorAll('body > .mdyL.dkch, body > .gpviewer, body > .gpv');
    for (var i = 0; i < ch.length; i++) ch[i].parentNode.removeChild(ch[i]);
  }
  /* an amud handed in on the app's own Submit screen: the person's copy of it leaves their shelf, exactly as when My Desk's
     Send is used (YB 23 Dec 2026: "when an amud from the shelf is submitted it should be deleted") -> { gone, left } */
  async function handedIn(title, name) {
    var b = await load(false);
    return b.mod && typeof b.mod.handedIn === 'function' ? b.mod.handedIn(SITE, title, name) : { gone: 0, left: 0 };
  }
  function build() { return bundle ? bundle.build : ''; }

  return { setup: setup, mount: mount, leave: leave, load: load, build: build, handedIn: handedIn, getText: getText, watch: watch, fixTree: fixTree, _srcFile: srcFile };
})();
