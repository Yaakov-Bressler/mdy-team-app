/* MDYSitePages: the site's own page modules as screens of the Team App (YB, 20 Dec 2026: "make all new additions to the
   site available on the app").

   The app does not copy these pages. Like My work (desk.js), it loads each page's live module from the site
   (SiteAssets/MDYLookup/app/...) with the person's own sign-in and mounts it in the app, so the Shtender, the English
   Workshop and My Pace are the site's, change for change, with no app update:
     shtender  mdy-mesivta.js   MDYMesivta.mount(host)   the daf, the Mesivta, sources, girsa'os (?amud= as on the site)
     workshop  mdy-workshop.js  MDYWorkshop.mount(host)  dictionaries, grammar cards, passage check, Claude
     pace      mdy-pace.js      MDYPace (mounts itself beside its page's placeholder, which the app supplies)
   desk.js does the SharePoint side (a bearer token on the site's /_api, files read through /_api, links to the site's
   pages given the site's address). This file adds the team's Claude relay: from the app it wants the person's Microsoft
   sign-in (an ID token), not the site's team token, so a call to it gets one.

   Each module is loaded once per visit of the app (a reload picks up a newer one) and mounted once: going back to its
   screen puts the same page back, where it was left. */
var MDYSitePages = (function () {
  'use strict';

  var C = window.MDY_CONFIG || {};
  var MODS = C.siteModules || {};
  var idTokenFn = null, relayOrigin = '', wrapped = false;
  var loaded = {};     /* key -> Promise of the module's global */
  var hosts = {};      /* key -> { el, api } once mounted */

  function setup(o) {
    idTokenFn = o.idToken;
    try { relayOrigin = new URL(C.askRelay).origin; } catch (e) { relayOrigin = ''; }
    wrapRelay();
  }

  /* the relay: add the person's sign-in (the site's pages send the team token, which the relay takes only from the site) */
  function wrapRelay() {
    if (wrapped || !relayOrigin || typeof window.fetch !== 'function') return;
    wrapped = true;
    var inner = window.fetch;
    window.fetch = async function (input, init) {
      var url = typeof input === 'string' ? input : (input && input.url) || '';
      if (url.indexOf(relayOrigin + '/') !== 0 || !idTokenFn) return inner(input, init);
      init = Object.assign({}, init || {});
      var h = new Headers(init.headers || (typeof input !== 'string' && input.headers) || {});
      if (!h.has('Authorization')) h.set('Authorization', 'Bearer ' + (await idTokenFn()));
      init.headers = h;
      var res = await inner(input, init);
      if (res.status === 401) {     /* an expired sign-in: once more with a fresh one */
        h.set('Authorization', 'Bearer ' + (await idTokenFn(true)));
        res = await inner(input, init);
      }
      return res;
    };
  }

  function load(key) {
    var m = MODS[key];
    if (!m) return Promise.reject(new Error('No such page in the app: ' + key));
    if (window[m.global] && (window[m.global].mount || window[m.global].ensure)) return Promise.resolve(window[m.global]);
    if (loaded[key]) return loaded[key];
    loaded[key] = (async function () {
      var text = await MDYDesk.getText(m.path, true);
      (0, eval)(text + '\n//# sourceURL=' + m.path.split('/').pop());
      var g = window[m.global];
      if (!g) throw new Error('The site’s ' + (m.label || key) + ' did not load.');
      return g;
    })();
    loaded[key]['catch'](function () { delete loaded[key]; });
    return loaded[key];
  }

  /* opt.amud (Shtender), opt.hash (English Workshop) */
  async function show(key, view, opt) {
    opt = opt || {};
    MDYDesk.watch();
    var have = hosts[key];
    if (have) {
      view.appendChild(have.el);
      MDYDesk.fixTree(have.el);
      if (key === 'shtender' && opt.amud && have.api && have.api.start) have.api.start({ title: opt.amud });
      if (key === 'shtender' && have.api && have.api.size) setTimeout(function () { try { have.api.size(); } catch (e) { } }, 0);
      return have;
    }
    var g = await load(key), el = document.createElement('div'), api = null;
    el.className = 'sphost sp-' + key;
    view.appendChild(el);
    if (key === 'shtender') {
      if (opt.amud) setQuery('amud', opt.amud);
      api = g.mount(el, C.siteUrl);
    } else if (key === 'workshop') {
      await g.mount(el);
    } else if (key === 'pace') {
      /* My Pace mounts itself beside its page's placeholder text part, inside the page's canvas: the app gives it both */
      el.innerHTML = '<div data-automation-id="CanvasLayout" class="sp-canvas"><div class="sp-anchor"><div id="' + MODS.pace.anchor + '"></div></div></div>';
      if (g.ensure) g.ensure();
    }
    MDYDesk.fixTree(el);
    hosts[key] = { el: el, api: api };
    return hosts[key];
  }

  function setQuery(k, v) {
    try { var u = new URL(location.href); u.searchParams.set(k, v); history.replaceState(history.state, '', u.toString()); } catch (e) { }
  }

  return { setup: setup, load: load, show: show };
})();
