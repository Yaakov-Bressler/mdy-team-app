/* A test page for the add-in, not part of it (see the README). It takes a list of Word steps from the page that frames it,
   only from the team's own SharePoint site and only in a document of the folder "Editing test", runs them in one Word.run,
   and answers with what it read. It has no sign-in and reads nothing that the add-in keeps. */
(function () {
  'use strict';
  var FROM = 'https://alehzayisgemara.sharepoint.com', S = document.getElementById('s'), O = document.getElementById('o');
  function here() { try { return decodeURIComponent(Office.context.document.url || ''); } catch (e) { return ''; } }
  function body(x) { var a = x.indexOf('<w:body'), z = x.indexOf('</w:body>'); return a > -1 && z > a ? x.slice(a, z) : x; }
  async function steps(L) {
    return Word.run(async function (ctx) {
      var R = { doc: ctx.document, body: ctx.document.body }, out = [];
      function at(o, path) { (path || []).forEach(function (k) { o = o[k]; }); return o; }
      function val(a) { return a && typeof a === 'object' && a.$ ? R[a.$] : a; }
      for (var i = 0; i < L.length; i++) {
        var s = L[i], t0 = Date.now();
        try {
          var o = s.of ? at(R[s.of], s.path) : null;
          if (s.do === 'call') { var r = o[s.m].apply(o, (s.args || []).map(val)); if (s.r) R[s.r] = r; await ctx.sync(); }
          else if (s.do === 'get') { R[s.r] = o; }
          else if (s.do === 'item') { o.load('items'); await ctx.sync(); out.push([i, 'items', o.items.length]); R[s.r] = o.items[s.n < 0 ? o.items.length + s.n : s.n]; if (!R[s.r]) throw new Error('no item ' + s.n); }
          else if (s.do === 'set') { o[s.k] = s.v; await ctx.sync(); }
          else if (s.do === 'load') { o.load(s.k); await ctx.sync(); out.push([i, s.k, o.toJSON()]); }
          else if (s.do === 'value') { await ctx.sync(); out.push([i, 'value', R[s.of].value]); }
          else if (s.do === 'ooxml') { var x = o.getOoxml(); await ctx.sync(); out.push([i, 'ooxml', s.full ? x.value : body(x.value)]); }
          else if (s.do === 'set?') { out.push([i, s.k + ' ' + s.v, Office.context.requirements.isSetSupported(s.k, s.v)]); }
          else throw new Error('unknown step');
        } catch (e) { out.push([i, 'ERROR', String(e && e.message || e), JSON.stringify(e && e.debugInfo || '')]); if (!s.soft) break; }
        if (Date.now() - t0 > 1500) out.push([i, 'ms', Date.now() - t0]);
      }
      return out;
    });
  }
  window.addEventListener('message', async function (ev) {
    if (ev.origin !== FROM || !ev.data || !Array.isArray(ev.data.azgSteps)) return;
    var a;
    if (!/\/Editing test\//i.test(here())) a = { err: 'Not a test document: ' + here() };
    else try { S.textContent = 'Running ' + ev.data.id; a = { out: await steps(ev.data.azgSteps) }; } catch (e) { a = { err: String(e && e.message || e) }; }
    a.id = ev.data.id; S.textContent = 'Done ' + a.id; O.textContent = JSON.stringify(a, null, 1).slice(0, 4000);
    ev.source.postMessage({ azgProbe: a }, FROM);
  });
  Office.onReady(function (i) { S.textContent = 'Ready (' + i.host + ', ' + i.platform + ').'; });
})();
