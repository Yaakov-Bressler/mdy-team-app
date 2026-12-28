/* Runs a list of changes with the next version's own code: only for the team's SharePoint page that frames it, only in a
   document of the folder "Editing test". Each job: { p: paragraph number, find, replace, hebrew, back: take it out again }. */
(function () {
  'use strict';
  var FROM = 'https://alehzayisgemara.sharepoint.com', S = document.getElementById('s'), O = document.getElementById('o'), T = window.__T;
  function here() { try { return decodeURIComponent(Office.context.document.url || ''); } catch (e) { return ''; } }
  function runs(x) {
    var a = x.indexOf('<w:body'), z = x.indexOf('</w:body>'), d = new DOMParser().parseFromString(x, 'text/xml'), W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', b = d.getElementsByTagNameNS(W, 'body')[0], out = '', k = '';
    if (!b || a < 0 || z < 0) return '?';
    [].forEach.call(b.getElementsByTagNameNS(W, 'r'), function (r) {
      var up = r.parentNode, m = ''; while (up && up !== b) { if (up.localName === 'ins') m = '+' + m; if (up.localName === 'del') m = '-' + m; up = up.parentNode; }
      var pr = [].filter.call(r.childNodes, function (n) { return n.localName === 'rPr'; })[0], has = function (n) { return pr && [].some.call(pr.childNodes, function (c) { return c.localName === n; }); };
      var t = [].map.call(r.childNodes, function (n) { return n.localName === 't' || n.localName === 'delText' ? n.textContent : n.localName === 'footnoteReference' ? '\u00b9' : n.localName === 'tab' ? '\t' : ''; }).join(''); if (!t) return;
      m += (has('rtl') ? 'R' : 'L') + (has('i') ? 'i' : ''); if (m !== k) { out += '\u27e6' + m + '\u27e7'; k = m; } out += t;
    });
    return b.getElementsByTagNameNS(W, 'p').length + 'p ' + out;
  }
  async function read(p, xml) {
    return Word.run(async function (ctx) {
      var ps = ctx.document.body.paragraphs; ps.load('items/text'); ctx.document.load('changeTrackingMode'); await ctx.sync();
      var q = ps.items[p], o = q.getOoxml(), v = q.getReviewedText('Current'), w = q.getReviewedText('Original'); await ctx.sync();
      var r = { n: ps.items.length, all: ps.items.map(function (x, i) { return i === p ? '' : x.text; }).join('|'), now: v.value, orig: w.value, runs: runs(o.value), track: ctx.document.changeTrackingMode }; if (xml) r.xml = o.value; return r;
    });
  }
  function sum(s) { var h = 0; for (var i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) | 0; return h; }
  async function drop(p, texts) {
    return Word.run(async function (ctx) {
      var ps = ctx.document.body.paragraphs; ps.load('items'); await ctx.sync(); var c = ps.items[p].getTrackedChanges(); c.load('items/type,items/text,items/author,items/date'); await ctx.sync();
      var L = c.items.filter(function (x) { return texts.indexOf(x.text) > -1; }); L.reverse().forEach(function (x) { x.reject(); }); await ctx.sync(); return c.items.map(function (x) { return [x.type, x.text, x.author, x.date]; });
    });
  }
  async function marks(p) { return Word.run(async function (ctx) { var ps = ctx.document.body.paragraphs; ps.load('items'); await ctx.sync(); var c = ps.items[p].getTrackedChanges(); c.load('items/type,items/text,items/author,items/date'); await ctx.sync(); return c.items.map(function (x) { return [x.type.slice(0, 3), x.author.slice(0, 3), String(x.date).slice(5, 24), x.text]; }); }); }
  async function job(j) {
    var M0 = j.marks ? await marks(j.p) : 0;
    if (j.drop) return { p: j.p, drop: await drop(j.p, j.drop), after: (await read(j.p)).runs };
    var A = await read(j.p, j.xml), r = { p: j.p, before: A.runs }, t = T.clean(A.now), t0 = Date.now(); if (j.xml) r.xml = A.xml; if (!j.find) { r.now = t; r.track = A.track; r.n = A.n; return r; }
    var q = { text: t, md: t, it: null, picked: true }, V = T.talkVet({ paras: [q], done: [], boxes: [], who: 'Chaim Levy' }, [{ find: j.find, replace: j.replace, hebrew: !!j.hebrew }]), v = V[0];
    if (!v) { r.vet = 'no change'; return r; } r.find = v.find; r.rep = v.replace; if (v.bad) { r.vet = v.bad; return r; }
    try { r.said = await T.applyEdit(v, t); } catch (e) { r.err = e.message; } r.diag = T.diag(); r.ms = Date.now() - t0;
    var B = await read(j.p), want = t.split(v.find).join(T.unmark(v.replace).plain); r.after = B.runs; r.textRight = T.flat(T.clean(B.now)) === T.flat(want); r.sameElse = B.all === A.all && B.n === A.n; r.track = B.track; if (j.marks) { r.m0 = M0; r.m1 = await marks(j.p); } if (!r.sameElse) { var x = A.all.split('|'), y = B.all.split('|'); r.else = x.map(function (t, i) { return t === y[i] ? 0 : [i, t.slice(0, 200), (y[i] || '').slice(0, 200)]; }).filter(Boolean).slice(0, 3).concat(A.n, B.n); }
    if (!r.textRight) { r.now = B.now; r.want = want; }
    if (j.back && !r.err) { try { await T.takeOut(v.find, v.replace, T.clean(B.now)); } catch (e) { r.backErr = e.message; } if (j.marks) r.m2 = await marks(j.p); var D = await read(j.p); r.backSame = D.runs === A.runs; r.backText = D.now === A.now; if (!r.backSame) r.backRuns = D.runs; }
    return r;
  }
  window.addEventListener('message', async function (ev) {
    if (ev.origin !== FROM || !ev.data || !Array.isArray(ev.data.azgJobs)) return;
    var a = { id: ev.data.id, out: [] };
    if (!/\/Editing test\//i.test(here())) a.err = 'Not a test document: ' + here();
    else for (var i = 0; i < ev.data.azgJobs.length; i++) { S.textContent = 'Running ' + a.id + ' ' + (i + 1); try { a.out.push(await job(ev.data.azgJobs[i])); } catch (e) { a.out.push({ p: ev.data.azgJobs[i].p, err: String(e && e.message || e), info: JSON.stringify(e && e.debugInfo || '') }); } }
    S.textContent = 'Done ' + a.id; O.textContent = JSON.stringify(a, null, 1).slice(0, 4000);
    ev.source.postMessage({ azgProbe: a }, FROM);
  });
})();
