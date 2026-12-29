/* core.js - lectura del .xlsx i dades de Cuina. Sense dependències. */
(function (root) {
  'use strict';
  // ------------------------------------------------------------ utilidades
  function unesc(s) {
    return String(s)
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/&#x([0-9a-fA-F]+);/g, function (m, n) { return String.fromCodePoint(parseInt(n, 16)); })
      .replace(/&#(\d+);/g, function (m, n) { return String.fromCodePoint(parseInt(n, 10)); })
      .replace(/&amp;/g, '&');
  }
  function norm(s) {
    s = (s == null ? '' : String(s));
    if (!s) return '';
    return s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim();
  }
  function colIndex(letters) {
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }
  function attr(s, name) {
    var m = new RegExp('(?:^|\\s)' + name + '="([^"]*)"').exec(s);
    return m ? unesc(m[1]) : null;
  }
  function utf8(u8) { return new TextDecoder('utf-8').decode(u8); }

  // ------------------------------------------------------------ zip
  async function inflateRaw(u8) {
    var ds = new DecompressionStream('deflate-raw');
    var stream = new Blob([u8]).stream().pipeThrough(ds);
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }
  function openZip(buf) {
    var u8 = new Uint8Array(buf);
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    var i = u8.length - 22;
    while (i >= 0 && dv.getUint32(i, true) !== 0x06054b50) i--;
    if (i < 0) throw new Error('No es un archivo .xlsx valido (zip).');
    var count = dv.getUint16(i + 10, true);
    var p = dv.getUint32(i + 16, true);
    var entries = {};
    for (var n = 0; n < count; n++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      var method = dv.getUint16(p + 10, true);
      var csize = dv.getUint32(p + 20, true);
      var nlen = dv.getUint16(p + 28, true), elen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      var lho = dv.getUint32(p + 42, true);
      var name = utf8(u8.subarray(p + 46, p + 46 + nlen));
      entries[name] = { method: method, csize: csize, lho: lho };
      p += 46 + nlen + elen + clen;
    }
    return {
      has: function (name) { return !!entries[name]; },
      text: async function (name) {
        var e = entries[name];
        if (!e) return null;
        var nl = dv.getUint16(e.lho + 26, true), el = dv.getUint16(e.lho + 28, true);
        var start = e.lho + 30 + nl + el;
        var data = u8.subarray(start, start + e.csize);
        if (e.method === 0) return utf8(data);
        return utf8(await inflateRaw(data));
      }
    };
  }

  // ------------------------------------------------------------ xlsx
  function isDateFmt(id, code) {
    if ((id >= 14 && id <= 17) || id === 22 || (id >= 27 && id <= 36) || (id >= 50 && id <= 58)) return true;
    if (code) {
      var c = code.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '');
      return /[dmy]/i.test(c) && !/^general$/i.test(c.trim());
    }
    return false;
  }
  function parseSharedStrings(xml) {
    var out = [];
    if (!xml) return out;
    var re = /<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g, m;
    while ((m = re.exec(xml))) {
      var body = (m[1] || '').replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
      var txt = '', tr = /<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g, t;
      while ((t = tr.exec(body))) txt += unesc(t[1] || '');
      out.push(txt);
    }
    return out;
  }
  function parseStyles(xml) {
    var dateXf = [];
    if (!xml) return dateXf;
    var custom = {};
    var nf = /<numFmt\b[^>]*>/g, m;
    while ((m = nf.exec(xml))) {
      var id = attr(m[0], 'numFmtId'), code = attr(m[0], 'formatCode');
      if (id != null) custom[id] = code;
    }
    var cx = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
    if (cx) {
      var xr = /<xf\b[^>]*>/g, x;
      while ((x = xr.exec(cx[1]))) {
        var nid = parseInt(attr(x[0], 'numFmtId') || '0', 10);
        dateXf.push(isDateFmt(nid, custom[String(nid)]));
      }
    }
    return dateXf;
  }
  function parseSheet(xml, shared, dateXf, linkTargets) {
    var rows = [], links = {};
    var re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m;
    while ((m = re.exec(xml))) {
      var a = m[1], body = m[2] || '';
      var ref = attr(a, 'r');
      if (!ref) continue;
      var mm = /^([A-Z]+)(\d+)$/.exec(ref);
      if (!mm) continue;
      var c = colIndex(mm[1]), r = parseInt(mm[2], 10) - 1;
      var t = attr(a, 't'), s = attr(a, 's');
      var val = null;
      var vm = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(body);
      if (t === 'inlineStr') {
        var txt = '', tr = /<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g, tt;
        while ((tt = tr.exec(body))) txt += unesc(tt[1] || '');
        val = txt;
      } else if (vm) {
        var raw = unesc(vm[1]);
        if (t === 's') val = shared[parseInt(raw, 10)];
        else if (t === 'str') val = raw;
        else if (t === 'b') val = raw === '1' ? 'TRUE' : 'FALSE';
        else if (t === 'e') val = null;
        else {
          var num = parseFloat(raw);
          if (!isNaN(num)) val = (s != null && dateXf[parseInt(s, 10)]) ? { d: num } : num;
        }
      }
      if (val === null || val === undefined) continue;
      while (rows.length <= r) rows.push([]);
      rows[r][c] = val;
    }
    var hr = /<hyperlink\b[^>]*>/g, h;
    while ((h = hr.exec(xml))) {
      var href = attr(h[0], 'ref'), rid = attr(h[0], 'r:id');
      if (href && rid && linkTargets[rid]) links[href.split(':')[0]] = linkTargets[rid];
    }
    return { rows: rows, links: links };
  }
  async function readWorkbook(buf) {
    var zip = openZip(buf);
    var wb = await zip.text('xl/workbook.xml');
    if (!wb) throw new Error('Falta xl/workbook.xml');
    var relsXml = await zip.text('xl/_rels/workbook.xml.rels') || '';
    var relMap = {}, rr = /<Relationship\b[^>]*>/g, m;
    while ((m = rr.exec(relsXml))) { var id = attr(m[0], 'Id'), tg = attr(m[0], 'Target'); if (id && tg) relMap[id] = tg; }
    var shared = parseSharedStrings(await zip.text('xl/sharedStrings.xml'));
    var dateXf = parseStyles(await zip.text('xl/styles.xml'));
    var sheets = [], sr = /<sheet\b[^>]*>/g;
    while ((m = sr.exec(wb))) {
      var name = attr(m[0], 'name'), rid = attr(m[0], 'r:id'), state = attr(m[0], 'state');
      var tg2 = relMap[rid];
      if (!name || !tg2) continue;
      var path = tg2.charAt(0) === '/' ? tg2.substring(1) : 'xl/' + tg2;
      var xml = await zip.text(path);
      if (!xml) continue;
      var linkTargets = {};
      var relPath = path.replace(/([^\/]+)$/, '_rels/$1.rels');
      var rx = await zip.text(relPath);
      if (rx) {
        var rr2 = /<Relationship\b[^>]*>/g, q;
        while ((q = rr2.exec(rx))) {
          var qi = attr(q[0], 'Id'), qt = attr(q[0], 'Target'), qm = attr(q[0], 'TargetMode');
          if (qi && qt && qm === 'External') linkTargets[qi] = qt;
        }
      }
      var ps = parseSheet(xml, shared, dateXf, linkTargets);
      sheets.push({ name: name, hidden: state === 'hidden' || state === 'veryHidden', rows: ps.rows, links: ps.links });
    }
    return { sheets: sheets };
  }

  // ------------------------------------------------------------ dades
  function key(s) { return norm(s).replace(/[^\p{L}\p{N}]/gu, ''); }
  function txt(v) { if (v === null || v === undefined) return ''; if (typeof v === 'number') return String(Math.round(v * 1e6) / 1e6).replace('.', ','); if (typeof v === 'object') return ''; return String(v).trim(); }
  function table(wb, name) {
    var k = key(name), sh = wb.sheets.filter(function (s) { return key(s.name) === k; })[0];
    if (!sh || !sh.rows.length) return [];
    var head = []; for (var i = 0; i < sh.rows[0].length; i++) head.push(key(txt(sh.rows[0][i])));
    var out = [];
    for (var r = 1; r < sh.rows.length; r++) {
      var o = {}, any = false;
      for (var c = 0; c < head.length; c++) if (head[c]) { var v = txt((sh.rows[r] || [])[c]); if (o[head[c]] === undefined) o[head[c]] = v; if (v) any = true; }
      if (any) out.push(o);
    }
    return out;
  }
  function build(wb) {
    var d = { recipes: [], lists: [], items: [], cats: [], applied: 0, foods: [], done: {} }, by = {};
    if (!table(wb, 'RECEPTES').length && !table(wb, 'LLISTES').length) throw new Error('RECEPTES');
    table(wb, 'RECEPTES').forEach(function (r) {
      if (!r.nom) return;
      var x = { id: r.id, nom: r.nom, plat: r.plat || '', cat: r.categoria || '', cols: (r.colleccio || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean), font: r.font || '', porc: r.porcions || '',
        prep: parseInt(r.tempspreparaciomin, 10) || 0, coc: parseInt(r.tempscocciomin, 10) || 0, fav: key(r.favorit) === 'si', foto: (r.foto || '').split(/[\\/]/).pop(), notes: r.notes || '', ing: [], pas: [] };
      d.recipes.push(x); by[x.id] = x;
    });
    function ord(a, b) { return (parseFloat(a.ordre) || 0) - (parseFloat(b.ordre) || 0); }
    table(wb, 'INGREDIENTS').sort(ord).forEach(function (g) { if (by[g.id]) by[g.id].ing.push({ ap: g.apartat || '', q: g.quantitat || '', u: g.unitat || '', t: g.ingredient || '' }); });
    table(wb, 'PASSOS').sort(ord).forEach(function (p) { if (by[p.id] && p.pas) by[p.id].pas.push(p.pas); });
    d.recipes.forEach(function (r) { r.sn = norm(r.nom); r.si = norm(r.ing.map(function (g) { return g.t; }).join(' | ')); });
    d.lists = table(wb, 'LLISTES').map(function (l) { return { id: l.id, nom: l.nom }; }).reverse();
    d.cats = table(wb, 'CATEGORIES COMPRA').map(function (c) { return { nom: c.nom, img: c.imatge || '' }; });
    d.items = table(wb, 'COMPRES').filter(function (i) { return i.aliment; }).map(function (i) { return { l: i.llista, a: i.aliment, k: key(i.aliment), c: i.categoria || '', q: i.quantitat || '', u: i.mesura || '', m: i.marca || '', b: i.botiga || '', n: i.comentaris || '', on: key(i.agafat) === 'si' }; });
    d.air = table(wb, 'AIRFRYER').filter(function (a) { return a.menjar; }).map(function (a) { return { n: a.menjar, t: a.temperatura || '', m: a.temps || '', p: a.precal || '', v: a.voltar || '', c: a.comentaris || '', s: norm(a.menjar + ' | ' + (a.comentaris || '')) }; });
    table(wb, 'MOBIL').forEach(function (m) { if (key(m.clau) === 'aplicat') d.applied = parseInt(m.valor, 10) || 0; else if (/^C\|/.test(m.clau || '')) d.done[m.clau.substring(2)] = parseInt(m.valor, 10) || 0; });
    d.foods = table(wb, 'ALIMENTS').filter(function (f) { return f.nom; }).map(function (f) { return { a: f.nom, k: key(f.nom), c: f.categoria || '', u: f.mesura || '', m: f.marca || '', b: f.botiga || '' }; });
    return d;
  }

  // ------------------------------------------------------------ quantitats (igual que al programa del PC)
  var NUM = /\d+\s+\d+\/\d+|\d+\/\d+|\d+(?:[.,]\d+)?/g, METRIC = /^(kgs?|grams|gramos?|grs?|g|mls?|cls?|dls?|l|cps?|ctas?|cdt?as?)$/i;
  function val(s) { var t = 0; s.trim().split(/\s+/).forEach(function (p) { var f = p.split('/'), a = parseFloat(f[0].replace(',', '.')); if (isNaN(a)) return; if (f.length === 2 && parseFloat(f[1])) a /= parseFloat(f[1]); t += a; }); return t; }
  function dec(v, n) { return String(Math.round(v * Math.pow(10, n)) / Math.pow(10, n)).replace('.', ','); }
  function nice(v, metric) {
    if (metric) return v >= 20 ? dec(v, 0) : dec(v, 1);
    var fl = Math.floor(v + 1e-6), fr = v - fl, fs = [0, .25, 1 / 3, .5, 2 / 3, .75], tx = ['', '1/4', '1/3', '1/2', '2/3', '3/4'];
    for (var i = 0; i < fs.length; i++) if (Math.abs(fr - fs[i]) < .02) return i === 0 ? String(fl) : (fl > 0 ? fl + ' ' : '') + tx[i];
    return dec(v, v < 1 ? 2 : 1);
  }
  function show(g, k) {
    if (!g.q) return { b: '', r: g.t };
    var m = METRIC.test(g.u), b = Math.abs(k - 1) < 1e-9 ? g.q : g.q.replace(NUM, function (x) { return nice(val(x) * k, m); });
    return m ? { b: b + ' ' + g.u, r: g.t } : { b: b, r: (g.u ? g.u + ' ' : '') + g.t };
  }
  function basePorc(p) { var m = /\d+/.exec(p); return m ? parseInt(m[0], 10) : 0; }
  function porcText(p, k) { if (!basePorc(p)) return Math.abs(k - 1) < 1e-9 ? '' : '× ' + nice(k, false); return p.replace(/\d+(\s*[-–a]\s*\d+)?/, function (m) { return m.replace(/\d+/g, function (x) { return nice(parseInt(x, 10) * k, false); }); }); }

  // marques: la més recent guanya; les que el PC ja ha aplicat s'obliden
  function merge(a, b, applied) {
    var o = {}; [a, b].forEach(function (s) { Object.keys(s || {}).forEach(function (l) { Object.keys(s[l] || {}).forEach(function (f) { var e = s[l][f]; if (!e || !(e.t > (applied || 0))) return; o[l] = o[l] || {}; if (!o[l][f] || o[l][f].t < e.t) o[l][f] = { a: !!e.a, t: e.t }; }); }); }); return o;
  }

  // productes afegits, canviats o trets amb el mòbil: per llista i aliment, el més recent guanya; el que el PC ja ha passat a l'Excel s'oblida
  function mergeChg(a, b, done) {
    var o = {}; [a, b].forEach(function (s) { Object.keys(s || {}).forEach(function (l) { Object.keys(s[l] || {}).forEach(function (k) { var e = s[l][k]; if (!e || !e.a || !(e.t > ((done || {})[l + '|' + k] || 0))) return; o[l] = o[l] || {}; if (!o[l][k] || o[l][k].t < e.t) o[l][k] = e; }); }); }); return o;
  }
  function anyNew(a, b) { return Object.keys(a).some(function (l) { return Object.keys(a[l]).some(function (k) { var e = b && b[l] && b[l][k]; return !e || e.t < a[l][k].t; }); }); }
  function shopItems(d, chg, l) {
    var o = d.items.filter(function (i) { return i.l === l; }), c = chg[l] || {};
    Object.keys(c).forEach(function (k) {
      var e = c[k]; if (!(e.t > (d.done[l + '|' + k] || 0))) return; var x = -1; o.forEach(function (i, n) { if (i.k === k) x = n; }); if (e.x) { o = o.filter(function (i) { return i.k !== k; }); return; }
      if (x >= 0) { var z = Object.assign({}, o[x]); z.q = e.q || ''; z.u = e.u || ''; z.n = e.n || ''; o[x] = z; return; }
      var f = d.foods.filter(function (y) { return y.k === k; })[0]; o.push({ l: l, a: f ? f.a : e.a, k: k, c: f ? f.c : e.c || '', q: e.q || '', u: e.u || '', m: f ? f.m : '', b: f ? f.b : '', n: e.n || '', on: false });
    }); return o;
  }

  var api = { mergeChg: mergeChg, anyNew: anyNew, shopItems: shopItems, readWorkbook: readWorkbook, build: build, norm: norm, key: key, show: show, basePorc: basePorc, porcText: porcText, merge: merge };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.CuinaCore = api;
})(typeof self !== 'undefined' ? self : this);
