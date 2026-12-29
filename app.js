/* app.js - Cuina: receptes (consulta) i llista de la compra (marcar i afegir) des d'OneDrive. */
(function () {
  'use strict';
  var CFG = window.CUINA_CONFIG, Core = window.CuinaCore, VERSION = 'v5';
  var G = 'https://graph.microsoft.com/v1.0', SCOPES = 'Files.Read Files.ReadWrite.AppFolder offline_access';
  var AUTH = CFG.authority.replace(/\/$/, ''), REDIRECT = (location.origin + location.pathname).replace(/index\.html$/, ''), MARKS = 'cuina_marques.json';

  // ------------------------------------------------------------------ utilitats
  function $(s, r) { return (r || document).querySelector(s); }
  function el(tag, props, kids) {
    var e = document.createElement(tag);
    Object.keys(props || {}).forEach(function (k) { var v = props[k]; if (v === null || v === undefined) return; if (k === 'class') e.className = v; else if (k === 'text') e.textContent = v; else if (k.indexOf('on') === 0) e.addEventListener(k.substring(2), v); else e.setAttribute(k, v); });
    (kids || []).forEach(function (c) { if (c) e.appendChild(typeof c === 'string' ? document.createTextNode(c) : c); }); return e;
  }
  function ls(k, v) { try { if (v === undefined) return localStorage.getItem('cuina.' + k); if (v === null) localStorage.removeItem('cuina.' + k); else localStorage.setItem('cuina.' + k, v); } catch (e) { } return null; }
  function lsj(k) { try { return JSON.parse(ls(k) || 'null'); } catch (e) { return null; } }
  function b64url(buf) { var s = ''; new Uint8Array(buf).forEach(function (b) { s += String.fromCharCode(b); }); return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
  function rnd(n) { var a = new Uint8Array(n); crypto.getRandomValues(a); return b64url(a); }
  function encPath(p) { return String(p).split(/[\\/]/).filter(Boolean).map(encodeURIComponent).join('/'); }

  var lang = ls('lang') === 'es' ? 'es' : 'ca';
  function T(ca, es) { return lang === 'es' ? es : ca; }

  // ------------------------------------------------------------------ memòria del dispositiu
  var dbp = null;
  function db() { if (!dbp) dbp = new Promise(function (res, rej) { var r = indexedDB.open('cuina-cache', 1); r.onupgradeneeded = function () { r.result.createObjectStore('kv'); }; r.onsuccess = function () { res(r.result); }; r.onerror = function () { rej(r.error); }; }); return dbp; }
  async function kvGet(k) { try { var d = await db(); return await new Promise(function (res) { var r = d.transaction('kv').objectStore('kv').get(k); r.onsuccess = function () { res(r.result); }; r.onerror = function () { res(undefined); }; }); } catch (e) { return undefined; } }
  async function kvSet(k, v) { try { var d = await db(); await new Promise(function (res) { var t = d.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = t.onerror = t.onabort = res; }); } catch (e) { } }
  async function kvClear() { try { var d = await db(); await new Promise(function (res) { var t = d.transaction('kv', 'readwrite'); t.objectStore('kv').clear(); t.oncomplete = t.onerror = res; }); } catch (e) { } }

  // ------------------------------------------------------------------ inici de sessió (OAuth2 + PKCE)
  var tok = lsj('tok');
  async function login() {
    var v = rnd(48), st = rnd(16), ch = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(v)));
    ls('pkce', JSON.stringify({ v: v, s: st }));
    location.href = AUTH + '/oauth2/v2.0/authorize?' + new URLSearchParams({ client_id: CFG.clientId, response_type: 'code', redirect_uri: REDIRECT, response_mode: 'query', scope: SCOPES, code_challenge: ch, code_challenge_method: 'S256', state: st, prompt: 'select_account' });
  }
  async function tokenRequest(p) {
    p.client_id = CFG.clientId; p.scope = SCOPES;
    var r = await fetch(AUTH + '/oauth2/v2.0/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(p).toString() }), j = await r.json();
    if (!r.ok) { var e = new Error(j.error_description || j.error || 'token'); e.code = j.error; throw e; }
    tok = { access: j.access_token, exp: Date.now() + (j.expires_in || 3600) * 1000, refresh: j.refresh_token || (tok && tok.refresh) }; ls('tok', JSON.stringify(tok));
  }
  async function handleRedirect() {
    var q = new URLSearchParams(location.search); if (!q.get('code') && !q.get('error')) return;
    var saved = lsj('pkce'); history.replaceState(null, '', REDIRECT); ls('pkce', null);
    if (q.get('error')) throw new Error(q.get('error_description') || q.get('error'));
    if (!saved || saved.s !== q.get('state')) throw new Error(T("L'inici de sessió no és vàlid. Torna-ho a provar.", 'El inicio de sesión no es válido. Vuelve a intentarlo.'));
    await tokenRequest({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: REDIRECT, code_verifier: saved.v });
  }
  var refreshing = null;
  async function getToken(force) {
    if (tok && !force && tok.exp - 60000 > Date.now()) return tok.access;
    if (tok && tok.refresh) {
      if (!refreshing) refreshing = tokenRequest({ grant_type: 'refresh_token', refresh_token: tok.refresh }).finally(function () { refreshing = null; });
      try { await refreshing; return tok.access; } catch (e) { if (e.code === 'invalid_grant' || e.code === 'interaction_required') { tok = null; ls('tok', null); } else throw e; }
    }
    var err = new Error('login'); err.code = 'NEEDLOGIN'; throw err;
  }
  async function gf(url, opt) { for (var i = 0; ; i++) { var t = await getToken(i === 1), o = Object.assign({}, opt); o.headers = Object.assign({ Authorization: 'Bearer ' + t }, o.headers); var r = await fetch(url.indexOf('https:') === 0 ? url : G + url, o); if (r.status !== 401 || i) return r; } }
  async function gj(url) { var r = await gf(url); if (r.status === 404) return null; if (!r.ok) throw new Error('OneDrive ' + r.status); return r.json(); }
  async function content(meta, url) { var u = meta && meta['@microsoft.graph.downloadUrl'], r = null; if (u) try { r = await fetch(u); } catch (e) { } if (!r || !r.ok) r = await gf(url); if (!r.ok) throw new Error('OneDrive ' + r.status); return r; }

  // ------------------------------------------------------------------ on és Cuina.xlsx
  async function hasPhotos(pid) { var j = await gj('/me/drive/items/' + pid + '/children?$top=200&$select=id,name,folder'); var f = j && (j.value || []).filter(function (x) { return x.folder && x.name.toLowerCase() === 'fotos'; })[0]; return f ? f.id : ''; }
  async function locate() {
    var j = await gj("/me/drive/root/search(q='Cuina.xlsx')?$top=50&$select=id,name,parentReference,lastModifiedDateTime,file"), best = null;
    var l = ((j && j.value) || []).filter(function (x) { return x.name.toLowerCase() === 'cuina.xlsx' && x.parentReference && x.parentReference.id; }).sort(function (a, b) { return a.lastModifiedDateTime < b.lastModifiedDateTime ? 1 : -1; });
    for (var i = 0; i < l.length && i < 8 && !best; i++) { var f = await hasPhotos(l[i].parentReference.id); if (f) best = { x: l[i].id, f: f }; }
    if (best) ls('where', JSON.stringify(best)); return best;
  }
  async function locatePath(p) {
    p = p.replace(/^[A-Za-z]:/, '').replace(/^[\\/]*OneDrive[^\\/]*[\\/]/i, '').replace(/[\\/]*Cuina\.xlsx$/i, '');
    var m = await gj('/me/drive/root:/' + encPath(p + '/Cuina.xlsx') + '?$select=id,parentReference'); if (!m) return null;
    var w = { x: m.id, f: m.parentReference ? await hasPhotos(m.parentReference.id) : '' }; ls('where', JSON.stringify(w)); return w;
  }

  // ------------------------------------------------------------------ dades
  var D = null, etag = '', updated = 0, offline = false, needLogin = false, busy = false;
  async function load(force) {
    if (busy) return; busy = true;
    try {
      if (!D) { var c = await kvGet('data'); if (c && c.d) { D = c.d; etag = c.etag; updated = c.t; show(); } }
      var w = lsj('where'), m = w && await gj('/me/drive/items/' + w.x + '?$select=id,eTag,lastModifiedDateTime,@microsoft.graph.downloadUrl');
      if (!m) { w = await locate(); if (!w) { if (D) throw new Error('404'); askPath(); return; } m = await gj('/me/drive/items/' + w.x + '?$select=id,eTag,lastModifiedDateTime,@microsoft.graph.downloadUrl'); }
      if (force || !D || !D.foods || m.eTag !== etag) { var b = await (await content(m, '/me/drive/items/' + w.x + '/content')).arrayBuffer(); D = Core.build(await Core.readWorkbook(b)); etag = m.eTag; }
      updated = Date.now(); offline = needLogin = false; await kvSet('data', { d: D, etag: etag, t: updated }); show();
      sync(); photos(w.f);
    } catch (e) {
      if (e.code === 'NEEDLOGIN') { if (D) { needLogin = true; } else showLogin(); }
      else if (D) offline = true; else showLogin(T("No s'han pogut carregar les dades: ", 'No se han podido cargar los datos: ') + e.message, true);
      banner();
    } finally { busy = false; }
  }

  // fotos: es desen al dispositiu per poder-les veure sense connexió
  var urls = {}, phBusy = false;
  async function photo(name) { if (!name) return ''; var k = name.toLowerCase(); if (urls[k]) return urls[k]; var c = await kvGet('ph:' + k); if (!c || !c.b) return ''; if (!urls[k]) urls[k] = URL.createObjectURL(c.b); return urls[k]; }
  async function photos(fid) {
    if (phBusy || !fid) return; phBusy = true;
    try {
      var need = {}, all = []; D.recipes.forEach(function (r) { if (r.foto) need[r.foto.toLowerCase()] = 1; });
      var u = '/me/drive/items/' + fid + '/children?$top=200&$select=id,name,eTag,@microsoft.graph.downloadUrl';
      while (u) { var j = await gj(u); if (!j) break; all = all.concat(j.value || []); u = j['@odata.nextLink']; }
      all = all.filter(function (x) { return need[x.name.toLowerCase()]; });
      var work = async function () { var x; while ((x = all.shift())) { var k = x.name.toLowerCase(), c = await kvGet('ph:' + k); if (c && c.e === x.eTag) continue; try { var b = await (await content(x, '/me/drive/items/' + x.id + '/content')).blob(); await kvSet('ph:' + k, { e: x.eTag, b: b }); if (urls[k]) { URL.revokeObjectURL(urls[k]); delete urls[k]; } paint(k); } catch (e) { } } };
      await Promise.all([work(), work(), work(), work()]);
    } catch (e) { } finally { phBusy = false; }
  }
  function img(name, cls) { var i = el('img', { class: 'ph no ' + (cls || ''), src: 'icons/plats.png', alt: '', 'data-ph': (name || '').toLowerCase(), loading: 'lazy' }); setImg(i); return i; }
  async function setImg(i) { var u = await photo(i.getAttribute('data-ph')); if (u) { i.src = u; i.classList.remove('no'); } }
  function paint(k) { document.querySelectorAll('img[data-ph]').forEach(function (i) { if (i.getAttribute('data-ph') === k) setImg(i); }); }

  // ------------------------------------------------------------------ marques de la compra
  var marks = lsj('marks') || {}, chg = lsj('chg') || {}, pending = ls('pend') === '1', syncT = 0, syncing = false;
  function saveMarks() { ls('marks', JSON.stringify(marks)); ls('chg', JSON.stringify(chg)); ls('pend', pending ? '1' : null); }
  function isOn(i) { var e = marks[i.l] && marks[i.l][i.k]; return e && e.t > (D.applied || 0) ? e.a : i.on; }
  function toggle(i) {
    var v = !isOn(i), l = marks[i.l] = marks[i.l] || {}, prev = l[i.k] ? l[i.k].t : 0;
    l[i.k] = { a: v, t: Math.max(Date.now(), prev + 1, (D.applied || 0) + 1) }; pending = true; saveMarks(); clearTimeout(syncT); syncT = setTimeout(sync, 900);
  }
  function itemsOf(l) { return D.foods ? Core.shopItems(D, chg, l) : D.items.filter(function (i) { return i.l === l; }); }
  function change(l, k, e) { var o = chg[l] = chg[l] || {}, prev = o[k] ? o[k].t : 0; e.t = Math.max(Date.now(), prev + 1, (D.done[l + '|' + k] || 0) + 1); o[k] = e; pending = true; saveMarks(); clearTimeout(syncT); syncT = setTimeout(sync, 1500); }
  async function sync() {
    if (syncing || !D) return; syncing = true; var ver = JSON.stringify([marks, chg]);
    try {
      var url = '/me/drive/special/approot:/' + MARKS, m = await gj(url + '?$select=id,eTag,@microsoft.graph.downloadUrl'), rem = {}, remC = {};
      if (m) try { var js = JSON.parse(await (await content(m, url + ':/content')).text()); rem = js.marques || {}; remC = js.canvis || {}; } catch (e) { if (!(e instanceof SyntaxError)) throw e; }
      var now = Core.merge(marks, rem, D.applied), out = JSON.stringify(now), nowC = Core.mergeChg(chg, remC, D.done);
      if (pending && out !== JSON.stringify(Core.merge(rem, {}, D.applied)) || Core.anyNew(nowC, remC)) { var r = await gf(url + ':/content', { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ versio: 1, marques: now, canvis: nowC }) }); if (!r.ok) throw new Error('OneDrive ' + r.status); }
      if (JSON.stringify([marks, chg]) === ver) { pending = false; marks = now; chg = nowC; } else { marks = Core.merge(marks, now, D.applied); chg = Core.mergeChg(chg, nowC, D.done); clearTimeout(syncT); syncT = setTimeout(sync, 600); }
      saveMarks(); offline = false; if (view === 'C') drawShop();
    } catch (e) { if (e.code === 'NEEDLOGIN') needLogin = true; else offline = true; } finally { syncing = false; banner(); }
  }

  // ------------------------------------------------------------------ pantalles
  var view = ls('view') || (Math.min(innerWidth, innerHeight) >= 600 ? 'R' : 'C'), F = { q: '', p: '', c: '', l: '', f: false }, cur = null, K = 1, step = -1, fs = parseFloat(ls('fs')) || 1, hide = ls('hide') === '1', shop = '';
  function banner() {
    var b = $('#banner'); b.onclick = null; b.hidden = !(needLogin || offline);
    if (needLogin) { b.textContent = T('La sessió ha caducat. Toca aquí per tornar a entrar.', 'La sesión ha caducado. Toca aquí para volver a entrar.'); b.onclick = login; }
    else if (offline) b.textContent = pending ? T("Sense connexió. Els canvis es desaran quan en tinguis.", 'Sin conexión. Los cambios se guardarán cuando la tengas.') : T('Sense connexió: es mostren les últimes dades.', 'Sin conexión: se muestran los últimos datos.');
  }
  function showLogin(msg, retry) {
    $('#app').hidden = true; $('#rec').hidden = true; $('#login').hidden = false; $('#lpath').hidden = true; $('#lbtn').hidden = false; $('#lmsg').textContent = msg || '';
    $('#lhelp').textContent = T("L'app llegeix el teu OneDrive i només pot escriure a la seva pròpia carpeta, on desa els canvis de la llista de la compra.", 'La app lee tu OneDrive y solo puede escribir en su propia carpeta, donde guarda los cambios de la lista de la compra.');
    $('#lbtn').textContent = retry && tok ? T('Torna-ho a provar', 'Volver a intentarlo') : T('Entrar amb Microsoft', 'Entrar con Microsoft'); $('#lbtn').onclick = retry && tok ? function () { location.reload(); } : login;
  }
  function askPath(msg) {
    showLogin(msg || T("No trobo Cuina.xlsx al teu OneDrive. Escriu la carpeta on és:", 'No encuentro Cuina.xlsx en tu OneDrive. Escribe la carpeta donde está:')); $('#lbtn').hidden = true; $('#lpath').hidden = false; $('#lpl').textContent = T('Per exemple: Carpeta\\Gestor cuina', 'Por ejemplo: Carpeta\\Gestor cuina'); $('#lpb').textContent = T('Obrir', 'Abrir');
    $('#lpath').onsubmit = async function (e) { e.preventDefault(); try { var w = await locatePath($('#lpi').value.trim()); if (w) location.reload(); else askPath(T('En aquesta carpeta no hi ha cap Cuina.xlsx.', 'En esta carpeta no hay ningún Cuina.xlsx.')); } catch (x) { askPath(x.message); } };
  }
  function show() { $('#login').hidden = true; $('#app').hidden = false; document.documentElement.lang = lang; labels(); setView(view); banner(); if (cur) { cur = D.recipes.filter(function (r) { return r.id === cur.id; })[0] || null; } route(true); }
  function setView(v) { view = v; ls('view', v); $('#vR').hidden = v !== 'R'; $('#vC').hidden = v !== 'C'; $('#vA').hidden = v !== 'A'; [['#tR', 'R'], ['#tC', 'C'], ['#tA', 'A']].forEach(function (x) { if (x[1] === v) $(x[0]).setAttribute('aria-current', 'page'); else $(x[0]).removeAttribute('aria-current'); }); if (v === 'R') drawGrid(); else if (v === 'A') drawAir(); else drawShop(); }
  // taula de l'Airfryer
  function drawAir() {
    var w = Core.norm($('#aq').value).split(/\s+/).filter(Boolean), all = D.air || [], l = all.filter(function (a) { return w.every(function (x) { return a.s.indexOf(x) >= 0; }); }).sort(function (a, b) { return a.n.localeCompare(b.n, 'ca'); });
    function yes(v) { return Core.key(v) === 'si'; } function num(v, u) { return /^[\d\s.,\-–a]+$/.test(v) && /\d/.test(v) ? v.replace(/\s*[-–]\s*/g, '–') + u : v; }
    function tag(v, a, b) { return v ? el('span', { class: 'tg' + (yes(v) ? ' si' : ''), text: yes(v) ? a : Core.key(v) === 'no' ? b : a + ': ' + v }) : null; }
    $('#acnt').textContent = l.length + (l.length === 1 ? T(' menjar', ' comida') : T(' menjars', ' comidas'));
    $('#air').replaceChildren.apply($('#air'), l.map(function (a) { return el('div', { class: 'af' }, [el('b', { text: a.n }), el('div', { class: 'av' }, [a.t ? el('span', { text: num(a.t, ' °C') }) : null, a.m ? el('span', { text: num(a.m, ' min') }) : null]), a.p || a.v ? el('div', { class: 'tgs' }, [tag(a.p, T('Preescalfar', 'Precalentar'), T('Sense preescalfar', 'Sin precalentar')), tag(a.v, T('Voltar', 'Dar la vuelta'), T('Sense voltar', 'Sin dar la vuelta'))]) : null, a.c ? el('p', { text: a.c }) : null]); }));
    if (!l.length) $('#air').appendChild(el('p', { class: 'none', text: all.length ? T('Cap menjar coincideix.', 'Ninguna comida coincide.') : T('La taula encara és buida.', 'La tabla todavía está vacía.') }));
  }
  function opts(sel, first, vals, cv) { sel.replaceChildren(el('option', { value: '', text: first })); vals.forEach(function (v) { sel.appendChild(el('option', { value: v, text: v })); }); sel.value = cv; if (sel.selectedIndex < 0) sel.value = ''; sel.classList.toggle('on', !!sel.value); return sel.value; }
  function uniq(a) { return a.filter(function (x, i) { return x && a.indexOf(x) === i; }).sort(function (x, y) { return x.localeCompare(y, 'ca'); }); }
  function labels() {
    $('#tR span').textContent = T('Receptes', 'Recetas'); $('#tC span').textContent = 'Compra'; $('#tA span').textContent = 'Airfryer'; $('#aq').placeholder = T('Cerca un menjar', 'Busca una comida'); $('#aq').setAttribute('aria-label', $('#aq').placeholder); $('#mbtn').setAttribute('aria-label', T('Menú', 'Menú'));
    $('#q').placeholder = T('Cerca per nom o ingredient', 'Busca por nombre o ingrediente'); $('#q').setAttribute('aria-label', $('#q').placeholder); $('#fF').setAttribute('aria-label', T('Només favorits', 'Solo favoritos')); $('#ls').setAttribute('aria-label', T('Llista', 'Lista'));
    F.p = opts($('#fP'), T('Tots els plats', 'Todos los platos'), uniq(D.recipes.map(function (r) { return r.plat; })), F.p); F.c = opts($('#fC'), T('Categories', 'Categorías'), uniq(D.recipes.map(function (r) { return r.cat; })), F.c); F.l = opts($('#fL'), T('Col·leccions', 'Colecciones'), uniq([].concat.apply([], D.recipes.map(function (r) { return r.cols; }))), F.l);
  }
  function drawGrid() {
    var w = Core.norm(F.q).split(/\s+/).filter(Boolean), l = D.recipes.filter(function (r) { return (!F.p || r.plat === F.p) && (!F.c || r.cat === F.c) && (!F.l || r.cols.indexOf(F.l) >= 0) && (!F.f || r.fav) && w.every(function (x) { return r.sn.indexOf(x) >= 0 || r.si.indexOf(x) >= 0; }); })
      .sort(function (a, b) { var x = w.length && w.every(function (q) { return a.sn.indexOf(q) >= 0; }) ? 0 : 1, y = w.length && w.every(function (q) { return b.sn.indexOf(q) >= 0; }) ? 0 : 1; return x - y || a.nom.localeCompare(b.nom, 'ca'); });
    $('#cnt').textContent = l.length + (l.length === 1 ? T(' recepta', ' receta') : T(' receptes', ' recetas'));
    $('#grid').replaceChildren.apply($('#grid'), l.map(function (r) { return el('button', { class: 'card', onclick: function () { location.hash = 'r' + r.id; } }, [img(r.foto), el('div', {}, [el('b', { text: (r.fav ? '♥ ' : '') + r.nom }), el('span', { text: [r.plat, r.cat].filter(Boolean).join(' · ') })])]); }));
    if (!l.length) $('#grid').appendChild(el('p', { class: 'none', text: T('Cap recepta coincideix.', 'Ninguna receta coincide.') }));
  }

  // --- recepta
  var lock = null;
  async function wake(on) { try { if (on && 'wakeLock' in navigator && !lock) { lock = await navigator.wakeLock.request('screen'); lock.addEventListener('release', function () { lock = null; }); if (!cur) wake(false); } else if (!on && lock) { var l = lock; lock = null; await l.release(); } } catch (e) { } }
  function route(keep) {
    var ad = location.hash === '#afegir' && D && D.foods && D.lists.length; if (ad) { if ($('#add').hidden) { view = 'C'; openAdd(); } } else if (!$('#add').hidden) { $('#add').hidden = true; document.body.style.overflow = ''; if (view === 'C') drawShop(); }
    if (ad) { cur = null; $('#rec').hidden = true; return; }
    var m = /^#r(\d+)$/.exec(location.hash), r = m && D && D.recipes.filter(function (x) { return x.id === m[1]; })[0];
    if (!r) { cur = null; $('#rec').hidden = true; document.body.style.overflow = ''; wake(false); return; }
    if (!keep || !cur || cur.id !== r.id) { K = 1; step = -1; } cur = r; drawRec(); wake(true);
  }
  function mins(n) { var h = Math.floor(n / 60), m = n % 60; return [h ? h + (h === 1 ? ' hora' : T(' hores', ' horas')) : '', m ? m + T(' minuts', ' minutos') : ''].filter(Boolean).join(' '); }
  function setFs(d) { fs = Math.min(1.7, Math.max(.8, Math.round((fs + d) * 100) / 100)); ls('fs', String(fs)); $('#rec').style.setProperty('--fs', fs); }
  // --- enviar la recepta: text amb les quantitats que es veuen a la pantalla
  function recText(r) {
    var o = [r.nom.toUpperCase(), ''], ap = '', pt = Core.porcText(r.porc, K), n = o.length;
    if (pt) o.push((pt.charAt(0) === '×' ? T('Quantitats ', 'Cantidades ') : T('Porcions: ', 'Porciones: ')) + pt); if (r.prep) o.push(T('Preparació: ', 'Preparación: ') + mins(r.prep)); if (r.coc) o.push(T('Cocció: ', 'Cocción: ') + mins(r.coc)); if (o.length > n) o.push('');
    if (r.ing.length) { o.push(T('INGREDIENTS', 'INGREDIENTES')); r.ing.forEach(function (g) { if (g.ap !== ap) { ap = g.ap; if (ap) o.push('', ap + ':'); } var s = Core.show(g, K); o.push('- ' + (s.b ? s.b + ' ' : '') + s.r); }); o.push(''); }
    if (r.pas.length) { o.push(T('PREPARACIÓ', 'PREPARACIÓN')); r.pas.forEach(function (p, i) { o.push((i + 1) + '. ' + p); }); o.push(''); }
    if (r.notes) o.push(T('NOTES', 'NOTAS'), r.notes, ''); if (r.font) o.push(T('Font: ', 'Fuente: ') + r.font); return o.join('\n').trim();
  }
  function sendMail(r) { location.href = 'mailto:?subject=' + encodeURIComponent(T('Recepta: ', 'Receta: ') + r.nom) + '&body=' + encodeURIComponent(recText(r).replace(/\r?\n/g, '\r\n')); }
  async function share(r, f) { var d = { title: T('Recepta: ', 'Receta: ') + r.nom, text: recText(r) }; if (f && navigator.canShare && navigator.canShare({ files: [f] })) d.files = [f]; try { await navigator.share(d); } catch (e) { if (e.name !== 'AbortError') sendMail(r); } }
  function sendMenu(bar, r) {
    var m = $('#smenu'); if (m) { m.remove(); return; } var f = null; if (r.foto) kvGet('ph:' + r.foto.toLowerCase()).then(function (c) { if (c && c.b) { var t = c.b.type || 'image/jpeg'; f = new File([c.b], Core.norm(r.nom).replace(/[^a-z0-9]+/g, '-') + (t === 'image/png' ? '.png' : '.jpg'), { type: t }); } });
    bar.appendChild(el('div', { id: 'smenu' }, [el('button', { text: T('Enviar per correu', 'Enviar por correo'), onclick: function () { $('#smenu').remove(); sendMail(r); } }), navigator.share ? el('button', { text: r.foto ? T('Compartir amb la foto…', 'Compartir con la foto…') : T('Compartir…', 'Compartir…'), onclick: function () { $('#smenu').remove(); share(r, f); } }) : null]));
  }
  function drawRec(tops) {
    var r = cur, R = $('#rec'), dl = el('dl'), base = Core.basePorc(r.porc);
    function row(a, b) { if (b) { dl.appendChild(el('dt', { text: a })); dl.appendChild(typeof b === 'string' ? el('dd', { text: b }) : el('dd', {}, [b])); } }
    row(T('Plat', 'Plato'), r.plat); row(T('Categoria', 'Categoría'), r.cat); row(T('Col·lecció', 'Colección'), r.cols.join(', '));
    row(T('Font', 'Fuente'), /^https?:\/\//i.test(r.font) ? el('a', { href: r.font.split(/\s/)[0], target: '_blank', rel: 'noopener noreferrer', text: r.font.replace(/^https?:\/\/(www\.)?/i, '').split('/')[0] }) : r.font);
    row(T('Preparació', 'Preparación'), mins(r.prep)); row(T('Cocció', 'Cocción'), mins(r.coc));
    function adj(d) { if (base) { var n = Math.round(base * K) + d; if (n < 1) return; K = n / base; } else { if (K + d * .5 < .5) return; K += d * .5; } var t = [].map.call(R.querySelectorAll('.rbody,.cl,.cr'), function (x) { return x.scrollTop; }); drawRec(t); }
    var pt = Core.porcText(r.porc, K); row(T('Porcions', 'Porciones'), el('div', { class: 'por' }, [pt ? el('span', { text: pt }) : null, el('button', { text: '−', 'aria-label': T('Menys porcions', 'Menos porciones'), onclick: function () { adj(-1); } }), el('button', { text: '+', 'aria-label': T('Més porcions', 'Más porciones'), onclick: function () { adj(1); } }), Math.abs(K - 1) > 1e-9 ? el('button', { text: 'Original', onclick: function () { K = 1; adj(0); } }) : null]));
    var ul = el('ul', { class: 'ing' }), ap = ''; r.ing.forEach(function (g) { if (g.ap !== ap) { ap = g.ap; if (ap) ul.appendChild(el('li', { class: 'ap', text: ap + ':' })); } var s = Core.show(g, K); ul.appendChild(el('li', {}, [s.b ? el('b', { text: s.b + ' ' }) : null, s.r])); });
    var ol = el('ul', { class: 'steps' }); r.pas.forEach(function (p, i) { ol.appendChild(el('li', { text: p, class: i === step ? 'on' : null, role: 'button', tabindex: '0', onclick: function () { step = step === i ? -1 : i; [].forEach.call(ol.children, function (x, j) { x.className = j === step ? 'on' : ''; }); }, onkeydown: function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); this.click(); } } })); });
    var L = el('div', { class: 'cl' }, [el('div', { class: 'rhead' }, [img(r.foto), el('div', {}, [el('h1', { text: (r.fav ? '♥ ' : '') + r.nom }), dl])]), el('h2', { text: T('Ingredients', 'Ingredientes') }), ul, Math.abs(K - 1) > 1e-9 ? el('p', { class: 'hint', text: T('Només es recalculen les quantitats en negreta.', 'Solo se recalculan las cantidades en negrita.') }) : null]);
    var C = el('div', { class: 'cr' }, [el('h2', { text: T('Preparació', 'Preparación') }), ol, r.pas.length ? null : el('p', { text: T('Aquesta recepta no té passos.', 'Esta receta no tiene pasos.') }), r.notes ? el('div', { class: 'notes' }, [el('h2', { text: T('Notes', 'Notas') }), r.notes]) : null]);
    var sb = el('button', { class: 'ib', 'aria-label': T('Enviar la recepta', 'Enviar la receta'), 'aria-haspopup': 'true', onclick: function (e) { e.stopPropagation(); sendMenu(sb.parentNode, r); } }); sb.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="#000" stroke-width="1.8" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3.500 7l8.500 6.500L20.500 7"/></svg>';
    R.replaceChildren(el('div', { class: 'rbar' }, [el('button', { class: 'btn', text: '‹ ' + T('Receptes', 'Recetas'), onclick: function () { if (history.state && history.state.in) history.back(); else location.hash = ''; } }), el('span', { class: 'sp' }), sb, el('button', { class: 'ib', text: 'A−', 'aria-label': T('Lletra més petita', 'Letra más pequeña'), onclick: function () { setFs(-.1); } }), el('button', { class: 'ib', text: 'A+', 'aria-label': T('Lletra més gran', 'Letra más grande'), onclick: function () { setFs(.1); } })]), el('div', { class: 'rbody' }, [L, C]));
    R.hidden = false; document.body.style.overflow = 'hidden'; setFs(0); if (tops) [].forEach.call(R.querySelectorAll('.rbody,.cl,.cr'), function (x, i) { x.scrollTop = tops[i]; });
  }

  // --- compra
  function drawShop() {
    var id = ls('list'); if (!D.lists.some(function (l) { return l.id === id; })) id = D.lists.length ? D.lists[0].id : '';
    var S = $('#ls'); S.replaceChildren.apply(S, D.lists.map(function (l) { return el('option', { value: l.id, text: l.nom }); })); S.value = id; S.hidden = !D.lists.length;
    $('#fab').hidden = !id; $('#fab span').textContent = T('Afegir', 'Añadir'); $('#fab').setAttribute('aria-label', T('Afegir productes a la llista', 'Añadir productos a la lista')); var all = itemsOf(id), shops = uniq(all.map(function (i) { return i.b; })); shop = opts($('#sh'), T('Totes les botigues', 'Todas las tiendas'), shops, shop); $('#sh').hidden = shops.length < 1; $('#hd').textContent = T('Amaga els agafats', 'Ocultar los cogidos'); $('#hd').setAttribute('aria-pressed', hide);
    if (shop) all = all.filter(function (i) { return i.b === shop; });
    var box = $('#items'); box.replaceChildren(); $('#prog').hidden = !all.length; progress(all);
    if (!all.length) { box.appendChild(el('p', { class: 'none', text: D.lists.length ? T('Aquesta llista és buida.', 'Esta lista está vacía.') : T('Encara no hi ha cap llista. Crea-la al programa del PC.', 'Todavía no hay ninguna lista. Créala en el programa del PC.') })); return; }
    var ord = D.cats.map(function (c) { return c.nom; }), g = {}; all.forEach(function (i) { (g[i.c] = g[i.c] || []).push(i); });
    Object.keys(g).sort(function (a, b) { var x = ord.indexOf(a), y = ord.indexOf(b); return (x < 0 ? 999 : x) - (y < 0 ? 999 : y); }).forEach(function (c) {
      var l = g[c].filter(function (i) { return !hide || !isOn(i); }).sort(function (a, b) { return a.a.localeCompare(b.a, 'ca'); }); if (!l.length) return; var o = D.cats.filter(function (x) { return x.nom === c; })[0], ic = el('img', { src: 'icons/' + encodeURIComponent((o && o.img) || (c ? 'generic.png' : 'sense.png')), alt: '' }); ic.onerror = function () { ic.onerror = null; ic.src = 'icons/generic.png'; };
      box.appendChild(el('h2', { class: 'grp' }, [ic, c || T('Altres', 'Otros')])); l.forEach(function (i) { box.appendChild(item(i, all)); });
    });
    if (!box.children.length) box.appendChild(el('p', { class: 'none', text: T('Ja ho tens tot!', '¡Ya lo tienes todo!') }));
  }
  function progress(all) { var n = all.filter(isOn).length; $('#pbar i').style.width = (all.length ? 100 * n / all.length : 0) + '%'; $('#ptx').textContent = T(n + ' de ' + all.length + ' agafats', n + ' de ' + all.length + ' cogidos'); }
  function item(i, all) {
    var sub = [i.m, i.b, i.n].filter(Boolean).join(' · '), ck = el('span', { class: 'ck' }); ck.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="#000" stroke-width="3.5" stroke-linecap="round" stroke-linejoin="round"><path d="M4 13l5 5L20 6"/></svg>';
    var b = el('button', { class: 'it', role: 'checkbox', 'aria-checked': String(isOn(i)) }, [ck, el('b', { text: i.a }), el('span', { class: 'qt', text: i.q ? i.q + (i.u ? ' ' + i.u : '') : '' }), sub ? el('small', { text: sub }) : null]);
    b.onclick = function () { toggle(i); b.setAttribute('aria-checked', String(isOn(i))); progress(all); if (navigator.vibrate) navigator.vibrate(15); if (hide) setTimeout(drawShop, 250); }; return b;
  }

  // --- afegir productes a la llista
  var UN = [['unitat', 'unitats'], ['gram', 'grams'], ['quilo', 'quilos'], ['litre', 'litres'], ['ml', 'ml'], ['paquet', 'paquets'], ['pot', 'pots'], ['llauna', 'llaunes'], ['ampolla', 'ampolles'], ['bric', 'brics'], ['caixa', 'caixes'], ['bossa', 'bosses'], ['safata', 'safates'], ['manat', 'manats'], ['tall', 'talls'], ['dotzena', 'dotzenes']];
  function fit(q, u) { var p = UN.filter(function (x) { return x.indexOf(u) >= 0; })[0]; if (!p) return u || ''; var n = parseFloat(String(q).replace(',', '.')); return n > 0 && n <= 1 || /^\d\/\d$/.test(q) ? p[0] : p[1]; }
  function openAdd() {
    if (!$('#ls').value) drawShop(); var L = $('#ls').value, A = $('#add'), open = '', name = (D.lists.filter(function (l) { return l.id === L; })[0] || {}).nom || ''; A.hidden = false; document.body.style.overflow = 'hidden';
    var q = el('input', { type: 'search', autocomplete: 'off', spellcheck: 'false', placeholder: T('Cerca o escriu un producte', 'Busca o escribe un producto'), 'aria-label': T('Cerca o escriu un producte', 'Busca o escribe un producto'), oninput: draw }), cs = el('select', { 'aria-label': T('Categoria', 'Categoría'), onchange: draw }), body = el('div', { class: 'abody' });
    var cats = D.cats.map(function (c) { return c.nom; }); uniq(D.foods.map(function (f) { return f.c; })).forEach(function (c) { if (cats.indexOf(c) < 0) cats.push(c); }); opts(cs, T('Totes les categories', 'Todas las categorías'), cats, '');
    A.replaceChildren(el('div', { class: 'rbar' }, [el('button', { class: 'btn', text: '‹ ' + T('Llista', 'Lista'), onclick: function () { if (history.state && history.state.in) history.back(); else location.hash = ''; } }), el('b', { class: 'an', text: name })]), el('div', { class: 'tools' }, [q, cs]), body);
    function item(k) { return itemsOf(L).filter(function (i) { return i.k === k; })[0]; }
    function put(f, v) { var i = item(f.k), e = { a: f.a, c: f.c || '', q: i ? i.q : '', u: i ? i.u : f.u || '', n: i ? i.n : '' }; Object.keys(v).forEach(function (h) { e[h] = v[h]; }); e.q = String(e.q).trim().replace('.', ','); if (e.q && /^\d/.test(e.q) && !e.u) e.u = 'unitats'; e.u = fit(e.q, e.u); change(L, f.k, e); }
    function row(f) {
      var i = item(f.k), took = i && isOn(i), r = el('div', { class: 'fr' + (i ? ' in' : '') }), redo = function () { var n = row(f); r.replaceWith(n); return n; };
      var ck = el('span', { class: 'pl', 'aria-hidden': 'true', text: i ? '✓' : '+' });
      r.appendChild(el('button', { class: 'fh', 'aria-expanded': i ? String(open === f.k) : null, 'aria-label': i ? f.a + ': ' + T('a la llista', 'en la lista') : T('Afegir ', 'Añadir ') + f.a, onclick: function () {
        var was = open; if (!i) { put(f, {}); var z = item(f.k); if (z && isOn(z)) toggle(z); open = f.k; if (navigator.vibrate) navigator.vibrate(15); } else open = open === f.k ? '' : f.k;
        redo(); if (was && was !== f.k) { var o = body.querySelector('[data-k="' + was + '"]'); if (o && o.redo) o.redo(); }
      } }, [ck, el('b', { text: f.a }), el('span', { class: 'qt', text: took ? T('agafat', 'cogido') : i && i.q ? i.q + (i.u ? ' ' + i.u : '') : '' })]));
      r.setAttribute('data-k', f.k); r.redo = redo;
      if (i && open === f.k) {
        var head = r.querySelector('.qt'), upd = function () { var z = item(f.k); if (z) { head.textContent = z.q ? z.q + (z.u ? ' ' + z.u : '') : ''; us.value = unit(z.u); } };
        var unit = function (u) { var p = UN.filter(function (x) { return x.indexOf(u) >= 0; })[0]; return p ? p[1] : u || ''; };
        var us = el('select', { onchange: function () { put(f, { u: this.value }); upd(); } }, [el('option', { value: '', text: '—' })].concat(UN.map(function (u) { return el('option', { value: u[1], text: u[1] }); }))); if (i.u && !UN.some(function (x) { return x.indexOf(i.u) >= 0; })) us.appendChild(el('option', { value: i.u, text: i.u })); us.value = unit(i.u);
        r.appendChild(el('div', { class: 'fp' }, [el('label', {}, [T('Quantitat', 'Cantidad'), el('input', { type: 'text', inputmode: 'decimal', autocomplete: 'off', value: i.q, oninput: function () { put(f, { q: this.value }); upd(); } })]), el('label', {}, [T('Mesura', 'Medida'), us]),
          el('label', { class: 'w' }, [T('Comentari', 'Comentario'), el('input', { type: 'text', autocomplete: 'off', value: i.n, oninput: function () { put(f, { n: this.value.trim() }); } })]),
          el('div', { class: 'w fb2' }, [took ? el('button', { class: 'btn', text: T('Tornar a comprar', 'Volver a comprar'), onclick: function () { var z = item(f.k); if (z && isOn(z)) toggle(z); redo(); } }) : null, el('button', { class: 'btn del', text: T('Treure de la llista', 'Quitar de la lista'), onclick: function () { put(f, { x: true }); open = ''; if (D.foods.some(function (y) { return y.k === f.k; })) redo(); else draw(); } }), el('button', { class: 'btn main', text: T('Fet', 'Hecho'), onclick: function () { open = ''; redo(); } })])]));
      } return r;
    }
    function draw() {
      var t = q.value.replace(/\s+/g, ' ').trim(), w = Core.norm(t).split(' ').filter(Boolean), k = Core.key(t), extra = itemsOf(L).filter(function (i) { return !D.foods.some(function (f) { return f.k === i.k; }); }).map(function (i) { return { a: i.a, k: i.k, c: i.c, u: i.u }; }), all = D.foods.concat(extra);
      var l = all.filter(function (f) { var s = Core.norm(f.a); return (!cs.value || f.c === cs.value || w.length) && w.every(function (x) { return s.indexOf(x) >= 0; }); }), kids = [];
      if (k && !all.some(function (f) { return f.k === k; })) {
        var nm = t.charAt(0).toUpperCase() + t.slice(1), nc = el('select', { 'aria-label': T('Categoria', 'Categoría') }); opts(nc, T('Sense categoria', 'Sin categoría'), cats, cs.value);
        kids.push(el('div', { class: 'nw' }, [el('b', { text: T('Producte nou: ', 'Producto nuevo: ') + nm }), nc, el('button', { class: 'btn main', text: T('Afegir', 'Añadir'), onclick: function () { put({ a: nm, k: k, c: nc.value, u: '' }, {}); var z = item(k); if (z && isOn(z)) toggle(z); open = k; draw(); } })]));
      }
      var g = {}; l.forEach(function (f) { (g[f.c] = g[f.c] || []).push(f); });
      Object.keys(g).sort(function (a, b) { var x = cats.indexOf(a), y = cats.indexOf(b); return (x < 0 ? 999 : x) - (y < 0 ? 999 : y); }).forEach(function (c) { kids.push(el('h2', { class: 'grp', text: c || T('Altres', 'Otros') })); g[c].sort(function (a, b) { return a.a.localeCompare(b.a, 'ca'); }).forEach(function (f) { kids.push(row(f)); }); });
      body.replaceChildren.apply(body, kids); if (this === cs || this === q) body.scrollTop = 0;
    }
    draw();
  }

  // --- menú i esdeveniments
  function menu() {
    var m = $('#menu'), h = updated ? new Date(updated).toLocaleString(lang === 'es' ? 'es-ES' : 'ca-ES', { dateStyle: 'short', timeStyle: 'short' }) : '';
    m.replaceChildren(el('button', { text: T('Actualitzar', 'Actualizar'), onclick: function () { m.hidden = true; load(true); } }), el('button', { text: T('Castellano', 'Català'), onclick: function () { lang = lang === 'es' ? 'ca' : 'es'; ls('lang', lang); m.hidden = true; show(); } }),
      el('button', { text: T('Tancar la sessió', 'Cerrar la sesión'), onclick: async function () { if (pending && !confirm(T('Hi ha canvis sense desar. Vols sortir igualment?', 'Hay cambios sin guardar. ¿Quieres salir igualmente?'))) return; tok = null; ['tok', 'where', 'marks', 'chg', 'pend', 'list', 'pkce'].forEach(function (k) { ls(k, null); }); await kvClear(); location.replace(REDIRECT); } }), el('small', { text: 'Cuina ' + VERSION + (h ? ' · ' + T('dades de ', 'datos de ') + h : '') }));
    m.hidden = !m.hidden;
  }
  document.addEventListener('click', function (e) { var m = $('#smenu'); if (m && !m.contains(e.target)) m.remove(); }); $('#mbtn').onclick = function (e) { e.stopPropagation(); menu(); }; document.addEventListener('click', function (e) { if (!$('#menu').contains(e.target)) $('#menu').hidden = true; });
  $('#tR').onclick = function () { setView('R'); }; $('#tC').onclick = function () { setView('C'); sync(); }; $('#fab').onclick = function () { location.hash = 'afegir'; }; $('#tA').onclick = function () { setView('A'); }; $('#aq').oninput = drawAir;
  $('#q').oninput = function () { F.q = this.value; drawGrid(); }; [['#fP', 'p'], ['#fC', 'c'], ['#fL', 'l']].forEach(function (x) { $(x[0]).onchange = function () { F[x[1]] = this.value; this.classList.toggle('on', !!this.value); drawGrid(); }; });
  $('#fF').onclick = function () { F.f = !F.f; this.setAttribute('aria-pressed', F.f); drawGrid(); }; $('#ls').onchange = function () { ls('list', this.value); shop = ''; drawShop(); }; $('#sh').onchange = function () { shop = this.value; drawShop(); }; $('#hd').onclick = function () { hide = !hide; ls('hide', hide ? '1' : null); drawShop(); };
  addEventListener('hashchange', function () { if (location.hash && !(history.state && history.state.in)) history.replaceState({ in: 1 }, ''); if (D) route(false); });
  addEventListener('online', function () { if (D) load(); }); document.addEventListener('visibilitychange', function () { if (document.visibilityState !== 'visible') { if (pending) sync(); return; } if (cur) wake(true); if (D && Date.now() - updated > 20000) load(); });
  addEventListener('keydown', function (e) { if (e.key === 'Escape' && (cur || !$('#add').hidden)) location.hash = ''; });

  (async function () {
    if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(function () { });
    try { await handleRedirect(); } catch (e) { showLogin(String(e.message || e)); return; }
    if (!tok && !(await kvGet('data'))) { showLogin(); return; }
    if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(function () { });
    load();
  })();
})();
