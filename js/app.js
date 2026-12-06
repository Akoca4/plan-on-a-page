/* =============================================================================
   Plan-on-a-Page (Browser) – Bedienoberfläche
   ============================================================================= */
'use strict';
(function () {
const POAP = window.POAP;
const $ = (id) => document.getElementById(id);
const qa = (sel, el) => Array.from((el || document).querySelectorAll(sel));
const esc = (s) => String(s === undefined || s === null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const LS_KEY = 'poap_browser_last';
const _t = POAP.t;
let showLastUsed = () => {};

let db = null, S = POAP.defaults(), E = null;
let src = 0, tgt = 1;
let treeSel = new Set(), treeAnchor = null, treeRows = [];
let curFRow = 0, fvList = [], fvSort = { k: 'nr', d: 1 };
let msRows = [], msSel = new Set(), msAnchor = null, msSort = { k: 'date', d: 1 }, msLoaded = false;
let pages = [], curPage = 0, model = null;

/* ------------------------------ Hilfen ------------------------------ */
function toast(msg, err) {
  const t = $('toast'); t.textContent = msg; t.className = 'toast' + (err ? ' err' : '');
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.add('hidden'), err ? 9000 : 4500);
}
function busy(on) { $('busy').classList.toggle('hidden', !on); }
const later = (fn) => new Promise((res, rej) => setTimeout(() => { try { res(fn()); } catch (e) { rej(e); } }, 30));
function lsGet() { try { return JSON.parse(localStorage.getItem(LS_KEY) || 'null'); } catch (e) { return null; } }
function lsSet() { try { localStorage.setItem(LS_KEY, JSON.stringify({ src, tgt, tpl: POAP.saveTemplate(S) })); } catch (e) { /* ohne Speicher weiter */ } }
function opt(v, t, sel) { return '<option value="' + esc(v) + '"' + (sel ? ' selected' : '') + '>' + esc(t) + '</option>'; }

/* ------------------------------ Start ------------------------------ */
function setSource(s) {
  src = +s; $('selSource').value = String(src);
  qa('[data-src]').forEach(b => b.classList.toggle('sel', +b.dataset.src === src));
  $('dropHint').textContent = src === 1 ? 'Microsoft Project: XML-Datei (in MS Project: Datei > Speichern unter > XML-Format). Eine .mpp kann der Browser nicht lesen.' : 'XER-Datei aus Primavera P6 (Datei > Exportieren > Primavera PM (XER))';
  $('fileData').accept = src === 1 ? '.xml,.mpp' : '.xer';
  $('btnLoad').textContent = src === 1 ? 'Projekt laden…' : 'XER laden…';
  S.Source = src;
}
function setTarget(t) {
  tgt = +t; $('selTarget').value = String(tgt);
  qa('[data-tgt]').forEach(b => b.classList.toggle('sel', +b.dataset.tgt === tgt));
  $('btnCreate').textContent = ['PowerPoint erstellen', 'Excel erstellen', 'Visio erstellen'][tgt];
  $('btnPpt').classList.toggle('primary', tgt === 0); $('btnXl').classList.toggle('primary', tgt === 1); $('btnVs').classList.toggle('primary', tgt === 2);
  S.Target = tgt;
  if (pages.length) refreshPreview();
}

async function loadFile(file) {
  if (!file) return;
  busy(true);
  try {
    const d = await POAP.readFile(file, src === 1 ? 'MSP' : 'XER');
    if (!d.tasks.length) throw new Error('Die Datei enthält keine Aktivitäten mit Terminen.');
    db = d;
    const last = lsGet();
    if (last && last.tpl) { const keep = { src, tgt }; S = POAP.loadTemplate(last.tpl); setSource(keep.src); setTarget(keep.tgt); }
    if (!S.LV[0].f) S.LV[0] = { f: 'WBS', to: 2, desc: false };
    E = new POAP.Engine(db, S);
    $('start').classList.add('hidden'); $('work').classList.remove('hidden');
    showTopInfo();
    fillLists(); fillForm(); applyGrouping(); msLoaded = false; pages = [];
    showTab(0);
    toast(_t('Geladen: {0}', db.source) + (last && last.tpl ? _t(' – letzte Einstellung übernommen.') : ''));
  } catch (e) { console.error(e); toast(_t('Fehler beim Laden: {0}', _t(e.message)), true); }
  busy(false);
}

function showTopInfo() {
  if (!db) return;
  $('topInfo').textContent = _t('{0}  ·  Projekt {1}  ·  {2} {3}  ·  {4} Code-Typen  ·  Data Date {5}', db.source, db.projName, db.tasks.length.toLocaleString('de-DE'),
    _t(src === 1 ? 'Vorgänge' : 'Aktivitäten'), E.codeTypes().length, POAP.fmtDate(db.recalc));
}
/* Sprache gewechselt: zusammengesetzte Texte neu schreiben */
function onLangChange(l) {
  const h = $('lnkHelp'); if (h) h.href = l === 'de' ? 'Anleitung.html' : 'Anleitung_' + l + '.html';
  showLastUsed(); showTopInfo();
  if (!E) return;
  readForm(); fillLists(); fillForm(); renderTree(); if (msLoaded) { const keep = msSel; loadMsList(); msSel = keep; renderMs(); }
  showFltValues(curFRow);
  if ($('fltInfo').textContent) testFilter();
  if (pages.length) refreshPreview();
}

/* --------------------------- Listen füllen --------------------------- */
function fillLists() {
  const types = E.codeTypes();
  const cnt = (t) => ' (' + E.typeCount(t).toLocaleString('de-DE') + ')';
  // Gruppieren
  let h = '';
  for (let g = 0; g < 5; g++) {
    h += '<tr><td>' + (g + 1) + '</td><td><select data-lv="' + g + '">' + opt('', g ? '—' : '(bitte wählen)') + opt('WBS', _t('WBS ({0} Ebenen)', db.maxWbsDepth)) +
      types.map(t => opt(t, t + cnt(t))).join('') + '</select></td><td><select data-lvto="' + g + '">' + opt(0, 'Alle') +
      [1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map(i => opt(i, i)).join('') + '</select></td><td><input type="checkbox" data-lvdesc="' + g + '"></td></tr>';
  }
  $('lvTable').querySelector('tbody').innerHTML = h;
  $('selVGrp').innerHTML = opt('0|', '(keine Obergruppe)') + opt('1|', 'nur von Hand zugewiesen') + types.map(t => opt('2|' + t, _t('aus Code: {0} (+ von Hand)', t))).join('');
  // Filter
  const fopts = opt('', '—') + POAP.FILTER_FIELDS.map(f => opt(f[0], f[1])).join('') + types.map(t => opt(t, t)).join('');
  h = '';
  for (let r = 0; r < 8; r++) h += '<tr data-fr="' + r + '"><td>' + (r + 1) + '</td><td><select data-ff="' + r + '">' + fopts + '</select></td><td><select data-fo="' + r + '">' +
    POAP.FILTER_OPS.map((o, i) => opt(i, o)).join('') + '</select></td><td><input data-fv="' + r + '"></td></tr>';
  $('fltTable').querySelector('tbody').innerHTML = h;
  // Meilensteine
  $('msCode').innerHTML = opt('', '—') + types.map(t => opt(t, t)).join('');
  $('symCode').innerHTML = opt('', '—') + types.map(t => opt(t, t)).join('');
  $('msAssign').innerHTML = opt('', 'automatisch (erster Code der Gruppierung)') + opt('-', 'nur über die Gruppierung') + types.map(t => opt(t, _t('über Code: {0}', t))).join('');
  wireDynamic();
}

function fillForm() {
  for (let g = 0; g < 5; g++) {
    qa('[data-lv="' + g + '"]')[0].value = S.LV[g].f; qa('[data-lvto="' + g + '"]')[0].value = String(S.LV[g].to); qa('[data-lvdesc="' + g + '"]')[0].checked = S.LV[g].desc;
  }
  $('optAlpha').checked = S.Alpha; $('optShowId').checked = S.ShowId; $('optShowName').checked = S.ShowName; $('optHideNoVal').checked = S.HideNoVal;
  $('optMsUp').checked = S.MsUp; $('optMsRows').checked = S.MsRows;
  $('selVGrp').value = S.VGrpMode === 2 ? '2|' + S.VGrpCode : S.VGrpMode + '|';
  if ($('selVGrp').selectedIndex < 0) $('selVGrp').value = '0|';
  $('fltOn').checked = S.FltOn; $('fltAny').value = S.FltAny ? '1' : '0'; $('fltMs').checked = S.FltMs;
  S.FLT.forEach((r, i) => { qa('[data-ff="' + i + '"]')[0].value = r.f; qa('[data-fo="' + i + '"]')[0].value = String(r.op); qa('[data-fv="' + i + '"]')[0].value = r.v; });
  $('msSrc').value = String(S.MsSrc); $('msCode').value = S.MsCode; $('msFilter').value = S.MsFilter; $('msAssign').value = S.MsAssign;
  $('msIdPrefix').value = S.MsIdPrefix; $('msMaxRow').value = S.MsMaxRow || ''; $('msGap').value = S.MsGap || ''; $('msPast').value = S.MsPast >= 0 ? S.MsPast : '';
  $('msNoDup').checked = S.MsNoDup; $('msLabels').checked = S.MsLabels; $('msClean').checked = S.LblClean; $('msRest').checked = S.MsRest;
  $('symMode').value = String(S.SymMode); $('symCode').value = S.SymCode; $('symPat').value = S.SymPattern;
  $('dTitle').value = S.Title; $('dClass').value = S.Class; $('dFrom').value = S.FromYear || ''; $('dTo').value = S.ToYear || ''; $('dDD').value = S.DataDate;
  $('dMax').value = S.MaxRows; $('dSplit').checked = S.Split; $('dHideOld').checked = S.HideOld; $('dGrid').value = String(S.XlGrid); $('dScale').value = String(S.TimeScale || 0);
}

function readForm() {
  for (let g = 0; g < 5; g++) S.LV[g] = { f: qa('[data-lv="' + g + '"]')[0].value, to: +qa('[data-lvto="' + g + '"]')[0].value, desc: qa('[data-lvdesc="' + g + '"]')[0].checked };
  // Lücken schließen: Ebenen nach einer leeren Ebene zählen nicht
  let gap = false; S.LV.forEach(l => { if (!l.f) gap = true; else if (gap) l.f = ''; });
  S.Alpha = $('optAlpha').checked; S.ShowId = $('optShowId').checked; S.ShowName = $('optShowName').checked; S.HideNoVal = $('optHideNoVal').checked;
  S.MsUp = $('optMsUp').checked; S.MsRows = $('optMsRows').checked;
  const vg = $('selVGrp').value.split('|'); S.VGrpMode = +vg[0]; S.VGrpCode = vg[1] || '';
  S.FltOn = $('fltOn').checked; S.FltAny = $('fltAny').value === '1'; S.FltMs = $('fltMs').checked;
  for (let i = 0; i < 8; i++) S.FLT[i] = { f: qa('[data-ff="' + i + '"]')[0].value, op: +qa('[data-fo="' + i + '"]')[0].value, v: qa('[data-fv="' + i + '"]')[0].value };
  S.MsSrc = +$('msSrc').value; S.MsCode = $('msCode').value; S.MsFilter = $('msFilter').value; S.MsAssign = $('msAssign').value;
  S.MsIdPrefix = $('msIdPrefix').value; S.MsMaxRow = +$('msMaxRow').value || 0; S.MsGap = +$('msGap').value || 0;
  S.MsPast = $('msPast').value === '' ? -1 : +$('msPast').value;
  S.MsNoDup = $('msNoDup').checked; S.MsLabels = $('msLabels').checked; S.LblClean = $('msClean').checked; S.MsRest = $('msRest').checked;
  S.SymMode = +$('symMode').value; S.SymCode = $('symCode').value; S.SymPattern = $('symPat').value;
  S.Title = $('dTitle').value; S.Class = $('dClass').value; S.FromYear = +$('dFrom').value || 0; S.ToYear = +$('dTo').value || 0; S.DataDate = $('dDD').value.trim();
  S.MaxRows = Math.max(5, +$('dMax').value || 18); S.Split = $('dSplit').checked; S.HideOld = $('dHideOld').checked; S.XlGrid = +$('dGrid').value; S.TimeScale = +$('dScale').value;
  S.Source = src; S.Target = tgt;
  if (E) { E.S = S; E.vgAuto = null; }
  lsSet();
}

/* --------------------------- Tabs --------------------------- */
function showTab(i) {
  qa('#tabs button').forEach(b => b.classList.toggle('on', +b.dataset.tab === i));
  qa('.pane').forEach(p => p.classList.toggle('hidden', +p.dataset.pane !== i));
  if (!E) return;
  readForm();
  if (i === 1) showFltValues(curFRow);
  if (i === 2 && !msLoaded) loadMsList();
  if (i === 4) refreshPreview();
}

/* ----------------------- 1 Gruppieren ----------------------- */
function applyGrouping() {
  readForm(); E.buildTree(); treeSel.clear(); renderTree(); msLoaded = false;
}
function renderTree() {
  const N = E.nodes;
  treeRows = E.treeOrd.slice();
  const h = [];
  for (const nd of treeRows) {
    const n = N[nd], own = !S.HIDE[n.ref];
    const cls = (treeSel.has(nd) ? 'sel ' : '') + (n.shown ? '' : 'off ') + (n.hasShownChild ? 'b' : '');
    h.push('<tr data-nd="' + nd + '" class="' + cls + '"><td class="cx">' + (own ? '[x]' : '[&nbsp;]') + '</td><td class="lbl" style="padding-left:' + (6 + 14 * (n.depth - 1)) + 'px">' +
      esc(n.label) + '</td><td>' + (n.has ? POAP.fmtDate(n.s) : '') + '</td><td>' + (n.has ? POAP.fmtDate(n.e) : '') + '</td><td class="nr">' + n.cnt + '</td><td>' + esc(E.vgroupOf(nd)) + '</td></tr>');
  }
  $('treeGrid').querySelector('tbody').innerHTML = h.join('');
  const shown = N.filter(n => n.shown).length;
  $('treeInfo').textContent = _t('{0} Bänder, {1} sichtbar', N.length, shown) + (S.FltOn ? _t('  ·  Filter aktiv: {0} Aktivitäten', E.nPass.toLocaleString('de-DE')) : '');
}
function treeToggle(nodes, val) {
  for (const nd of nodes) { const r = E.nodes[nd].ref; const on = val === undefined ? !!S.HIDE[r] : val; if (on) delete S.HIDE[r]; else S.HIDE[r] = true; }
  E.orderTree(); renderTree(); msLoaded = false; lsSet();
}
function treeAction(a) {
  const sel = [...treeSel];
  switch (a) {
    case 'all': S.HIDE = {}; E.orderTree(); renderTree(); break;
    case 'none': E.nodes.forEach(n => { if (n.parent < 0) S.HIDE[n.ref] = true; }); E.orderTree(); renderTree(); break;
    case 'on': treeToggle(sel, true); break;
    case 'off': treeToggle(sel, false); break;
    case 'sameoff': case 'sameon': {
      const labs = new Set(sel.map(nd => E.nodes[nd].level + '|' + E.nodes[nd].label));
      treeToggle(E.nodes.filter(n => labs.has(n.level + '|' + n.label)).map(n => n.i), a === 'sameon'); break; }
    case 'up': case 'down': case 'top': case 'bottom':
      if (sel.length !== 1) { toast('Bitte genau ein Band markieren.'); return; }
      E.treeMove(sel[0], { up: -1, down: 1, top: -9999, bottom: 9999 }[a]); renderTree(); break;
    case 'reset': S.ORD = {}; E.orderTree(); renderTree(); break;
  }
  msLoaded = false; lsSet();
}
function gridSelect(e, rowEl, set, rows, anchorRef, key) {
  const id = +rowEl.dataset[key];
  if (e.shiftKey && anchorRef.v !== null) {
    const a = rows.indexOf(anchorRef.v), b = rows.indexOf(id);
    if (!e.ctrlKey) set.clear();
    for (let i = Math.min(a, b); i <= Math.max(a, b); i++) set.add(rows[i]);
  } else if (e.ctrlKey || e.metaKey) { if (set.has(id)) set.delete(id); else set.add(id); anchorRef.v = id; }
  else { set.clear(); set.add(id); anchorRef.v = id; }
}

/* ----------------------- 2 Filter ----------------------- */
function showFltValues(r) {
  curFRow = r; qa('#fltTable tbody tr').forEach(tr => tr.classList.toggle('cur', +tr.dataset.fr === r));
  const f = qa('[data-ff="' + r + '"]')[0].value;
  $('fvHead').textContent = f ? _t('Werte für Zeile {0}: {1}', r + 1, _t((POAP.FILTER_FIELDS.find(x => x[0] === f) || [f, f])[1])) : _t('Werte: links in einer Zeile ein Feld wählen');
  fvList = f && E ? E.filterValueList(f) : [];
  renderFv();
}
function renderFv() {
  const inp = qa('[data-fv="' + curFRow + '"]')[0], cur = new Set(inp.value.split(';').map(s => s.trim().toLowerCase()).filter(Boolean));
  const q = $('fvFind').value.trim().toLowerCase();
  let L = fvList.filter(x => !q || (x.key + ' ' + x.desc).toLowerCase().indexOf(q) >= 0);
  const k = fvSort.k, d = fvSort.d;
  L = L.slice().sort((a, b) => (k === 'count' ? a.count - b.count : k === 'desc' ? a.desc.localeCompare(b.desc, 'de') : a.sort < b.sort ? -1 : a.sort > b.sort ? 1 : 0) * d);
  $('fvGrid').querySelector('tbody').innerHTML = L.length ? L.map(x => '<tr data-fk="' + esc(x.key) + '" class="' + (cur.has(x.key.toLowerCase()) ? 'sel' : '') + '"><td class="cx">' +
    (cur.has(x.key.toLowerCase()) ? '[x]' : '[&nbsp;]') + '</td><td class="nr">' + x.nr + '</td><td>' + esc(x.key) + '</td><td>' + esc(x.desc) + '</td><td class="nr">' + x.count.toLocaleString('de-DE') + '</td></tr>').join('')
    : '<tr><td></td><td colspan="4" class="muted">' + _t('(freie Eingabe – mehrere Werte mit ; trennen)') + '</td></tr>';
}
function fvToggle(key) {
  const inp = qa('[data-fv="' + curFRow + '"]')[0];
  let a = inp.value.split(';').map(s => s.trim()).filter(Boolean);
  const i = a.findIndex(x => x.toLowerCase() === key.toLowerCase());
  if (i >= 0) a.splice(i, 1); else a.push(key);
  inp.value = a.join('; ');
  if (!qa('[data-ff="' + curFRow + '"]')[0].value) return;
  $('fltOn').checked = true; renderFv();
}
function testFilter() {
  readForm(); E.computeFilter();
  const ms = E.db.tasks.reduce((n, t, i) => n + (t.mile && E.pass[i] ? 1 : 0), 0);
  $('fltInfo').textContent = S.FltOn ? _t('{0} von {1} Aktivitäten erfüllen den Filter (davon {2} Meilensteine).', E.nPass.toLocaleString('de-DE'), E.db.tasks.length.toLocaleString('de-DE'), ms.toLocaleString('de-DE')) : _t('Filter ist aus – alle Aktivitäten zählen.');
}

/* ----------------------- 3 Meilensteine ----------------------- */
function loadMsList() {
  readForm(); E.buildTree(); E.buildMsCandidates(); msLoaded = true; msSel.clear();
  // Zeilen-Auswahl für feste Zuordnung
  $('msRowSel').innerHTML = opt('', '(bitte Zeile wählen)') + opt('#REST', _t(POAP.REST_LABEL)) +
    E.treeOrd.filter(nd => E.nodes[nd].shown).map(nd => opt(E.nodes[nd].ref, E.nodePath(nd))).join('');
  renderMs();
}
function msCheckedNow(m) { return E.msChecked(m); }
function renderMs() {
  const T = E.db.tasks, q = $('msFind').value.trim().toLowerCase();
  msRows = E.mc.map((m, i) => i);
  const key = (i) => { const m = E.mc[i], t = T[m.ti];
    switch (msSort.k) { case 'chk': return msCheckedNow(m) ? 0 : 1; case 'id': return t.code.toLowerCase(); case 'name': return t.name.toLowerCase();
      case 'row': return m.row >= 0 ? E.treeOrd.indexOf(m.row) : 1e9; case 'stat': return t.done ? 1 : 0; case 'why': return E.msWhyText(m); default: return t.e; } };
  msRows.sort((a, b) => { const x = key(a), y = key(b); return (x < y ? -1 : x > y ? 1 : a - b) * msSort.d; });
  const h = [];
  let nChk = 0;
  for (const i of msRows) {
    const m = E.mc[i], t = T[m.ti], on = msCheckedNow(m); if (on) nChk++;
    const hit = q && (t.name.toLowerCase().indexOf(q) >= 0 || t.code.toLowerCase().indexOf(q) >= 0);
    h.push('<tr data-mi="' + i + '" class="' + (msSel.has(i) ? 'sel ' : '') + (on ? '' : 'off') + '"' + (hit ? ' style="font-weight:600"' : '') + '><td class="cx">' + (on ? '[x]' : '[&nbsp;]') + '</td><td>' + POAP.fmtDate(t.e) + '</td><td>' + esc(t.code) + '</td><td>' +
      esc(POAP.trunc(t.name, 70)) + '</td><td>' + esc(POAP.trunc(_t(E.msRowText(m)), 60)) + '</td><td>' + _t(t.done ? 'erreicht' : 'offen') + '</td><td>' + esc(_t(E.msWhyText(m))) + '</td></tr>');
  }
  $('msGrid').querySelector('tbody').innerHTML = h.join('') || '<tr><td></td><td colspan="6" class="muted">' + _t('Keine Meilensteine – Quelle wählen und „Liste laden“ klicken.') + '</td></tr>';
  $('msInfo').textContent = _t('{0} von {1} Meilensteinen gewählt', nChk, E.mc.length) + _t(S.MsUseSel ? ' (Einzelauswahl)' : ' (automatisch)');
}
function msSetChecked(indices, val) {
  // erste Änderung von Hand: aktuelle automatische Auswahl als Einzelauswahl übernehmen
  const T = E.db.tasks;
  if (!S.MsUseSel) { S.MS = {}; E.mc.forEach(m => { if (E.msChecked(m)) S.MS[T[m.ti].code] = true; }); S.MsUseSel = true; }
  for (const i of indices) { const c = T[E.mc[i].ti].code; const on = val === undefined ? !S.MS[c] : val; if (on) S.MS[c] = true; else delete S.MS[c]; }
  renderMs(); lsSet();
}
function msAction(a) {
  const all = E.mc.map((m, i) => i);
  if (a === 'all') msSetChecked(all, true);
  else if (a === 'none') msSetChecked(all, false);
  else if (a === 'on') msSetChecked([...msSel], true);
  else if (a === 'off') msSetChecked([...msSel], false);
}

/* ----------------------- 5 Vorschau ----------------------- */
function buildModel() { readForm(); model = E.buildModel(); msLoaded = false; return model; }
function refreshPreview() {
  busy(true);
  later(() => {
    buildModel();
    // Vorschau = genau die Seiten des gewählten Ziels: PowerPoint teilt für Lesbarkeit evtl. feiner auf
    if (tgt === 0 && $('pvMode').value === 'pages' && model.rows.length) pages = POAP.fitPagesReadable(E, model, 13.333, 7.5, 0.8).pages;
    else pages = POAP.renderPages(E, model, $('pvMode').value);
    curPage = Math.min(curPage, Math.max(0, pages.length - 1));
    $('pgSel').innerHTML = pages.map((p, i) => opt(i, _t('Seite {0} von {1}', i + 1, pages.length))).join('');
    $('pvInfo').textContent = _t('{0} Bänder (Zeilen), {1} Meilensteine, Zeitraum {2} – {3}, Stichtag {4}', model.rows.length, model.nMs, POAP.fmtDate(model.w0), POAP.fmtDate(model.w1 - 1), POAP.fmtDate(model.dd)) +
      (pages.length ? '' : _t('  –  keine Zeilen im Zeitraum.'));
    showPage(curPage);
  }).catch(e => { console.error(e); toast(_t('Fehler in der Vorschau: {0}', _t(e.message)), true); }).finally(() => busy(false));
}
function showPage(i) {
  const pv = $('preview');
  if (!pages.length) { pv.innerHTML = ''; return; }
  curPage = Math.max(0, Math.min(pages.length - 1, i)); $('pgSel').value = String(curPage);
  pv.innerHTML = pages[curPage].svg; scalePreview();
}
function scalePreview() {
  const z = +$('pvZoom').value / 100;
  qa('#preview svg').forEach(s => { const w = +s.getAttribute('width'), h = +s.getAttribute('height'); s.style.width = Math.round(w * z * 96 / 72) + 'px'; s.style.height = Math.round(h * z * 96 / 72) + 'px'; });
}
async function doExport(kind) {
  if (!E) { toast('Bitte zuerst die Daten laden.', true); return; }
  busy(true);
  try {
    await later(buildModel);
    if (!model.rows.length) throw new Error('Keine Zeilen im Darstellungszeitraum.');
    const name = kind === 'ppt' ? await POAP.exportPPTX(E, model) : kind === 'vs' ? await POAP.exportVSDX(E, model) : await POAP.exportExcel(E, model);
    toast(_t('{0} erstellt: {1} (im Download-Ordner).', _t({ ppt: 'PowerPoint-Datei', vs: 'Visio-Zeichnung', xl: 'Excel-Datei' }[kind]), name));
  } catch (e) { console.error(e); toast(_t('Fehler: {0}', _t(e.message)), true); }
  busy(false);
}

/* ----------------------- Verdrahtung ----------------------- */
function wireDynamic() {
  qa('#lvTable select, #lvTable input').forEach(el => el.addEventListener('change', () => { msLoaded = false; }));
  qa('#fltTable select[data-ff]').forEach(el => el.addEventListener('change', () => { showFltValues(+el.dataset.ff); }));
  qa('#fltTable input[data-fv]').forEach(el => { el.addEventListener('focus', () => showFltValues(+el.dataset.fv)); el.addEventListener('input', renderFv); });
}

function init() {
  const last = lsGet();
  if (last) { src = last.src || 0; tgt = last.tgt === undefined ? 1 : Math.max(0, Math.min(2, +last.tgt || 0)); showLastUsed = () => { $('lastUsed').textContent = _t('Zuletzt benutzt: {0} → {1} (Einstellungen werden beim Laden übernommen).', src ? 'Microsoft Project' : 'Primavera P6', ['PowerPoint', 'Excel', 'Visio'][tgt]); }; showLastUsed(); }
  setSource(src); setTarget(tgt);
  POAP.onLang(onLangChange); onLangChange(POAP.lang);
  qa('[data-src]').forEach(b => b.addEventListener('click', () => setSource(b.dataset.src)));
  qa('[data-tgt]').forEach(b => b.addEventListener('click', () => setTarget(b.dataset.tgt)));
  $('selSource').addEventListener('change', () => { setSource($('selSource').value); if (db) toast('Quelle gewechselt – bitte neu laden.'); });
  $('selTarget').addEventListener('change', () => setTarget($('selTarget').value));
  const pick = () => $('fileData').click();
  $('btnLoad').addEventListener('click', pick); $('btnLoad2').addEventListener('click', pick);
  $('fileData').addEventListener('change', (e) => { loadFile(e.target.files[0]); e.target.value = ''; });
  const drop = $('drop');
  ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', (e) => { const f = e.dataTransfer.files[0]; if (f) { if (/\.xml$/i.test(f.name)) setSource(1); else if (/\.xer$/i.test(f.name)) setSource(0); loadFile(f); } });
  // Vorlagen
  $('btnTplLoad').addEventListener('click', () => { if (!E) { toast('Bitte zuerst die Daten laden, dann die Vorlage.'); return; } $('fileTpl').click(); });
  $('fileTpl').addEventListener('change', async (e) => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    const buf = await f.arrayBuffer(); let text;
    try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch (x) { text = new TextDecoder('windows-1252').decode(buf); }
    S = POAP.loadTemplate(text); S.Source = src; S.Target = tgt; E.S = S; fillForm(); applyGrouping(); pages = [];
    toast(_t('Vorlage geladen: {0} – {1} ausgeblendete Bänder.', f.name, S._hiddenCount));
  });
  $('btnTplSave').addEventListener('click', () => {
    if (!E) { toast('Bitte zuerst die Daten laden.'); return; }
    readForm(); POAP.download(new Blob([POAP.saveTemplate(S)], { type: 'text/plain' }), POAP.safeName(S.Title || 'PlanOnAPage') + '.poap');
  });
  $('btnCreate').addEventListener('click', () => doExport(['ppt', 'xl', 'vs'][tgt]));
  qa('#tabs button').forEach(b => b.addEventListener('click', () => showTab(+b.dataset.tab)));
  // Gruppieren
  $('btnApply').addEventListener('click', applyGrouping);
  ['optAlpha', 'optShowId', 'optShowName', 'optHideNoVal', 'optMsRows'].forEach(id => $(id).addEventListener('change', applyGrouping));
  $('selVGrp').addEventListener('change', () => { readForm(); renderTree(); });
  $('btnVGrpSet').addEventListener('click', () => {
    const nm = $('txtVGrp').value.trim(); if (!nm) { toast('Bitte einen Namen eingeben, z. B. Nord.'); return; }
    if (!treeSel.size) { toast('Bitte rechts Bänder markieren.'); return; }
    if ($('selVGrp').value === '0|') $('selVGrp').value = '1|';
    readForm(); treeSel.forEach(nd => (S.VGRP[E.nodes[nd].ref] = nm)); E.vgAuto = null; renderTree(); lsSet();
  });
  $('btnVGrpDel').addEventListener('click', () => { treeSel.forEach(nd => delete S.VGRP[E.nodes[nd].ref]); E.vgAuto = null; renderTree(); lsSet(); });
  const tAnchor = { v: null };
  $('treeGrid').addEventListener('click', (e) => {
    const tr = e.target.closest('tr[data-nd]'); if (!tr) return;
    if (e.target.classList.contains('cx')) { const nd = +tr.dataset.nd; treeToggle(treeSel.has(nd) && treeSel.size > 1 ? [...treeSel] : [nd]); return; }
    gridSelect(e, tr, treeSel, treeRows, tAnchor, 'nd'); renderTree();
  });
  $('treeGrid').addEventListener('dblclick', (e) => { const tr = e.target.closest('tr[data-nd]'); if (tr) treeToggle([+tr.dataset.nd]); });
  qa('[data-tr]').forEach(b => b.addEventListener('click', () => treeAction(b.dataset.tr)));
  // Filter
  $('btnFltTest').addEventListener('click', testFilter);
  $('btnFltClear').addEventListener('click', () => { qa('[data-ff]').forEach(s => (s.value = '')); qa('[data-fv]').forEach(s => (s.value = '')); qa('[data-fo]').forEach(s => (s.value = '0')); $('fltOn').checked = false; testFilter(); showFltValues(0); });
  $('fvGrid').addEventListener('click', (e) => {
    const th = e.target.closest('th[data-sort]');
    if (th) { fvSort = { k: th.dataset.sort, d: fvSort.k === th.dataset.sort ? -fvSort.d : 1 }; renderFv(); return; }
    const tr = e.target.closest('tr[data-fk]'); if (tr) fvToggle(tr.dataset.fk);
  });
  $('fvFind').addEventListener('input', renderFv);
  $('btnFvClear').addEventListener('click', () => { qa('[data-fv="' + curFRow + '"]')[0].value = ''; renderFv(); });
  // Meilensteine
  $('btnMsLoad').addEventListener('click', loadMsList);
  $('btnMsAuto').addEventListener('click', () => { S.MsUseSel = false; S.MS = {}; loadMsList(); lsSet(); });
  const mAnchor = { v: null };
  $('msGrid').addEventListener('click', (e) => {
    const th = e.target.closest('th[data-sort]');
    if (th) { msSort = { k: th.dataset.sort, d: msSort.k === th.dataset.sort ? -msSort.d : 1 }; renderMs(); return; }
    const tr = e.target.closest('tr[data-mi]'); if (!tr) return;
    if (e.target.classList.contains('cx')) { const i = +tr.dataset.mi; msSetChecked(msSel.has(i) && msSel.size > 1 ? [...msSel] : [i]); return; }
    gridSelect(e, tr, msSel, msRows, mAnchor, 'mi'); renderMs();
  });
  $('msGrid').addEventListener('dblclick', (e) => { const tr = e.target.closest('tr[data-mi]'); if (tr) msSetChecked([+tr.dataset.mi]); });
  qa('[data-ms]').forEach(b => b.addEventListener('click', () => msAction(b.dataset.ms)));
  const findHits = () => { const q = $('msFind').value.trim().toLowerCase(); return q ? E.mc.map((m, i) => i).filter(i => { const t = E.db.tasks[E.mc[i].ti]; return t.name.toLowerCase().indexOf(q) >= 0 || t.code.toLowerCase().indexOf(q) >= 0; }) : []; };
  $('msFind').addEventListener('input', () => msLoaded && renderMs());
  $('btnMsFindOn').addEventListener('click', () => msSetChecked(findHits(), true));
  $('btnMsFindOff').addEventListener('click', () => msSetChecked(findHits(), false));
  $('btnMsPlace').addEventListener('click', () => {
    const r = $('msRowSel').value; if (!r) { toast('Bitte eine Zeile wählen.'); return; } if (!msSel.size) { toast('Bitte Meilensteine markieren.'); return; }
    msSel.forEach(i => (S.MSROW[E.db.tasks[E.mc[i].ti].code] = r)); loadMsList(); lsSet();
  });
  $('btnMsAutoRow').addEventListener('click', () => { msSel.forEach(i => delete S.MSROW[E.db.tasks[E.mc[i].ti].code]); loadMsList(); lsSet(); });
  ['msSrc', 'msCode', 'msAssign', 'msNoDup', 'msRest'].forEach(id => $(id).addEventListener('change', () => { if (E) loadMsList(); }));
  // Tastatur: Leertaste schaltet markierte Zeilen um
  document.addEventListener('keydown', (e) => {
    if (e.key !== ' ' || /INPUT|SELECT|TEXTAREA|BUTTON/.test(document.activeElement.tagName)) return;
    const pane = qa('.pane:not(.hidden)')[0]; if (!pane) return;
    if (pane.dataset.pane === '0' && treeSel.size) { e.preventDefault(); treeToggle([...treeSel]); }
    if (pane.dataset.pane === '2' && msSel.size) { e.preventDefault(); msSetChecked([...msSel]); }
  });
  // Vorschau
  $('btnPrev').addEventListener('click', refreshPreview);
  $('pvMode').addEventListener('change', refreshPreview);
  $('pgPrev').addEventListener('click', () => showPage(curPage - 1)); $('pgNext').addEventListener('click', () => showPage(curPage + 1));
  $('pgSel').addEventListener('change', () => showPage(+$('pgSel').value));
  $('pvZoom').addEventListener('input', scalePreview);
  $('btnPpt').addEventListener('click', () => doExport('ppt')); $('btnXl').addEventListener('click', () => doExport('xl')); $('btnVs').addEventListener('click', () => doExport('vs'));
  $('btnPng').addEventListener('click', () => { if (pages[curPage]) POAP.exportPNG(pages[curPage], 'PlanOnAPage_Seite' + (curPage + 1) + '.png'); });
  $('btnSvg').addEventListener('click', () => { if (pages[curPage]) POAP.exportSVG(pages[curPage], 'PlanOnAPage_Seite' + (curPage + 1) + '.svg'); });
  $('btnPrint').addEventListener('click', () => { if (!pages.length) return; $('preview').innerHTML = pages.map(p => p.svg).join(''); scalePreview(); setTimeout(() => { window.print(); showPage(curPage); }, 200); });
}
document.addEventListener('DOMContentLoaded', init);
window.POAP_APP = { loadFile, refreshPreview, doExport, state: () => ({ db, S, E, model, pages }) };
})();
