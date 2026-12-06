/* =============================================================================
   Plan-on-a-Page (Browser) – Modell
   Gleiche Logik wie die VBA-Version 19: Gruppieren wie P6, Filter, Meilensteine
   (Zuordnung über Code, automatische Auswahl), senkrechte Obergruppe, Vorlagen (.poap).
   ============================================================================= */
'use strict';
(function () {
const POAP = window.POAP;

POAP.REST_LABEL = 'Übergreifende Meilensteine';
POAP.PALETTE = '1F5F8B;2E7D6B;8A6D1F;B23A3A;6A4C93;5B6770;2F8FB0;9C5B2E;3E8E7E;7A4E2D'.split(';');
// Meilenstein-Farben: kräftig und klar unterscheidbar (nicht wie die Balken, nicht grün = erreicht, nicht lila = sonstige)
POAP.SYM_PALETTE = 'D62728;F28E00;1F9BD7;E377C2;8C564B;BCBD22;17BECF;FF5C8A'.split(';');
POAP.symColor = function (c, i) {
  c = String(c || '').replace('#', '').toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(c) || POAP.PALETTE.indexOf(c) >= 0 || ['1B2A41', '9AA3AD', '7B3FA0', '2E9E44'].indexOf(c) >= 0) return POAP.SYM_PALETTE[i % POAP.SYM_PALETTE.length];
  return c;
};
POAP.DEFAULT_SYM_PATTERN = '01|^\\s*01\\s*-|Ende Planung|TRI|1F9BD7;02|^\\s*02\\s*-|Ende Genehmigung|TRI|F2B700;' +
  '03|^\\s*03\\s*-|Ende Beschaffung|TRI|F28E00;04|^\\s*04\\s*-|Ende Rohbau|TRI|E377C2;05|^\\s*05\\s*-|Ende Ausbau|TRI|8C564B;' +
  '06|^\\s*06\\s*-|Ende Fertigstellung|DIA|17BECF;07|^\\s*07\\s*-|Ende Vorhaben|DIA|D62728;' +
  'IA|Ende IBS-A|Ende IBS-A|CIR|BCBD22;IB|Ende IBS-B|Ende IBS-B|CIR|FF5C8A';
POAP.FILTER_FIELDS = [['#ID', 'Aktivitäts-ID'], ['#NAME', 'Aktivitätsname'], ['#WBS', 'WBS'], ['#STATUS', 'Status'], ['#TYP', 'Aktivitätstyp'], ['#START', 'Anfang'], ['#ENDE', 'Ende']];
POAP.FILTER_OPS = ['ist gleich', 'ist ungleich', 'enthält', 'enthält nicht', 'beginnt mit', 'ist leer', 'ist nicht leer', 'ab / größer gleich', 'bis / kleiner gleich'];

/* ---------------------------- Einstellungen ---------------------------- */
POAP.defaults = function () {
  return {
    LV: [{ f: '', to: 0, desc: false }, { f: '', to: 0, desc: false }, { f: '', to: 0, desc: false }, { f: '', to: 0, desc: false }, { f: '', to: 0, desc: false }],
    Alpha: false, ShowId: true, ShowName: true, HideNoVal: true, MsUp: true, MsAssign: '', MsRows: false,
    Title: 'Plan-on-a-Page', Class: '', FromYear: 0, ToYear: 0, DataDate: '', MaxRows: 18, Split: true, HideOld: true,
    MsSrc: 1, MsCode: '', MsFilter: '', MsNoDup: true, MsLabels: true, SymMode: 0, SymCode: '', SymPattern: POAP.DEFAULT_SYM_PATTERN,
    MsIdPrefix: '', MsMaxRow: 0, MsGap: 0, MsPast: -1, MsRest: false, LblClean: false, XlGrid: 0, TimeScale: 0, Target: 1, Source: 0,
    VGrpMode: 0, VGrpCode: '', VGRP: {}, FltOn: false, FltAny: false, FltMs: true,
    FLT: [0, 1, 2, 3, 4, 5, 6, 7].map(() => ({ f: '', op: 0, v: '' })),
    MSROW: {}, HIDE: {}, ORD: {}, MsUseSel: false, MS: {}
  };
};

POAP.saveTemplate = function (S) {
  const L = ['POAP=19'];
  S.LV.forEach((l, g) => L.push('LV=' + g + '|' + l.f + '|' + l.to + '|' + (l.desc ? 1 : 0)));
  const b = (x) => (x ? '1' : '0');
  L.push('Alpha=' + b(S.Alpha), 'ShowId=' + b(S.ShowId), 'ShowName=' + b(S.ShowName), 'HideNoVal=' + b(S.HideNoVal), 'MsUp=' + b(S.MsUp),
    'MsAssign=' + S.MsAssign, 'MsRows=' + b(S.MsRows), 'Title=' + S.Title, 'Class=' + S.Class, 'FromYear=' + S.FromYear, 'ToYear=' + S.ToYear,
    'DataDate=' + S.DataDate, 'MaxRows=' + S.MaxRows, 'Split=' + b(S.Split), 'HideOld=' + b(S.HideOld), 'MsSrc=' + S.MsSrc, 'MsCode=' + S.MsCode,
    'MsFilter=' + S.MsFilter, 'MsNoDup=' + b(S.MsNoDup), 'MsLabels=' + b(S.MsLabels), 'SymMode=' + S.SymMode, 'SymCode=' + S.SymCode,
    'SymPattern=' + S.SymPattern, 'MsIdPrefix=' + S.MsIdPrefix, 'MsMaxRow=' + S.MsMaxRow, 'MsGap=' + S.MsGap, 'MsPast=' + S.MsPast,
    'MsRest=' + b(S.MsRest), 'LblClean=' + b(S.LblClean), 'XlGrid=' + S.XlGrid, 'TimeScale=' + S.TimeScale, 'Target=' + S.Target, 'Source=' + S.Source,
    'VGrpMode=' + S.VGrpMode, 'VGrpCode=' + S.VGrpCode);
  for (const k in S.VGRP) L.push('VGRP=' + S.VGRP[k] + '|' + k);
  L.push('FltOn=' + b(S.FltOn), 'FltAny=' + b(S.FltAny), 'FltMs=' + b(S.FltMs));
  S.FLT.forEach((r, g) => { if (r.f) L.push('FLT=' + g + '|' + r.f + '|' + r.op + '|' + r.v); });
  for (const k in S.MSROW) L.push('MSROW=' + k + '|' + S.MSROW[k]);
  for (const k in S.HIDE) L.push('HIDE=' + k);
  for (const k in S.ORD) L.push('ORD=' + S.ORD[k] + '|' + k);
  L.push('MsUseSel=' + b(S.MsUseSel));
  for (const k in S.MS) L.push('MS=' + k);
  return L.join('\r\n') + '\r\n';
};

POAP.loadTemplate = function (text) {
  const S = POAP.defaults();
  S.MsSrc = 0; S.MsIdPrefix = ''; S.MsMaxRow = 0; S.MsGap = 0; S.MsPast = -1; S.MsRest = false; S.LblClean = false;
  let nH = 0;
  for (let ln of text.split(/\r?\n/)) {
    const p = ln.indexOf('='); if (p < 1) continue;
    const k = ln.substr(0, p), v = ln.substr(p + 1), on = v === '1';
    switch (k) {
      case 'LV': { const a = v.split('|'); const g = +a[0]; if (a.length >= 4 && g >= 0 && g <= 4) S.LV[g] = { f: a[1], to: +a[2] || 0, desc: a[3] === '1' }; break; }
      case 'Alpha': case 'ShowId': case 'ShowName': case 'HideNoVal': case 'MsUp': case 'MsRows': case 'Split': case 'HideOld':
      case 'MsNoDup': case 'MsLabels': case 'MsRest': case 'LblClean': case 'FltOn': case 'FltAny': case 'FltMs': case 'MsUseSel':
        S[k] = on; break;
      case 'FromYear': case 'ToYear': case 'MaxRows': case 'MsSrc': case 'SymMode': case 'MsMaxRow': case 'MsGap': case 'MsPast':
      case 'XlGrid': case 'TimeScale': case 'Target': case 'Source': case 'VGrpMode':
        S[k] = parseInt(v, 10); if (isNaN(S[k])) S[k] = 0; break;
      case 'MsAssign': case 'Title': case 'Class': case 'DataDate': case 'MsCode': case 'MsFilter': case 'SymCode': case 'SymPattern':
      case 'MsIdPrefix': case 'VGrpCode':
        S[k] = v; break;
      case 'VGRP': { const q = v.indexOf('|'); if (q > 0) S.VGRP[v.substr(q + 1)] = v.substr(0, q); break; }
      case 'FLT': { const a = v.split('|'); const g = +a[0]; if (a.length >= 4 && g >= 0 && g <= 7) S.FLT[g] = { f: a[1], op: +a[2] || 0, v: a.slice(3).join('|') }; break; }
      case 'MSROW': { const q = v.indexOf('|'); if (q > 0) S.MSROW[v.substr(0, q)] = v.substr(q + 1); break; }
      case 'HIDE': S.HIDE[v] = true; nH++; break;
      case 'ORD': { const q = v.indexOf('|'); if (q > 0) S.ORD[v.substr(q + 1)] = +v.substr(0, q); break; }
      case 'MS': S.MS[v] = true; break;
    }
  }
  if (S.MsSrc < 0 || S.MsSrc > 3) S.MsSrc = 0;
  if (S.SymMode < 0 || S.SymMode > 2) S.SymMode = 0;
  if (S.MaxRows < 5) S.MaxRows = 18;
  S._hiddenCount = nH;
  return S;
};

/* ------------------------------ Hilfen --------------------------------- */
const natKey = (s) => String(s).toLowerCase().replace(/\d+/g, (m) => m.padStart(10, '0'));
const termList = (s) => String(s || '').replace(/\r?\n/g, ';').replace(/,/g, ';').split(';');
const containsAny = (txt, terms) => {
  if (!String(terms || '').trim()) return true;
  const l = String(txt).toLowerCase();
  return termList(terms).some(t => t.trim() && l.indexOf(t.trim().toLowerCase()) >= 0);
};
const cmp = (a, b) => (a < b ? -1 : a > b ? 1 : 0);
POAP.natKey = natKey;

POAP.cleanName = function (s) {
  const pats = [/Ecktermin \(ET\) Nr\.? ?\d+/gi, /\bV-\d+(\.\d+)?(-\d+[a-z]?)?\b/gi, /\bX\d+-\d+\b/gi,
    /\bMS \d+\.\d+( ?-[A-Za-z0-9ÄÖÜäöüß]+)*/gi, /\bKMR Nr\.? ?[\d.]*\d/gi, /\bMTA Nr\.? ?\d+/gi,
    /\bKON-\d+-\d+:?/gi, /\bET Nr\.? ?\d+/gi, /\bMeilenstein \d+ -/gi, /\[TO\]/gi, /\bGTP /gi, /^[\s\-:]*(K[12] ?)?(vS|üT|uT)(-\d+)?(?=\s|$)/gi];
  let t = String(s).replace(/_/g, ' ');
  for (const p of pats) t = t.replace(p, ' ');
  t = t.replace(/\s{2,}/g, ' ').replace(/^[\s\-:,;]+|[\s\-:,;]+$/g, '');
  if (t.length < 4) t = String(s).trim();
  return t;
};
POAP.trunc = (s, n) => (s.length <= n ? s : s.substr(0, n - 1).trimEnd() + '…');
POAP.tint = function (h, f) {
  const c = [0, 2, 4].map(i => parseInt(h.substr(i, 2), 16));
  return c.map(v => Math.round(v + (255 - v) * f).toString(16).padStart(2, '0')).join('').toUpperCase();
};

/* ======================================================================= */
/*  Engine: hält DB + Einstellungen und rechnet Baum / Meilensteine / Modell  */
/* ======================================================================= */
class Engine {
  constructor(db, S) { this.db = db; this.S = S || POAP.defaults(); }

  /* ----- Grundfunktionen auf der DB ----- */
  typeId(name) { return name && this.db.types.has(name) ? this.db.types.get(name) : '#'; }
  codeOf(typeId, t) { const m = this.db.asg.get(typeId); return m ? (m.get(t.id) || '') : ''; }
  codeTypes() {        // Code-Typen mit Zuordnungen, alphabetisch
    const a = [];
    for (const [nm, id] of this.db.types) if ((this.db.typeCnt.get(id) || 0) > 0) a.push(nm);
    return a.sort((x, y) => cmp(natKey(x), natKey(y)));
  }
  typeCount(name) { return this.db.typeCnt.get(this.typeId(name)) || 0; }
  topCode(c) { const C = this.db.codes; let k = 0; while (k++ < 20 && C.has(c) && C.get(c).parent && C.has(C.get(c).parent)) c = C.get(c).parent; return c; }
  codePath(c) { const C = this.db.codes; let s = '', k = 0; while (c && k++ < 20 && C.has(c)) { s = s ? C.get(c).short + ' > ' + s : C.get(c).short; c = C.get(c).parent; } return s; }
  codeSeqKey(c) { const C = this.db.codes; let s = '', k = 0; while (c && k++ < 20 && C.has(c)) { const x = C.get(c); s = String(x.seq).padStart(10, '0') + natKey(x.short) + '/' + s; c = x.parent; } return s; }
  wbsPath(w) { const W = this.db.wbs; let s = '', k = 0; while (k++ < 40 && W.has(w) && !W.get(w).root) { s = s ? W.get(w).short + ' > ' + s : W.get(w).short; w = W.get(w).parent; } return s; }
  treeKey(w) {
    this._tk = this._tk || new Map(); if (this._tk.has(w)) return this._tk.get(w);
    const W = this.db.wbs, x = W.get(w); if (!x) return '';
    let k = String(x.seq).padStart(10, '0') + natKey(x.short);
    if (!x.root && W.has(x.parent)) k = this.treeKey(x.parent) + '/' + k;
    this._tk.set(w, k); return k;
  }
  dataDate() {
    let d = POAP.userDate(this.S.DataDate) || this.db.recalc;
    if (!d) { const n = new Date(); d = POAP.day(n.getFullYear(), n.getMonth() + 1, n.getDate()); }
    return Math.floor(d);
  }
  statusText(st) { return { TK_NotStart: 'nicht begonnen', TK_Active: 'begonnen', TK_Complete: 'abgeschlossen' }[st] || st; }
  typText(ty) { return { TT_Task: 'Aufgabe', TT_Mile: 'Start-Meilenstein', TT_FinMile: 'End-Meilenstein', TT_LOE: 'LOE', TT_WBS: 'WBS-Summary', TT_Rsrc: 'Ressourcen-Aufgabe' }[ty] || ty; }

  /* ----- Filter ----- */
  fieldTexts(f, t, typId) {
    const C = this.db.codes;
    switch (f) {
      case '#ID': return t.code ? '|' + t.code + '|' : '';
      case '#NAME': return t.name ? '|' + t.name + '|' : '';
      case '#STATUS': return '|' + this.statusText(t.stat) + '|' + t.stat + '|' + (t.done ? 'erreicht' : 'offen') + '|';
      case '#TYP': return '|' + this.typText(t.typ) + '|' + t.typ + '|' + (t.mile ? 'Meilenstein' : '') + '|';
      case '#WBS': return this.wbsTexts(t.wbs);
      default: {
        let c = this.codeOf(typId, t), s = '', k = 0;
        while (c && k++ < 20 && C.has(c)) { s += '|' + C.get(c).short + '|' + C.get(c).name; c = C.get(c).parent; }
        return s ? s + '|' : '';
      }
    }
  }
  wbsTexts(w) {
    this._wt = this._wt || new Map(); if (this._wt.has(w)) return this._wt.get(w);
    const W = this.db.wbs; let s = '', a = w, k = 0;
    while (k++ < 40 && W.has(a) && !W.get(a).root) {
      const dot = this.wbsPath(a).replace(/ > /g, '.');
      s += '|' + W.get(a).short + '|' + W.get(a).name + '|' + dot + '|' + this.db.projName + '.' + dot;
      a = W.get(a).parent;
    }
    if (s) s += '|'; this._wt.set(w, s); return s;
  }
  textMatch(op, txt, valStr) {
    if (op === 5) return txt === '';
    if (op === 6) return txt !== '';
    if (!String(valStr).trim()) return true;
    const lt = txt.toLowerCase(); let hit = false;
    for (let t of String(valStr).split(';')) {
      t = t.trim().toLowerCase(); if (!t) continue;
      if (op === 0 || op === 1) hit = lt.indexOf('|' + t + '|') >= 0;
      else if (op === 2 || op === 3) hit = lt.indexOf(t) >= 0;
      else if (op === 4) hit = lt.indexOf('|' + t) >= 0;
      else if (op === 7 || op === 8) {
        if (lt) for (const it of lt.slice(1, -1).split('|')) {
          if (!it) continue;
          const nI = parseFloat(it), nT = parseFloat(t);
          const c = (!isNaN(nI) && !isNaN(nT) && /^[\d.,\-]+$/.test(it) && /^[\d.,\-]+$/.test(t)) ? nI - nT : it.localeCompare(t, 'de', { sensitivity: 'base' });
          if ((op === 7 && c >= 0) || (op === 8 && c <= 0)) { hit = true; break; }
        }
      }
      if (hit) break;
    }
    return (op === 1 || op === 3) ? !hit : hit;
  }
  rowMatches(r, t, typId) {
    const op = r.op;
    if (r.f === '#START' || r.f === '#ENDE') {
      const d = Math.floor(r.f === '#START' ? t.s : t.e), dv = POAP.userDate(r.v);
      switch (op) {
        case 5: return !d; case 6: return !!d;
        case 0: return dv > 0 && d === dv; case 1: return dv > 0 && d !== dv;
        case 7: return dv > 0 && d >= dv; case 8: return dv > 0 && d <= dv;
        default: return this.textMatch(op, '|' + POAP.fmtDate(d) + '|', r.v);
      }
    }
    return this.textMatch(op, this.fieldTexts(r.f, t, typId), r.v);
  }
  computeFilter() {
    const S = this.S, rows = S.FLT.filter(r => r.f);
    const typ = rows.map(r => (r.f[0] === '#' ? '' : this.typeId(r.f)));
    this.pass = new Array(this.db.tasks.length); this.nPass = 0;
    this._wt = new Map();
    this.db.tasks.forEach((t, i) => {
      let ok;
      if (!S.FltOn || rows.length === 0) ok = true;
      else if (S.FltAny) ok = rows.some((r, j) => this.rowMatches(r, t, typ[j]));
      else ok = rows.every((r, j) => this.rowMatches(r, t, typ[j]));
      this.pass[i] = ok; if (ok) this.nPass++;
    });
  }
  fltOk(i) { return !this.S.FltOn || !this.pass || this.pass[i]; }
  filterValueList(f) {
    // [{key, label, desc, count, sort}] in P6-Reihenfolge
    const T = this.db.tasks, out = [];
    const cnt = new Map(); const inc = (k) => cnt.set(k, (cnt.get(k) || 0) + 1);
    if (f === '#STATUS') {
      T.forEach(t => { inc(this.statusText(t.stat)); if (!t.done) inc('offen'); });
      ['nicht begonnen', 'begonnen', 'abgeschlossen', 'offen'].forEach((k, i) => out.push({ key: k, desc: '', count: cnt.get(k) || 0, sort: String(i) }));
    } else if (f === '#TYP') {
      T.forEach(t => { inc(this.typText(t.typ)); if (t.mile) inc('Meilenstein'); });
      ['Aufgabe', 'Meilenstein', 'Start-Meilenstein', 'End-Meilenstein', 'LOE', 'WBS-Summary', 'Ressourcen-Aufgabe'].forEach((k, i) => out.push({ key: k, desc: '', count: cnt.get(k) || 0, sort: String(i) }));
    } else if (f === '#WBS') {
      const W = this.db.wbs;
      T.forEach(t => { let w = t.wbs, k = 0; while (k++ < 40 && W.has(w) && !W.get(w).root) { inc(w); w = W.get(w).parent; } });
      for (const [id, w] of W) if (!w.root) out.push({ key: this.wbsPath(id).replace(/ > /g, '.'), desc: w.name, count: cnt.get(id) || 0, sort: this.treeKey(id) });
    } else if (f && f[0] !== '#') {
      const tid = this.typeId(f), C = this.db.codes;
      T.forEach(t => { let c = this.codeOf(tid, t), k = 0; while (c && k++ < 20) { inc(c); c = C.has(c) ? C.get(c).parent : ''; } });
      for (const [id, c] of C) if (c.type === tid) out.push({ key: c.short, desc: c.name, count: cnt.get(id) || 0, sort: this.codeSeqKey(id) });
    }
    out.sort((a, b) => cmp(a.sort, b.sort)); out.forEach((x, i) => (x.nr = i + 1));
    return out;
  }

  /* ----- Gruppieren wie P6 ----- */
  nodeLabel(g, kind, id) {
    const S = this.S; let sh, nm;
    if (kind === 'W') { const w = this.db.wbs.get(id); sh = w.short; nm = w.name; }
    else if (kind === 'C') { const c = this.db.codes.get(id); sh = c.short; nm = c.name; }
    else return S.LV[g].f === 'WBS' ? POAP.t('(Projektebene)') : POAP.t('(ohne Wert: {0})', S.LV[g].f);
    nm = (nm || '').trim(); sh = (sh || '').trim();
    if (!nm || nm.startsWith('(New') || nm.startsWith('(Neu')) nm = sh;
    if (S.ShowId && S.ShowName) return nm === sh ? sh : sh + '  ' + nm;
    return S.ShowId ? sh : nm;
  }
  segRef(kind, id) {
    if (kind === 'W') return 'W~' + this.wbsPath(id);
    if (kind === 'C') { const c = this.db.codes.get(id); return 'C~' + this.db.typeName.get(c.type) + '~' + this.codePath(id); }
    return 'N';
  }
  segmentsOf(t, g, typId) {
    const S = this.S, W = this.db.wbs, C = this.db.codes; let segs = [];
    if (S.LV[g].f === 'WBS') { let w = t.wbs, k = 0; while (k++ < 40 && W.has(w) && !W.get(w).root) { segs.unshift(['W', w]); w = W.get(w).parent; } }
    else { let c = this.codeOf(typId, t), k = 0; while (c && k++ < 20 && C.has(c)) { segs.unshift(['C', c]); c = C.get(c).parent; } }
    if (!segs.length) return [['N', '']];
    if (S.LV[g].to > 0 && segs.length > S.LV[g].to) segs = segs.slice(0, S.LV[g].to);
    return segs;
  }
  assignTypeId() {
    const S = this.S;
    if (S.MsAssign === '-') return '#';
    if (S.MsAssign) return this.typeId(S.MsAssign);
    for (const l of S.LV) { if (!l.f) break; if (l.f !== 'WBS') return this.typeId(l.f); }
    return '#';
  }
  valueChain(typId, t) { const C = this.db.codes; const a = []; let c = this.codeOf(typId, t), k = 0; while (c && k++ < 20 && C.has(c)) { a.push(c); c = C.get(c).parent; } return a; }

  buildTree() {
    const S = this.S, T = this.db.tasks;
    let nL = 0; while (nL < 5 && S.LV[nL].f) nL++;
    this.nLvl = nL;
    const lvTyp = S.LV.map(l => (l.f && l.f !== 'WBS' ? this.typeId(l.f) : ''));
    this.nodes = []; this.roots = []; const dNode = new Map();
    this.nodeVal = new Map(); this.vgAuto = null;
    this.asgTid = this.assignTypeId();
    this.taskLeaf = new Array(T.length).fill(-1);
    this.computeFilter();
    T.forEach((t, ti) => {
      if (!(this.fltOk(ti) || (t.mile && !S.FltMs))) return;
      let p = -1, key = '';
      for (let g = 0; g < nL; g++) {
        for (const [kind, id] of this.segmentsOf(t, g, lvTyp[g])) {
          key += '/' + g + ':' + kind + id;
          let nd = dNode.get(key);
          if (nd === undefined) {
            nd = this.nodes.length;
            const par = p >= 0 ? this.nodes[p] : null;
            const ref = (par ? par.ref + '||' : '') + 'L' + g + '~' + this.segRef(kind, id);
            this.nodes.push({ i: nd, parent: p, level: g, kind, id, label: this.nodeLabel(g, kind, id), ref,
              depth: par ? par.depth + 1 : 1, top: par ? par.top : nd, s: 0, e: 0, has: false, cnt: 0, children: [] });
            if (par) par.children.push(nd); else this.roots.push(nd);
            dNode.set(key, nd);
          }
          p = nd;
        }
      }
      this.taskLeaf[ti] = p;
      if (!t.mile) {                         // Gesamtbalken: nur Aufgaben, auch für alle Oberbänder
        const av = this.asgTid !== '#' ? this.valueChain(this.asgTid, t) : [];
        let nd = p;
        while (nd >= 0) {
          const N = this.nodes[nd];
          for (const c of av) { const k = nd + '|' + c; this.nodeVal.set(k, (this.nodeVal.get(k) || 0) + 1); }
          if (!N.has) { N.s = t.s; N.e = t.e; N.has = true; } else { if (t.s < N.s) N.s = t.s; if (t.e > N.e) N.e = t.e; }
          N.cnt++; nd = N.parent;
        }
      }
    });
    this.orderTree();
  }
  isMsBand(N) {
    const S = this.S;
    if (S.MsSrc !== 3 || N.kind !== 'C') return false;
    const c = this.db.codes.get(N.id); if (!c || c.type !== this.typeId(S.MsCode)) return false;
    return this.matchesCodeFilter(c.short, S.MsFilter);
  }
  matchesCodeFilter(sh, terms) {
    if (!String(terms || '').trim()) return true;
    for (let t of termList(terms)) {
      t = t.trim(); if (!t) continue;
      if (t.endsWith('*')) { if (sh.toLowerCase().startsWith(t.slice(0, -1).toLowerCase())) return true; }
      else if (sh.toLowerCase() === t.toLowerCase()) return true;
    }
    return false;
  }
  sortSiblings(list) {
    const S = this.S, N = this.nodes;
    let ids = list.slice().sort((a, b) => cmp(N[a].sortKey, N[b].sortKey));
    if (ids.length > 1 && S.LV[N[ids[0]].level] && S.LV[N[ids[0]].level].desc) ids.reverse();
    if (ids.some(i => S.ORD[N[i].ref] !== undefined)) {
      const k = ids.map((i, j) => [(S.ORD[N[i].ref] !== undefined ? String(S.ORD[N[i].ref]).padStart(6, '0') : '999999') + String(j).padStart(6, '0'), i]);
      k.sort((a, b) => cmp(a[0], b[0])); ids = k.map(x => x[1]);
    }
    return ids;
  }
  orderTree() {
    const S = this.S, N = this.nodes;
    for (const n of N) {
      n.sortKey = n.kind === 'N' ? '~' : S.Alpha ? '0' + n.label.toLowerCase() : n.kind === 'W' ? '0' + this.treeKey(n.id) : '0' + this.codeSeqKey(n.id);
      n.shown = false; n.hasShownChild = false;
    }
    this.treeOrd = [];
    const visit = (list, parentShown) => {
      for (const i of this.sortSiblings(list)) {
        const n = N[i]; this.treeOrd.push(i);
        n.shown = parentShown && !S.HIDE[n.ref];
        if (S.HideNoVal && n.kind === 'N') n.shown = false;
        if (!S.MsRows) { if (!n.has) n.shown = false; if (this.isMsBand(n)) n.shown = false; }
        if (n.shown && n.parent >= 0) N[n.parent].hasShownChild = true;
        visit(n.children, n.shown);
      }
    };
    visit(this.roots, true);
    // je Code-Wert das sichtbare Band, in dem er überwiegt
    this.bestNode = new Map(); const bestCnt = new Map();
    for (const [k, cnt] of this.nodeVal) {
      const q = k.indexOf('|'), nd = +k.substr(0, q), v = k.substr(q + 1), n = N[nd];
      if (!n || !n.shown || n.cnt <= 0 || cnt * 2 < n.cnt) continue;
      if (!this.bestNode.has(v)) { this.bestNode.set(v, nd); bestCnt.set(v, cnt); }
      else { const b = N[this.bestNode.get(v)]; if (cnt > bestCnt.get(v) || (cnt === bestCnt.get(v) && n.depth < b.depth)) { this.bestNode.set(v, nd); bestCnt.set(v, cnt); } }
    }
  }
  siblingsOf(nd) { const n = this.nodes[nd]; return this.sortSiblings(n.parent < 0 ? this.roots : this.nodes[n.parent].children); }
  treeMove(nd, dir) {
    const ids = this.siblingsOf(nd), pos = ids.indexOf(nd); if (pos < 0) return false;
    let np = Math.max(0, Math.min(ids.length - 1, pos + dir)); if (np === pos) return false;
    ids.splice(pos, 1); ids.splice(np, 0, nd);
    ids.forEach((i, j) => (this.S.ORD[this.nodes[i].ref] = j));
    this.orderTree(); return true;
  }
  nodePath(nd) { const a = []; let k = 0; while (nd >= 0 && k++ < 30) { a.unshift(this.nodes[nd].label); nd = this.nodes[nd].parent; } return a.join(' > '); }
  nodeByRef() { const m = new Map(); this.nodes.forEach(n => m.set(n.ref, n.i)); return m; }

  /* ----- senkrechte Obergruppe ----- */
  vgroupOf(nd) {
    const S = this.S; if (nd < 0 || !this.nodes[nd] || !S.VGrpMode) return '';
    let n = nd, k = 0;
    while (n >= 0 && k++ < 30) { const r = this.nodes[n].ref; if (S.VGRP[r] !== undefined) return S.VGRP[r]; n = this.nodes[n].parent; }
    if (S.VGrpMode === 2) {
      if (!this.vgAuto) this.buildVGroupAuto();
      return this.vgAuto.get(this.nodes[nd].top) || '';
    }
    return '';
  }
  buildVGroupAuto() {
    this.vgAuto = new Map(); const tid = this.typeId(this.S.VGrpCode); if (tid === '#' || !this.nodes.length) return;
    const cnt = new Map();
    this.db.tasks.forEach((t, ti) => {
      if (this.taskLeaf[ti] < 0) return; let c = this.codeOf(tid, t); if (!c) return;
      c = this.topCode(c); const k = this.nodes[this.taskLeaf[ti]].top + '|' + c; cnt.set(k, (cnt.get(k) || 0) + 1);
    });
    const best = new Map();
    for (const [k, n] of cnt) { const tp = k.split('|')[0]; if (!best.has(tp) || n > cnt.get(best.get(tp))) best.set(tp, k); }
    for (const [tp, k] of best) { const c = this.db.codes.get(k.split('|')[1]); this.vgAuto.set(+tp, (c.name || '').trim() || c.short); }
  }

  /* ----- Meilensteine ----- */
  bestBandByCode(t) {
    if (this.asgTid === '#' || !this.bestNode) return -1;
    for (const c of this.valueChain(this.asgTid, t)) if (this.bestNode.has(c)) return this.bestNode.get(c);
    return -1;
  }
  msTarget(ti) {
    const S = this.S, t = this.db.tasks[ti]; if (!this.nodes.length) return -1;
    if (S.MsAssign && S.MsAssign !== '-') { const nd = this.bestBandByCode(t); if (nd >= 0) return nd; }
    let nd = this.taskLeaf[ti];
    while (nd >= 0) { if (this.nodes[nd].shown) break; nd = S.MsUp ? this.nodes[nd].parent : -1; }
    if (nd < 0) nd = this.bestBandByCode(t);
    return nd;
  }
  prefixRank(code) {
    const S = this.S; if (!String(S.MsIdPrefix || '').trim()) return 0;
    let k = 0;
    for (let t of termList(S.MsIdPrefix)) { t = t.trim(); if (t.endsWith('*')) t = t.slice(0, -1); if (!t) continue; if (code.toLowerCase().startsWith(t.toLowerCase())) return k; k++; }
    return -1;
  }
  restEligible(t) {
    const S = this.S; let tn = '';
    if (S.MsAssign && S.MsAssign !== '-') tn = S.MsAssign;
    else if (!S.MsAssign) { for (const l of S.LV) if (l.f && l.f !== 'WBS') { tn = l.f; break; } }
    return !tn || this.codeOf(this.typeId(tn), t) === '';
  }
  buildMsCandidates() {
    const S = this.S, T = this.db.tasks, W = this.db.wbs; this.mc = [];
    if (!S.MsSrc) return;
    const dd = this.dataDate(), ref = this.nodeByRef();
    const roots = new Set();
    if (S.MsSrc === 2 && String(S.MsFilter).trim()) for (const [id, w] of W) if (!w.root && containsAny(w.name, S.MsFilter)) roots.add(id);
    const rootOf = (w) => { let k = 0; while (k++ < 40) { if (roots.has(w)) return w; if (!W.has(w) || W.get(w).root) return ''; w = W.get(w).parent; } return ''; };
    const msTid = this.typeId(S.MsCode), dKey = new Map();
    const norm = (s) => s.toLowerCase().trim().replace(/[_\t]/g, ' ').replace(/ {2,}/g, ' ');
    T.forEach((t, ti) => {
      if (!t.mile) return;
      let ok = false;
      if (S.MsSrc === 1) ok = true;
      else if (S.MsSrc === 2) ok = roots.size > 0 && rootOf(t.wbs) !== '';
      else if (S.MsSrc === 3) { const raw = this.codeOf(msTid, t); if (raw) ok = this.matchesCodeFilter(this.db.codes.get(raw).short, S.MsFilter); }
      if (ok && String(S.MsIdPrefix).trim()) ok = this.prefixRank(t.code) >= 0;
      if (ok && S.FltMs) ok = this.fltOk(ti);
      if (S.MSROW[t.code] !== undefined) ok = true;
      if (!ok) return;
      const m = { ti, row: this.msTarget(ti), force: 0, dup: false, why: 0, base: false };
      const fx = S.MSROW[t.code];
      if (fx !== undefined) {
        if (fx === '#REST') { m.row = -1; m.force = 2; }
        else if (ref.has(fx)) { const nd = ref.get(fx); if (this.nodes[nd].shown) { m.row = nd; m.force = 1; } else { m.row = -1; m.force = 3; } }
        else { m.row = -1; m.force = 3; }
      }
      const k = Math.floor(t.e) + '|' + norm(t.name), j = dKey.get(k);
      if (j !== undefined) {
        const o = this.mc[j];
        if ((o.row < 0 && m.row >= 0 && o.force === 0) || m.force === 1 || m.force === 2) { o.dup = true; dKey.set(k, this.mc.length); } else m.dup = true;
      } else dKey.set(k, this.mc.length);
      this.mc.push(m);
    });
    this.mc.sort((a, b) => (T[a.ti].e - T[b.ti].e) || cmp(T[a.ti].name.toLowerCase(), T[b.ti].name.toLowerCase()));
    this.autoSelectMs(dd);
  }
  autoSelectMs(dd) {
    const S = this.S, T = this.db.tasks; dd = dd || this.dataDate();
    let cut = -1e30;
    if (S.MsPast >= 0) { const a = POAP.ymd(dd); const d = new Date(Date.UTC(a[0], a[1] - 1 - S.MsPast, a[2])); cut = d.getTime() / 864e5; }
    for (const m of this.mc) {
      const t = T[m.ti];
      if (m.force === 1) m.why = 0; else if (m.force === 2) m.why = 5; else if (m.force === 3) m.why = 4;
      else if (m.dup && S.MsNoDup) m.why = 1;
      else if (t.e < cut) m.why = 2;
      else if (m.row < 0) m.why = (S.MsRest && this.restEligible(t)) ? 5 : 4;
      else m.why = 0;
    }
    if (S.MsMaxRow > 0 || S.MsGap > 0) {
      const idx = this.mc.map((m, i) => {
        const t = T[m.ti]; let rk = this.prefixRank(t.code); if (rk < 0) rk = 99;
        return [((m.force === 1 || m.force === 2) ? '!' : '') + String(rk).padStart(2, '0') + (t.done ? '1' : '0') + String(Math.abs(Math.floor(t.e) - dd)).padStart(6, '0') + String(i).padStart(6, '0'), i];
      }).sort((a, b) => cmp(a[0], b[0]));
      const acc = [];
      for (const [, i] of idx) {
        const m = this.mc[i]; if (m.why !== 0 && m.why !== 5) continue;
        let cnt = 0, close = false; const e = T[m.ti].e;
        for (const a of acc) if (a.row === m.row) { cnt++; if (S.MsGap > 0 && Math.abs(a.e - e) < S.MsGap) close = true; }
        if (((S.MsMaxRow > 0 && cnt >= S.MsMaxRow) || close) && m.force === 0) m.why = 3;
        else acc.push({ row: m.row, e });
      }
    }
    for (const m of this.mc) m.base = m.why === 0 || m.why === 5;
  }
  msWhyText(m) {
    if (m.force === 1 || m.force === 2) return 'fest'; if (m.force === 3) return 'festes Band aus';
    return ['', 'Dublette', 'vor Zeitraum', 'ausgedünnt', 'kein Band', 'Sammelzeile'][m.why] || '';
  }
  msRowText(m) {
    if (m.row >= 0) return this.nodePath(m.row);
    if (m.force === 2 || m.why === 5) return POAP.REST_LABEL;
    return m.force === 3 ? '(festes Band ist ausgeblendet)' : '(Band ausgeblendet)';
  }
  msChecked(m) {
    const S = this.S, t = this.db.tasks[m.ti];
    return S.MsUseSel ? !!S.MS[t.code] : (m.base && !(S.MsNoDup && m.dup));
  }

  /* ----- Symbole ----- */
  buildSymbols() {
    const S = this.S; this.syms = []; this.symByCode = new Map();
    const shapes = ['TRI', 'DIA', 'CIR', 'RECT'];
    if (S.SymMode === 1) {
      this.symTid = this.typeId(S.SymCode);
      for (const t of this.db.tasks) {
        if (!t.mile) continue; const cd = this.codeOf(this.symTid, t); if (!cd || this.symByCode.has(cd)) continue;
        if (this.syms.length < 12) {
          const c = this.db.codes.get(cd); let lab = (c.name || '').trim(); if (!lab || lab.startsWith('(New') || lab.startsWith('(Neu')) lab = c.short;
          if (lab.length > 22) lab = c.short;
          this.symByCode.set(cd, this.syms.length);
          this.syms.push({ label: lab, shape: shapes[this.syms.length % 4], color: POAP.SYM_PALETTE[this.syms.length % POAP.SYM_PALETTE.length] });
        } else this.symByCode.set(cd, -1);
      }
    } else if (S.SymMode === 2) {
      for (const item of termList(String(S.SymPattern).replace(/,/g, '\x01'))) {
        const b = item.replace(/\x01/g, ',').split('|');
        if (b.length >= 5 && this.syms.length < 40) {
          let rx; try { rx = new RegExp(b[1], 'i'); } catch (e) { rx = /$^/; }
          this.syms.push({ label: b[2].trim(), shape: (b[3].trim().toUpperCase() || 'TRI'), color: POAP.symColor(b[4].trim(), this.syms.length), rx });
        }
      }
    }
  }
  symOf(t) {
    const S = this.S;
    if (S.SymMode === 1) { const cd = this.codeOf(this.symTid, t); return cd && this.symByCode.has(cd) ? this.symByCode.get(cd) : -1; }
    if (S.SymMode === 2) { for (let i = 0; i < this.syms.length; i++) if (this.syms[i].rx.test(t.name)) return i; }
    return -1;
  }

  /* ----- Modell ----- */
  buildModel() {
    const S = this.S, T = this.db.tasks; if (S.MaxRows < 5) S.MaxRows = 18;
    const dd = this.dataDate();
    this.buildTree(); this.buildSymbols();
    const rows = [], rowOf = new Map(); let maxDepth = 0;
    for (const nd of this.treeOrd) {
      const n = this.nodes[nd]; if (!n.shown) continue;
      const r = { node: nd, ref: n.ref, label: n.label, s: n.s, e: n.e, has: n.has, lvl: n.depth, bold: n.hasShownChild, ms: [], vg: '' };
      maxDepth = Math.max(maxDepth, r.lvl); rowOf.set(nd, rows.length); rows.push(r);
    }
    const rest = { label: POAP.REST_LABEL, ms: [] };
    if (S.MsSrc > 0) {
      this.buildMsCandidates();
      for (const m of this.mc) {
        const take = this.msChecked(m);
        if (take && m.row >= 0) { if (rowOf.has(m.row)) rows[rowOf.get(m.row)].ms.push(m.ti); }
        else if (take && (S.MsRest || m.force === 2)) { if (m.force === 2 || (m.force === 0 && this.restEligible(T[m.ti]))) rest.ms.push(m.ti); }
      }
    } else this.mc = [];
    // Farbgruppen je oberstem Band
    const grp = new Map(); this.groups = [];
    for (const r of rows) {
      const gk = maxDepth > 1 ? this.nodes[r.node].top : -1;
      if (!grp.has(gk)) { grp.set(gk, this.groups.length); this.groups.push({ label: gk >= 0 ? this.nodes[gk].label : '', color: POAP.PALETTE[this.groups.length % POAP.PALETTE.length] }); }
      r.grp = grp.get(gk); r.color = this.groups[r.grp].color;
      r.vg = this.vgroupOf(r.node);
    }
    // Zeitfenster
    let maxE = 0; for (const r of rows) if (r.has && r.e > maxE) maxE = r.e; if (!maxE) maxE = dd;
    const yDD = POAP.ymd(dd)[0], yMax = POAP.ymd(maxE)[0];
    let w0 = S.FromYear > 1900 ? POAP.day(S.FromYear, 1, 1) : POAP.day(yDD - 2, 1, 1);
    let w1 = S.ToYear > 1900 ? POAP.day(S.ToYear + 1, 1, 1) : POAP.day(yMax + 1, 1, 1);
    if (w1 <= w0) w1 = POAP.day(POAP.ymd(w0)[0] + 1, 1, 1);
    const inWin = (ms) => ms.some(ti => T[ti].e >= w0 && T[ti].e < w1);
    const visible = rows.filter(r => r.has ? (!S.HideOld || (r.e >= w0 && r.s < w1)) : inWin(r.ms));
    let nMs = 0; for (const r of visible) nMs += r.ms.length; nMs += rest.ms.length;
    this.model = {
      rows: visible, allRows: rows, rest: rest.ms.length && inWin(rest.ms) ? rest : null, w0, w1, dd,
      syms: this.syms, groups: this.groups, nMs, title: S.Title, cls: S.Class, proj: this.db.projName, source: this.db.source,
      pages: visible.length ? Math.ceil(visible.length / S.MaxRows) : 0, maxRows: S.MaxRows,
      rowSource: this.rowSourceText(), msSource: this.msSourceText(), vgOn: S.VGrpMode > 0
    };
    return this.model;
  }
  rowSourceText() {
    const a = []; for (const l of this.S.LV) { if (!l.f) break; a.push(l.f + (l.to ? ' (' + l.to + ')' : '')); }
    return a.length ? POAP.t('gruppiert nach {0}', a.join(' / ')) : '-';
  }
  msSourceText() {
    const S = this.S;
    switch (S.MsSrc) {
      case 1: return POAP.t('  |  Meilensteine: alle') + (S.MsIdPrefix ? POAP.t(', ID beginnt mit {0}', S.MsIdPrefix) : '');
      case 2: return POAP.t('  |  Meilensteine: WBS "{0}"', S.MsFilter) + (S.MsIdPrefix ? POAP.t(', ID beginnt mit {0}', S.MsIdPrefix) : '');
      case 3: return POAP.t('  |  Meilensteine: Code {0} = {1}', S.MsCode, S.MsFilter);
      default: return '';
    }
  }
}
POAP.Engine = Engine;
})();
