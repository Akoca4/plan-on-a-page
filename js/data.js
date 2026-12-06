/* =============================================================================
   Plan-on-a-Page (Browser) – Daten einlesen
   Primavera P6 (XER) und Microsoft Project (XML / MSPDI) werden in dieselbe
   Struktur gebracht (wie in der VBA-Version: WBS, Code-Typen, Codes, Aktivitäten).
   Datum = Tageszahl (Tage seit 1970-01-01, UTC) mit Bruchteil für die Uhrzeit.
   ============================================================================= */
'use strict';
const POAP = window.POAP || (window.POAP = {});

POAP.day = function (y, m, d) { return Date.UTC(y, m - 1, d) / 864e5; };
POAP.dayToDate = function (n) { return new Date(Math.round(n * 864e5)); };
POAP.ymd = function (n) { const d = POAP.dayToDate(Math.floor(n)); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()]; };
POAP.fmtDate = function (n) {
  if (n === null || n === undefined || isNaN(n)) return '';
  const a = POAP.ymd(n); return String(a[2]).padStart(2, '0') + '.' + String(a[1]).padStart(2, '0') + '.' + a[0];
};
POAP.parseDate = function (s) {               // "yyyy-mm-dd hh:nn" bzw. "yyyy-mm-ddThh:nn:ss"
  if (!s || s.length < 10) return 0;
  const y = +s.substr(0, 4), m = +s.substr(5, 2), d = +s.substr(8, 2);
  if (!y || !m || !d) return 0;
  let v = POAP.day(y, m, d);
  if (s.length >= 16) v += (+s.substr(11, 2) * 60 + +s.substr(14, 2)) / 1440;
  return v;
};
POAP.userDate = function (s) {                // "TT.MM.JJJJ" oder "JJJJ-MM-TT"
  s = (s || '').trim(); if (s.length < 8) return 0;
  if (s[4] === '-') return Math.floor(POAP.parseDate(s));
  const a = s.split('.'); if (a.length < 3) return 0;
  const y = +a[2], m = +a[1], d = +a[0]; if (!y || !m || !d) return 0;
  return POAP.day(y < 100 ? 2000 + y : y, m, d);
};

function newDB() {
  return {
    projName: '', recalc: 0, source: '',
    wbs: new Map(),          // id -> {id, parent, name, short, seq, root}
    types: new Map(),        // Name -> typeId
    typeName: new Map(),     // typeId -> Name
    typeCnt: new Map(),      // typeId -> Anzahl Zuordnungen
    codes: new Map(),        // codeId -> {id, short, name, parent, type, seq}
    tasks: [],               // {id, code, name, wbs, s, e, mile, done, typ, stat}
    taskIdx: new Map(),      // task_id -> Index
    asg: new Map()           // typeId -> Map(task_id -> codeId)
  };
}

function finishDB(db) {
  // Tiefe der WBS, Baum-Schlüssel (P6-Reihenfolge), Code-Reihenfolge
  const depth = new Map();
  const wdepth = (id) => {
    if (depth.has(id)) return depth.get(id);
    const w = db.wbs.get(id); let d = 0;
    if (w && !w.root && db.wbs.has(w.parent)) d = wdepth(w.parent) + 1;
    depth.set(id, d); return d;
  };
  db.maxWbsDepth = 0;
  for (const id of db.wbs.keys()) db.maxWbsDepth = Math.max(db.maxWbsDepth, wdepth(id));
  db.wbsDepth = wdepth;
  db.tasks.forEach((t, i) => db.taskIdx.set(t.id, i));
  return db;
}

/* ------------------------------ XER ------------------------------------- */
POAP.parseXER = function (text, fileName) {
  const db = newDB(); db.source = fileName || 'XER';
  const want = new Set(['PROJECT', 'PROJWBS', 'ACTVTYPE', 'ACTVCODE', 'TASK', 'TASKACTV']);
  let table = '', fi = null, use = false;
  let iT = null, iA = null;
  let pos = 0; const n = text.length;
  while (pos < n) {
    let e = text.indexOf('\n', pos); if (e < 0) e = n;
    let line = text.substring(pos, e); pos = e + 1;
    if (line.length < 2) continue;
    if (line.charCodeAt(line.length - 1) === 13) line = line.slice(0, -1);
    const tag = line.substr(0, 2);
    if (tag === '%T') { table = line.substr(3); use = want.has(table); fi = null; continue; }
    if (!use) continue;
    if (tag === '%F') {
      const v = line.split('\t'); fi = {};
      for (let j = 1; j < v.length; j++) fi[v[j]] = j;
      if (table === 'TASK') iT = { id: fi.task_id, code: fi.task_code, type: fi.task_type, stat: fi.status_code, name: fi.task_name, wbs: fi.wbs_id,
        as: fi.act_start_date, ae: fi.act_end_date, es: fi.early_start_date, ee: fi.early_end_date };
      if (table === 'TASKACTV') iA = { task: fi.task_id, type: fi.actv_code_type_id, code: fi.actv_code_id };
      continue;
    }
    if (tag !== '%R' || !fi) continue;
    const v = line.split('\t'); const F = (k) => (fi[k] !== undefined ? (v[fi[k]] || '') : '');
    switch (table) {
      case 'PROJECT':
        if (!db.projName) { db.projName = F('proj_short_name'); db.recalc = POAP.parseDate(F('last_recalc_date')); }
        break;
      case 'PROJWBS': {
        const id = F('wbs_id');
        db.wbs.set(id, { id, parent: F('parent_wbs_id'), name: F('wbs_name'), short: F('wbs_short_name'), seq: +F('seq_num') || 0, root: F('proj_node_flag') === 'Y' });
        break; }
      case 'ACTVTYPE':
        db.types.set(F('actv_code_type'), F('actv_code_type_id')); db.typeName.set(F('actv_code_type_id'), F('actv_code_type'));
        break;
      case 'ACTVCODE': {
        const id = F('actv_code_id');
        db.codes.set(id, { id, short: F('short_name'), name: F('actv_code_name'), parent: F('parent_actv_code_id'), type: F('actv_code_type_id'), seq: +F('seq_num') || 0 });
        break; }
      case 'TASK': {
        let s = POAP.parseDate(v[iT.as] || '') || POAP.parseDate(v[iT.es] || '');
        let e2 = POAP.parseDate(v[iT.ae] || '') || POAP.parseDate(v[iT.ee] || '');
        if (!s) s = e2; if (!e2) e2 = s; if (!s) break;
        const typ = v[iT.type] || '', stat = v[iT.stat] || '';
        db.tasks.push({ id: v[iT.id], code: v[iT.code] || '', name: v[iT.name] || '', wbs: v[iT.wbs] || '', s, e: e2,
          mile: typ !== 'TT_Task', done: stat === 'TK_Complete', typ, stat });
        break; }
      case 'TASKACTV': {
        const ty = v[iA.type];
        let m = db.asg.get(ty); if (!m) { m = new Map(); db.asg.set(ty, m); }
        m.set(v[iA.task], v[iA.code]);
        db.typeCnt.set(ty, (db.typeCnt.get(ty) || 0) + 1);
        break; }
    }
  }
  return finishDB(db);
};

/* ----------------------- Microsoft Project (MSPDI-XML) ------------------ */
POAP.parseMSPDI = function (text, fileName) {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  const root = doc.documentElement;
  if (!root || root.localName !== 'Project' || (root.namespaceURI || '').indexOf('schemas.microsoft.com/project') < 0) {
    throw new Error('Keine Microsoft-Project-XML-Datei (MSPDI). In MS Project: Datei > Speichern unter > XML-Format. ' +
      '(Eine XML aus Primavera P6 ist keine MS-Project-XML – für P6 bitte die XER nehmen.)');
  }
  const kids = (el, name) => Array.from(el.children).filter(c => c.localName === name);
  const kid = (el, name) => { for (const c of el.children) if (c.localName === name) return c; return null; };
  const txt = (el, name) => { const c = kid(el, name); return c ? c.textContent : ''; };
  const db = newDB(); db.source = fileName || 'MS Project';
  db.projName = txt(root, 'Title') || txt(root, 'Name') || 'Projekt';
  db.recalc = POAP.parseDate(txt(root, 'StatusDate')) || POAP.parseDate(txt(root, 'CurrentDate'));
  // Feldnamen der benutzerdefinierten Felder (nur Text und Gliederungscode)
  const fld = new Map();
  const eas = kid(root, 'ExtendedAttributes');
  if (eas) for (const ea of kids(eas, 'ExtendedAttribute')) {
    let nm = txt(ea, 'FieldName'); const l = nm.toLowerCase();
    if (l.startsWith('text') || l.startsWith('outline') || l.startsWith('gliederung')) {
      if (txt(ea, 'Alias')) nm = txt(ea, 'Alias') + ' (' + nm + ')';
      fld.set(txt(ea, 'FieldID'), nm);
    }
  }
  // Ressourcen je Vorgang
  const res = new Map(), taskRes = new Map();
  const rs = kid(root, 'Resources'); if (rs) for (const r of kids(rs, 'Resource')) res.set(txt(r, 'UID'), txt(r, 'Name'));
  const asgs = kid(root, 'Assignments');
  if (asgs) for (const a of kids(asgs, 'Assignment')) {
    const nm = res.get(txt(a, 'ResourceUID')); if (!nm) continue;
    const u = txt(a, 'TaskUID'); taskRes.set(u, taskRes.has(u) ? taskRes.get(u) + '; ' + nm : nm);
  }
  db.wbs.set('ROOT', { id: 'ROOT', parent: '', name: db.projName, short: db.projName, seq: 0, root: true });
  const stack = ['ROOT']; let top = 0, seq = 0;
  const addCode = (uid, typeName, val) => {
    val = (val || '').trim(); if (!val) return;
    if (!db.types.has(typeName)) { const id = 'MT' + (db.types.size + 1); db.types.set(typeName, id); db.typeName.set(id, typeName); }
    const tid = db.types.get(typeName), key = tid + '|' + val;
    let cid = POAP._mspCode.get(key);
    if (!cid) { cid = 'MC' + (POAP._mspCode.size + 1); POAP._mspCode.set(key, cid); db.codes.set(cid, { id: cid, short: val, name: val, parent: '', type: tid, seq: POAP._mspCode.size }); }
    let m = db.asg.get(tid); if (!m) { m = new Map(); db.asg.set(tid, m); }
    m.set(uid, cid); db.typeCnt.set(tid, (db.typeCnt.get(tid) || 0) + 1);
  };
  POAP._mspCode = new Map();
  const ts = kid(root, 'Tasks');
  if (ts) for (const t of kids(ts, 'Task')) {
    if (txt(t, 'IsNull') === '1' || txt(t, 'UID') === '0' || !txt(t, 'Name')) continue;
    const uid = txt(t, 'UID');
    let lvl = Math.max(1, Math.min(59, +txt(t, 'OutlineLevel') || 1));
    if (lvl > top + 1) lvl = top + 1;
    const par = stack[lvl - 1];
    const code = txt(t, 'WBS') || txt(t, 'ID');
    if (txt(t, 'Summary') === '1') {
      db.wbs.set('S' + uid, { id: 'S' + uid, parent: par, name: txt(t, 'Name'), short: code || txt(t, 'Name'), seq: ++seq, root: false });
      stack[lvl] = 'S' + uid; top = lvl; continue;
    }
    top = lvl - 1;
    const as = POAP.parseDate(txt(t, 'ActualStart')), ae = POAP.parseDate(txt(t, 'ActualFinish'));
    let s = as || POAP.parseDate(txt(t, 'Start')), e = ae || POAP.parseDate(txt(t, 'Finish'));
    if (!s) s = e; if (!e) e = s; if (!s) continue;
    const pct = +txt(t, 'PercentComplete') || 0, mile = txt(t, 'Milestone') === '1';
    const stat = pct >= 100 ? 'TK_Complete' : (pct > 0 || as ? 'TK_Active' : 'TK_NotStart');
    db.tasks.push({ id: uid, code, name: txt(t, 'Name'), wbs: par, s, e, mile, done: pct >= 100, typ: mile ? 'TT_FinMile' : 'TT_Task', stat });
    for (const ea of kids(t, 'ExtendedAttribute')) { const nm = fld.get(txt(ea, 'FieldID')); if (nm) addCode(uid, nm, txt(ea, 'Value')); }
    if (taskRes.has(uid)) addCode(uid, 'Ressourcen', taskRes.get(uid));
  }
  return finishDB(db);
};

/* Datei (File-Objekt) lesen und passenden Parser wählen */
POAP.readFile = function (file, source) {
  return file.arrayBuffer().then(buf => {
    const low = file.name.toLowerCase();
    if (low.endsWith('.mpp') || low.endsWith('.mpt')) {
      throw new Error('Eine .mpp-Datei kann der Browser nicht lesen. Bitte in MS Project: Datei > Speichern unter > "XML-Format (*.xml)" und die .xml laden.');
    }
    if (low.endsWith('.xml') || source === 'MSP') {
      let text = new TextDecoder('utf-8').decode(buf);
      return POAP.parseMSPDI(text, file.name);
    }
    // XER: P6 schreibt Windows-1252; enthält die Datei gültiges UTF-8, wird das genommen
    let text;
    try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); }
    catch (e) { text = new TextDecoder('windows-1252').decode(buf); }
    return POAP.parseXER(text, file.name);
  });
};
