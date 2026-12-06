/* =============================================================================
   Plan-on-a-Page (Browser) – Ausgabe
   Excel  : Blatt "Plan-on-a-Page" in Zeilen und Spalten (wie VBA-Version 17 XL / 19)
            + Tabellen "Bänder" und "Meilensteine"
   PowerPoint / Visio: siehe office.js
   Bild   : SVG / PNG der Vorschau
   ============================================================================= */
'use strict';
(function () {
const POAP = window.POAP;
const C = () => POAP.COLORS;
const SYMCHAR = { DIA: '◆', CIR: '●', RECT: '■', TRI: '▲' };
const R_TITLE = 1, R_YEAR = 5, R_QTR = 6, R_MON = 7, R_DATA = 8, C_G = 1, C_LBL = 2, C_S = 3, C_E = 4, C_T0 = 6;

POAP.download = function (blob, name) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
};
POAP.safeName = (s) => String(s || 'Plan').replace(/[\\/:*?"<>|]+/g, '_').replace(/\s+/g, '_').substr(0, 60);
const stamp = () => { const d = new Date(); return d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0'); };

/* ---------------- Daten-Zeilen (Tabellen Bänder / Meilensteine) ---------------- */
POAP.dataRows = function (E, M) {
  const T = E.db.tasks, bands = [], ms = [];
  M.rows.forEach((r, i) => {
    const nMs = POAP.rowMilestones(E, M, r.ms).length;
    bands.push({ nr: i + 1, vg: r.vg || '', lvl: r.lvl, label: r.label, path: E.nodePath(r.node), s: r.has ? r.s : null, e: r.has ? r.e : null,
      dur: r.has ? Math.round(r.e - r.s) : null, nMs, color: '#' + r.color, page: Math.floor(i / M.maxRows) + 1, node: r.node });
  });
  const pushMs = (list, nr, band, vg, src) => {
    for (const m of POAP.rowMilestones(E, M, list)) {
      const sym = m.sym >= 0 ? E.syms[m.sym] : null, a = POAP.ymd(m.t.e);
      ms.push({ nr, band, vg, date: m.t.e, id: m.t.code, name: m.t.name, label: POAP.msLabel(E, m.t, m.sym, 60),
        sym: sym ? sym.label : POAP.t(E.S.SymMode === 0 ? 'Meilenstein' : 'sonstige'), shape: sym ? sym.shape : 'TRI',
        color: '#' + (m.t.done ? C().MS_DONE : sym ? sym.color : C().MS), status: POAP.t(m.t.done ? 'erreicht' : 'offen'),
        month: a[0] + '-' + String(a[1]).padStart(2, '0'), src });
    }
  };
  M.rows.forEach((r, i) => pushMs(r.ms, i + 1, r.label, r.vg || '', POAP.t('Band')));
  if (M.rest) pushMs(M.rest.ms, 0, POAP.t(M.rest.label), '', POAP.t('Sammelzeile'));
  return { bands, ms };
};

function putTable(ws, name, headers, rows, fmts, widths) {
  ws.grid = true;
  headers = headers.map(h => POAP.t(h));
  headers.forEach((h, j) => { ws.set(1, j + 1, h, { font: { b: true, color: 'FFFFFF', sz: 9 }, fill: '231EDC' }); ws.col(j + 1, widths[j] || 14); });
  rows.forEach((r, i) => r.forEach((v, j) => {
    if (v === null || v === undefined || v === '') return;
    ws.set(i + 2, j + 1, v, fmts[j] ? { numFmt: fmts[j] } : null);
  }));
  const last = Math.max(2, rows.length + 1);
  ws.addTable(name, 1, 1, last, headers.length, headers);
  ws.freeze(2, 1);
}

function addDataSheets(wb, E, M, D) {
  const DF = 'dd.mm.yyyy', xd = (d) => (d === null || d === undefined ? null : POAP.xlDate(d));
  const wsB = wb.addSheet(POAP.t('Bänder'));
  putTable(wsB, 'Baender', ['Band_Nr', 'Obergruppe', 'Ebene', 'Band', 'Pfad', 'Anfang', 'Ende', 'Dauer_Tage', 'Anzahl_Meilensteine', 'Farbe', 'Seite'],
    D.bands.map(b => [b.nr, b.vg, b.lvl, b.label, b.path, xd(b.s), xd(b.e), b.dur, b.nMs, b.color, b.page]),
    [null, null, null, null, null, DF, DF], [9, 14, 7, 44, 60, 12, 12, 11, 12, 10, 7]);
  const wsM = wb.addSheet(POAP.t('Meilensteine'));
  putTable(wsM, 'Meilensteine', ['Band_Nr', 'Band', 'Obergruppe', 'Datum', 'Monat', 'Aktivitaets_ID', 'Name', 'Beschriftung', 'Symbol', 'Form', 'Farbe', 'Status', 'Zeile'],
    D.ms.map(m => [m.nr, m.band, m.vg, xd(m.date), m.month, m.id, m.name, m.label, m.sym, m.shape, m.color, m.status, m.src]),
    [null, null, null, DF], [9, 40, 14, 12, 9, 22, 60, 36, 24, 7, 10, 10, 12]);
}

/* ---------------------- Excel: Plan in Zeilen und Spalten ---------------------- */
function buildPlanSheet(ws, E, M, j0, j1, withEnd, pageInfo, W) {
  W = W || {};
  if (j0 === undefined) { j0 = 0; j1 = M.rows.length; withEnd = true; }
  const S = E.S, T = E.db.tasks, col = C();
  const y0 = POAP.ymd(M.w0)[0], y1 = POAP.ymd(M.w1)[0], nYears = y1 - y0;
  const quarter = S.XlGrid === 1 || (S.XlGrid === 2 && nYears > 8);
  const nCols = quarter ? nYears * 4 : nYears * 12, lastCol = C_T0 + nCols - 1;
  const xcol = (d) => { if (d < M.w0 || d >= M.w1) return -1; const a = POAP.ymd(d); return C_T0 + (quarter ? (a[0] - y0) * 4 + Math.floor((a[1] - 1) / 3) : (a[0] - y0) * 12 + a[1] - 1); };
  const colW = W.t || (quarter ? 2.3 : 0.9), wLbl = W.lbl || 40;
  // Spaltenbreite in Punkt eher knapp schätzen -> Beschriftungen überlappen sicher nicht
  const colWch = (c) => (c === C_G ? (M.vgOn ? 6 : 0.5) : c === C_LBL ? wLbl : (c === C_S || c === C_E) ? 12 : c === C_E + 1 ? 0.5 : colW);
  const colPt = (c) => colWch(c) * 4.4;            // eher knapp -> Beschriftungen überlappen nicht
  const colsFor = (c0, pt) => { let c = c0; while (pt > 0 && c < c0 + 400) { pt -= colPt(c); c++; } return c - c0; };
  ws.grid = true; ws.zoom = 85;
  ws.col(C_G, M.vgOn ? 6 : 0.5); ws.col(C_LBL, wLbl); ws.col(C_S, 12); ws.col(C_E, 12); ws.col(C_E + 1, 0.5);
  for (let c = C_T0; c <= lastCol; c++) ws.col(c, colW);
  // Kopf
  ws.set(R_TITLE, 1, M.title + (pageInfo ? '  (' + pageInfo + ')' : ''), { font: { sz: 18, b: true, color: col.TITLE } }); ws.row(R_TITLE, 26);
  ws.set(2, 1, POAP.t('Projekt {0}  |  Quelle: {1}  |  Zeilen: {2}{3}', M.proj, M.source, M.rowSource, M.msSource), { font: { sz: 8, color: col.MUTED } });
  ws.set(3, 1, POAP.t('Stand: {0}', POAP.fmtDate(M.dd)), { font: { sz: 10, b: true } });
  if (M.cls) ws.set(3, C_S, M.cls, { font: { b: true, color: 'FFFFFF' }, fill: col.DD, align: { h: 'center' } });
  // Zeitachse
  const hdrFill = 'EEF1F4';
  let xlMode = +S.TimeScale || 0; if (!xlMode) xlMode = quarter ? 2 : 3;   // Excel: feinste Stufe = Monat
  ws.styleRange(R_YEAR, 1, R_MON, lastCol, { fill: hdrFill });
  ws.set(R_YEAR, C_LBL, POAP.t('Band'), { font: { b: true, sz: 10 } }); ws.set(R_YEAR, C_S, POAP.t('Anfang'), { font: { b: true, sz: 10 }, align: { h: 'center' } }); ws.set(R_YEAR, C_E, POAP.t('Ende'), { font: { b: true, sz: 10 }, align: { h: 'center' } });
  for (let y = y0; y < y1; y++) {
    const c = xcol(POAP.day(y, 1, 1));
    ws.set(R_YEAR, c, y, { font: { b: true, sz: 9 }, align: { h: 'center' } }); ws.merge(R_YEAR, c, R_YEAR, c + (quarter ? 3 : 11));
    if (xlMode >= 2) for (let q = 0; q < 4; q++) {
      if (quarter) ws.set(R_QTR, c + q, POAP.t('Q') + (q + 1));
      else { ws.set(R_QTR, c + 3 * q, POAP.t('Q') + (q + 1)); ws.merge(R_QTR, c + 3 * q, R_QTR, c + 3 * q + 2); }
    }
    if (!quarter && xlMode >= 3) for (let i = 0; i < 12; i++) ws.set(R_MON, c + i, POAP.t('JFMAMJJASOND')[i]);
  }
  ws.styleRange(R_QTR, C_T0, R_MON, lastCol, { align: { h: 'center' }, font: { sz: 7, color: col.MUTED } });
  // Bänder
  let rw = R_DATA, prevG = -1, prevVG = null; const runs = [];
  const used = { sym: new Set(), def: false, done: false };
  const putMs = (list, bandRow, withLabels) => {
    const items = POAP.rowMilestones(E, M, list); if (!items.length) return 0;
    const laneEnd = [0, 0, 0, 0]; let nL = 0;
    for (const m of items) {
      const c = xcol(m.t.e); let ch = SYMCHAR.TRI, cl = col.MS;
      if (m.sym >= 0) { ch = SYMCHAR[E.syms[m.sym].shape] || SYMCHAR.TRI; cl = E.syms[m.sym].color; used.sym.add(m.sym); } else used.def = true;
      if (m.t.done) { cl = col.MS_DONE; used.done = true; }
      const old = ws.get(bandRow, c);
      if (old) ws.set(bandRow, c, old + ch); else ws.set(bandRow, c, ch, { font: { color: cl } });
      ws.style(bandRow, c, { align: { h: 'center', v: 'center' }, font: { sz: 10, b: true, name: 'Segoe UI Symbol' } });
      ws.comment(bandRow, c, POAP.fmtDate(m.t.e) + '  ' + m.t.code + '\n' + m.t.name + (m.t.done ? POAP.t('  (erreicht)') : ''));
      if (!withLabels) continue;
      const lab = POAP.msLabel(E, m.t, m.sym, 32);
      let wPt = lab.length * 4.5 + 4, cEnd = c;
      while (wPt > 0 && cEnd < C_T0 + nCols + 200) { wPt -= colPt(cEnd); cEnd++; }
      let c0 = c;                                   // am rechten Rand: Beschriftung nach links schieben
      if (cEnd > lastCol + 1) { c0 = Math.max(C_T0, lastCol + 1 - (cEnd - c)); cEnd = c0 + (cEnd - c); }
      for (let l = 0; l < 4; l++) {
        if (laneEnd[l] < c0) {
          nL = Math.max(nL, l + 1);
          ws.set(bandRow + 1 + l, c0, lab, { font: { sz: 8.5, color: col.LBL }, align: { h: 'left', v: 'center' } });
          laneEnd[l] = cEnd; break;
        }
      }
    }
    for (let l = 1; l <= nL; l++) ws.row(bandRow + l, 11.5);
    return nL;
  };
  const dd = M.dd;
  const cD = dd >= M.w1 ? lastCol : dd < M.w0 ? C_T0 - 1 : xcol(dd);
  M.rows.slice(j0, j1).forEach((r, k) => {
    if (k === 0) runs.push({ s: rw, n: r.vg });
    else if (r.vg !== prevVG) { runs[runs.length - 1].e = rw - 1; rw++; runs.push({ s: rw, n: r.vg }); }
    prevVG = r.vg;
    const gc = r.color;
    if (prevG >= 0 && r.grp !== prevG) ws.styleRange(rw, 1, rw, lastCol, { border: { t: { style: 'thin', color: '9AA3AD' } } });
    prevG = r.grp;
    const st = { align: { v: 'center', indent: Math.min(10, r.lvl - 1) || undefined } };
    if (r.lvl === 1 && r.bold) st.font = { b: true, color: gc, sz: 10 }; else st.font = { b: !!r.bold, sz: 9.5 };
    ws.set(rw, C_LBL, r.label, st);
    if (r.has) {
      ws.set(rw, C_S, POAP.xlDate(r.s), { numFmt: 'dd.mm.yyyy', align: { h: 'center', v: 'center' }, font: { sz: 9 } });
      ws.set(rw, C_E, POAP.xlDate(r.e), { numFmt: 'dd.mm.yyyy', align: { h: 'center', v: 'center' }, font: { sz: 9 } });
      if (r.e >= M.w0 && r.s < M.w1) {
        const cS = r.s < M.w0 ? C_T0 : xcol(r.s), cE = r.e >= M.w1 ? lastCol : xcol(r.e);
        if (!S.Split) ws.styleRange(rw, cS, rw, cE, { fill: POAP.tint(gc, 0.35) });
        else {
          if (cS <= cD) ws.styleRange(rw, cS, rw, Math.min(cE, cD), { fill: POAP.tint(gc, 0.3) });
          if (cE > cD) ws.styleRange(rw, Math.max(cS, cD + 1), rw, cE, { fill: POAP.tint(gc, 0.72) });
        }
      }
    }
    ws.row(rw, 12);
    rw += 1 + putMs(r.ms, rw, S.MsLabels);
    rw += 1;
  });
  if (runs.length) runs[runs.length - 1].e = rw - 1;
  if (M.rest && withEnd) {
    ws.styleRange(rw, 1, rw, lastCol, { border: { t: { style: 'thin', color: '6B7785' } } });
    ws.set(rw, C_LBL, POAP.t(M.rest.label), { font: { b: true, sz: 10 } }); ws.row(rw, 12);
    rw += 1 + putMs(M.rest.ms, rw, true); rw += 1;
  }
  const lastRow = Math.max(R_DATA, rw - 1);
  // Jahreslinien + Stichtag
  for (let y = y0; y < y1; y++) { const c = xcol(POAP.day(y, 1, 1)); for (let r = R_YEAR; r <= lastRow; r++) ws.style(r, c, { border: { l: { style: 'thin', color: '9AA3AD' } } }); }
  if (dd >= M.w0 && dd < M.w1) {
    const c = xcol(dd);
    for (let r = R_MON; r <= lastRow; r++) ws.style(r, c, { border: { l: { style: 'medium', color: col.DD } } });
    ws.set(4, c, POAP.t('Stichtag {0}', POAP.fmtDate(dd)), { font: { b: true, sz: 8, color: col.DD } });
  }
  // senkrechte Obergruppen
  if (M.vgOn) for (const g of runs) {
    if (!g.n || g.e < g.s) continue;
    ws.set(g.s, C_G, g.n, { align: { rot: 90, h: 'center', v: 'center' }, font: { b: true, sz: 14 }, fill: 'D9DEE4' });
    for (let r = g.s; r <= g.e; r++) ws.style(r, C_G, { fill: 'D9DEE4' });
    ws.merge(g.s, C_G, g.e, C_G);
    ws.box(g.s, C_G, g.e, lastCol, { style: 'dashed', color: '6B7785' });
  }
  // Legende (nur letzte Seite)
  let row = lastRow + 2, c = C_T0;
  if (withEnd) {
  ws.set(row, 1, POAP.t('Balken:'), { font: { b: true } });
  if (S.Split) {
    const bw = colsFor(c, 14);
    ws.styleRange(row, c, row, c + bw - 1, { fill: POAP.tint('5B6770', 0.3) }); ws.set(row, c + bw, POAP.t('bis Stichtag')); c += bw + colsFor(c + bw, POAP.t('bis Stichtag').length * 4.6 + 14);
    ws.styleRange(row, c, row, c + bw - 1, { fill: POAP.tint('5B6770', 0.72) }); ws.set(row, c + bw, POAP.t('ab Stichtag')); c += bw + colsFor(c + bw, POAP.t('ab Stichtag').length * 4.6 + 14);
  }
  ws.set(row, c, POAP.t('Balken = frühester Anfang bis spätestes Ende aller Aktivitäten der Zeile (monatsgenau)'), { font: { color: col.MUTED } });
  if (S.MsSrc > 0 && (used.def || used.done || used.sym.size)) {
    row++; c = C_T0;
    ws.set(row, 1, POAP.t('Meilensteine:  (Notiz an der Symbolzelle = Datum, ID, Name)'), { font: { b: true } });
    const symCell = (ch, color, label) => {
      ws.set(row, c, ch, { font: { color, b: true, sz: 11, name: 'Segoe UI Symbol' }, align: { h: 'left' } });
      const sw = colsFor(c, 12);
      ws.set(row, c + sw, label); c += sw + colsFor(c + sw, label.length * 4.6 + 12);
    };
    E.syms.forEach((s, i) => { if (used.sym.has(i)) symCell(SYMCHAR[s.shape] || SYMCHAR.TRI, s.color, s.label); });
    if (used.def) symCell(SYMCHAR.TRI, col.MS, POAP.t(S.SymMode === 0 ? 'Meilenstein' : 'sonstige'));
    if (used.done) symCell(SYMCHAR.TRI, col.MS_DONE, POAP.t('erreicht'));
  }
  } else row = lastRow;
  ws.row(R_DATA - 1, 11);
  // Druck: A3 quer, 1 Seite breit; Kopfzeilen wiederholen; fixieren
  ws.freeze(R_DATA, C_T0);
  for (let r = 1; r <= row + 1; r++) if (!ws.rows.has(r)) ws.row(r, 11.25);   // alle Höhen fest -> Seitenhöhe bekannt
  ws.lastCol = lastCol; ws.lastRow = row + 1;
}


// Excel: ein Blatt "Plan-on-a-Page"; je A3-Seite ein vollständiger Block (Titel "(1/2)", Stand, Stempel,
// Zeitachse, Spaltenköpfe) + manueller Seitenumbruch. Die Spaltenbreiten werden so berechnet, dass jeder
// Block das A3-Querformat ausfüllt (Breite : Höhe wie das Blatt) – Druck: 1 Seite breit, gleicher Maßstab.
const XL_PT_PER_CH = 4.65;                       // Excel: 1 Zeichen Spaltenbreite (Arial 8) ~ 4,65 pt (gemessen)
function planBlocks(E, M, W) {
  const per = Math.max(1, M.maxRows), n = Math.max(1, Math.ceil(M.rows.length / per)), out = [];
  for (let p = 0; p < n; p++) {
    const t = new POAP.Workbook().addSheet('x');
    buildPlanSheet(t, E, M, p * per, Math.min(M.rows.length, (p + 1) * per), p === n - 1, n > 1 ? (p + 1) + '/' + n : '', W);
    let h = 0; for (let r = 1; r <= t.lastRow; r++) h += t.rows.get(r) || 11.25;
    out.push({ sh: t, h });
  }
  return out;
}
function fitWidths(E, M, blocks) {
  const S = E.S, y0 = POAP.ymd(M.w0)[0], y1 = POAP.ymd(M.w1)[0], nYears = y1 - y0;
  const quarter = S.XlGrid === 1 || (S.XlGrid === 2 && nYears > 8), nCols = quarter ? nYears * 4 : nYears * 12;
  const hMax = Math.max.apply(null, blocks.map(b => b.h));
  const printW = (16.54 - 0.78) * 72, printH = (11.69 - 0.78) * 72;
  const wantPt = hMax * (printW / printH) * 1.03;          // 3 % Reserve: Breite bestimmt den Maßstab
  const wantCh = wantPt / XL_PT_PER_CH, fixed = (M.vgOn ? 6 : 0.5) + 12 + 12 + 0.5;
  const lbl = Math.max(50, Math.round(wantCh * 0.24));      // Bandspalte ~ 20 % wie in PowerPoint
  const t = Math.max(quarter ? 2.3 : 0.9, Math.round((wantCh - fixed - lbl) / nCols * 100) / 100);
  return { lbl, t, fixed, nCols, hMax, printW, printH };
}
POAP.exportExcel = async function (E, M) {
  const wb = new POAP.Workbook();
  let W = fitWidths(E, M, planBlocks(E, M, {}));
  let blocks = planBlocks(E, M, W);
  W = fitWidths(E, M, blocks); blocks = planBlocks(E, M, W);   // 2. Durchgang: Beschriftungszeilen hängen von der Breite ab
  const ws = wb.addSheet('Plan-on-a-Page');
  let off = 0;
  blocks.forEach((b, i) => {
    ws.appendFrom(b.sh, off);
    off += b.sh.lastRow;
    if (i < blocks.length - 1) ws.pageBreakAfter(off);
  });
  ws.grid = true; ws.zoom = 85; ws.freeze(1, C_T0);
  // Druckmaßstab: jede Seite füllt A3 quer aus – auch vergrößern (Excel vergrößert bei "An Seite anpassen" nie)
  const estW = (W.fixed + W.lbl + W.t * W.nCols) * XL_PT_PER_CH;
  const hMax = Math.max.apply(null, blocks.map(b => b.h));
  const scale = Math.max(10, Math.min(400, Math.floor(100 * Math.min(W.printW / (estW * 1.04), W.printH / (hMax * 1.03)))));
  ws.pageSetup({ paper: 8, landscape: true, scale, center: true });
  ws.printArea(1, 1, off, blocks[0].sh.lastCol);
  const D = POAP.dataRows(E, M);
  addDataSheets(wb, E, M, D);
  const blob = await wb.toBlob();
  const name = 'PlanOnAPage_' + POAP.safeName(M.proj) + '_' + stamp() + '.xlsx';
  POAP.download(blob, name); return name;
};

POAP.exportSVG = function (page, name) { POAP.download(new Blob([page.svg], { type: 'image/svg+xml' }), name); };
POAP.exportPNG = function (page, name, scale) {
  return new Promise((res, rej) => {
    scale = scale || 2.5;
    const img = new Image(), url = URL.createObjectURL(new Blob([page.svg], { type: 'image/svg+xml' }));
    img.onload = () => {
      const cv = document.createElement('canvas'); cv.width = Math.round(page.w * 72 * scale); cv.height = Math.round(page.h * 72 * scale);
      const g = cv.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height); g.drawImage(img, 0, 0, cv.width, cv.height);
      URL.revokeObjectURL(url); cv.toBlob(b => { POAP.download(b, name); res(); }, 'image/png');
    };
    img.onerror = rej; img.src = url;
  });
};
})();
