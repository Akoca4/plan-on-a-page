/* =============================================================================
   Plan-on-a-Page (Browser) – Zeichnung (SVG)
   Gleicher Aufbau wie die Visio-/Excel-Version: Titel oben, je Band eine Zeile mit
   Balken, Meilenstein-Symbole im Balken, Beschriftung darunter, Leerzeile,
   Obergruppe senkrecht links, Stichtag, Legende unten. Maße in Zoll (A3 quer breit).
   ============================================================================= */
'use strict';
(function () {
const POAP = window.POAP;
const C = { TITLE: '1B2A41', TEXT: '1B2A41', MUTED: '6B7785', MS: '7B3FA0', MS_DONE: '2E9E44', DD: 'C00000', LBL: '44505C' };
const PAGE_W = 16.54, RH = 0.32, BAR = 0.16, MSZ = 0.2, LH = 0.18, SPACER = 0.07, GAP = 0.14, PX = 72;
POAP.COLORS = C;

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const n2 = (x) => Math.round(x * PX * 100) / 100;

class SvgPage {
  constructor() { this.parts = []; this.ops = []; }      // ops = Zeichenbefehle für PowerPoint / Visio
  rect(x, y, w, h, fill, line, dash, extra) {
    this.ops.push({ t: 'rect', x, y, w: Math.max(w, 0), h: Math.max(h, 0), fill: fill || '', line: line || '', dash: !!dash });
    this.parts.push('<rect x="' + n2(x) + '" y="' + n2(y) + '" width="' + n2(Math.max(w, 0)) + '" height="' + n2(Math.max(h, 0)) + '" fill="' + (fill ? '#' + fill : 'none') + '"' +
      (line ? ' stroke="#' + line + '" stroke-width="0.75"' + (dash ? ' stroke-dasharray="4 3"' : '') : '') + (extra || '') + '/>');
  }
  line(x1, y1, x2, y2, col, wPt, dash) {
    this.ops.push({ t: 'line', x1, y1, x2, y2, col, wPt, dash: !!dash });
    this.parts.push('<line x1="' + n2(x1) + '" y1="' + n2(y1) + '" x2="' + n2(x2) + '" y2="' + n2(y2) + '" stroke="#' + col + '" stroke-width="' + wPt + '"' + (dash ? ' stroke-dasharray="3 2"' : '') + '/>');
  }
  text(x, y, w, h, txt, pt, col, bold, align, opts) {
    opts = opts || {};
    this.ops.push({ t: 'text', x, y, w, h, txt: String(txt), pt, col, bold: !!bold, align: align || 0, rotate: !!opts.rotate, tip: opts.title || '' });
    const anchor = align === 1 ? 'middle' : align === 2 ? 'end' : 'start';
    const tx = align === 1 ? x + w / 2 : align === 2 ? x + w - 0.014 : x + 0.014;
    const ty = y + h / 2;
    let t = '<text x="' + n2(tx) + '" y="' + n2(ty) + '" font-size="' + pt + '" fill="#' + col + '" text-anchor="' + anchor + '" dominant-baseline="central"' + (bold ? ' font-weight="bold"' : '');
    if (opts.rotate) t += ' transform="rotate(-90 ' + n2(tx) + ' ' + n2(ty) + ')"';
    t += '>' + (opts.title ? '<title>' + esc(opts.title) + '</title>' : '') + esc(txt) + '</text>';
    this.parts.push(t);
  }
  sym(xc, yc, s, shape, col, title) {
    this.ops.push({ t: 'sym', xc, yc, s, shape: shape || 'TRI', col, tip: title || '' });
    let el;
    const X = (v) => n2(v);
    switch (shape) {
      case 'CIR': el = '<circle cx="' + X(xc) + '" cy="' + X(yc) + '" r="' + X(s / 2) + '"'; break;
      case 'RECT': el = '<rect x="' + X(xc - s / 2.4) + '" y="' + X(yc - s / 2.4) + '" width="' + X(s / 1.2) + '" height="' + X(s / 1.2) + '"'; break;
      case 'DIA': el = '<polygon points="' + [xc, yc - s / 2, xc + s / 2, yc, xc, yc + s / 2, xc - s / 2, yc].map(X).join(',') + '"'; break;
      default: el = '<polygon points="' + [xc - s / 2, yc + s / 2, xc + s / 2, yc + s / 2, xc, yc - s / 2].map(X).join(',') + '"';
    }
    this.parts.push(el + ' fill="#' + col + '" stroke="#FFFFFF" stroke-width="0.9" stroke-linejoin="round">' + (title ? '<title>' + esc(title) + '</title>' : '') + '</' + (el.startsWith('<circle') ? 'circle' : el.startsWith('<rect') ? 'rect' : 'polygon') + '>');
  }
  svg(w, h) {
    return '<svg xmlns="http://www.w3.org/2000/svg" width="' + n2(w) + '" height="' + n2(h) + '" viewBox="0 0 ' + n2(w) + ' ' + n2(h) + '" font-family="Arial, Helvetica, sans-serif">' +
      '<rect width="100%" height="100%" fill="#FFFFFF"/>' + this.parts.join('') + '</svg>';
  }
}

/* Beschriftung eines Meilensteins (wie VBA) */
POAP.msLabel = function (E, t, sym, maxLen) {
  const S = E.S;
  if (S.LblClean) return POAP.trunc(POAP.cleanName(t.name), maxLen);
  if (S.SymMode === 2 && sym >= 0) { const a = POAP.ymd(t.e); return E.syms[sym].label + ' ' + String(a[1]).padStart(2, '0') + '/' + String(a[0]).slice(2); }
  return POAP.trunc(t.name, maxLen);
};

/* Meilensteine einer Zeile: gefiltert (Zeitfenster), sortiert, Dubletten (Datum+Symbol+Name) entfernt */
POAP.rowMilestones = function (E, M, list) {
  const T = E.db.tasks, seen = new Set(), out = [];
  const arr = list.filter(ti => T[ti].e >= M.w0 && T[ti].e < M.w1).sort((a, b) => T[a].e - T[b].e);
  for (const ti of arr) {
    const t = T[ti], sym = E.symOf(t);
    const k = Math.floor(t.e) + '|' + sym + '|' + t.name.substr(0, 20).toLowerCase();
    if (seen.has(k)) continue; seen.add(k); out.push({ ti, t, sym });
  }
  return out;
};

/* Eine Seite zeichnen: Zeilen j0..j1 der Anzeige-Reihenfolge; withEnd = Sammelzeile + Legende */
POAP.drawPage = function (E, M, j0, j1, withEnd, pageInfo, pageW) {
  const PW = pageW || PAGE_W;
  const S = E.S, P = new SvgPage(), T = E.db.tasks;
  const used = { sym: new Set(), def: false, done: false };
  const y0 = POAP.ymd(M.w0)[0], y1 = POAP.ymd(M.w1)[0], nYears = y1 - y0;
  const BW = 4.6, DW = 0.95, xG = 0.3, xL = M.vgOn ? xG + 0.48 : xG, x0 = xL + BW + DW + DW + 0.1, x1 = PW - 0.3;
  const X = (d) => x0 + (x1 - x0) * (Math.min(Math.max(d, M.w0), M.w1) - M.w0) / (M.w1 - M.w0);
  // Kopf
  P.text(xG, 0.25, 11, 0.4, M.title + (pageInfo ? '  (' + pageInfo + ')' : ''), 20, C.TITLE, true);
  P.text(xG, 0.66, 12.5, 0.2, POAP.trunc(POAP.t('Projekt {0}  |  Quelle: {1}  |  Zeilen: {2}{3}', M.proj, M.source, M.rowSource, M.msSource), 200), 9, C.MUTED);
  P.text(x1 - 3, 0.25, 3, 0.25, POAP.t('Stand: {0}', POAP.fmtDate(M.dd)), 11, C.TEXT, true, 2);
  if (M.cls) { P.rect(x1 - 1, 0.56, 1, 0.22, C.DD); P.text(x1 - 1, 0.56, 1, 0.22, M.cls, 9, 'FFFFFF', true, 1); }
  // Zeitachse: Kopf umstellbar (S.TimeScale) – 1 Jahre, 2 + Quartale, 3 + Monate, 4 + Monate + Tage, 0 automatisch
  const yHdr = 1.0;
  let mode = +S.TimeScale || 0;
  if (!mode) mode = nYears > 16 ? 1 : nYears <= 2 ? 3 : 2;
  if (mode >= 3 && (x1 - x0) / (nYears * 12) < 0.065) mode = 2;      // Monate zu schmal -> Quartale
  if (mode === 2 && (x1 - x0) / (nYears * 4) < 0.16) mode = 1;       // Quartale zu schmal -> nur Jahre
  const RW = 0.24, hh = mode === 1 ? 0.3 : mode === 4 ? 0.24 + 2 * 0.2 : 0.24 + 0.2;
  P.rect(xL, yHdr, x1 - xL, hh, 'EEF1F4');
  P.text(xL, yHdr, BW, hh, POAP.t('Band'), 11, C.TEXT, true);
  P.text(xL + BW, yHdr, DW, hh, POAP.t('Anfang'), 11, C.TEXT, true, 1);
  P.text(xL + BW + DW, yHdr, DW, hh, POAP.t('Ende'), 11, C.TEXT, true, 1);
  const MN = POAP.t('Jan|Feb|Mär|Apr|Mai|Jun|Jul|Aug|Sep|Okt|Nov|Dez').split('|'), ML = POAP.t('JFMAMJJASOND');
  for (let yy = y0; yy < y1; yy++) {
    let xa = X(POAP.day(yy, 1, 1)), xb = X(POAP.day(yy + 1, 1, 1));
    P.text(xa, yHdr, xb - xa, mode === 1 ? hh : RW, String(yy), nYears > 16 ? 8 : 11, C.TEXT, true, 1);
    if (mode === 2) for (let q = 0; q < 4; q++) {
      xa = X(POAP.day(yy, 1 + 3 * q, 1)); xb = X(q < 3 ? POAP.day(yy, 4 + 3 * q, 1) : POAP.day(yy + 1, 1, 1));
      if (xb - xa > 0.16) P.text(xa, yHdr + RW, xb - xa, 0.2, POAP.t('Q') + (q + 1), 7.5, C.MUTED, false, 1);
      if (q) P.line(xa, yHdr + RW, xa, yHdr + hh, 'C9D0D8', 0.5);
    }
    if (mode >= 3) for (let mo = 0; mo < 12; mo++) {
      const d0 = POAP.day(yy, mo + 1, 1), d1 = mo < 11 ? POAP.day(yy, mo + 2, 1) : POAP.day(yy + 1, 1, 1);
      xa = X(d0); xb = X(d1); const wM = xb - xa;
      const lab = wM > 0.42 ? MN[mo] : wM > 0.065 ? ML[mo] : '';
      if (lab) P.text(xa, yHdr + RW, wM, 0.2, lab, wM > 0.1 ? 7.5 : 6, C.MUTED, false, 1);
      if (mo && wM > 0.065) P.line(xa, yHdr + RW, xa, yHdr + hh, 'C9D0D8', 0.5);
      if (mode === 4) {
        const nd = Math.round(d1 - d0), wD = wM / nd;
        const step = wD >= 0.14 ? 1 : wD * 7 >= 0.16 ? 7 : wD * 14 >= 0.16 ? 14 : 0;
        if (step) for (let dd = 1; dd <= nd; dd += step) if (step === 1 || nd - dd >= step * 0.7) P.text(xa + (dd - 1) * wD, yHdr + RW + 0.2, Math.max(wD, 0.16), 0.2, String(dd), 6.5, C.MUTED, false, step === 1 ? 1 : 0);
      }
    }
  }
  let y = yHdr + hh + 0.08;
  const runs = []; let prevVG = null;
  const putMs = (list, rowTop, withLabels) => {
    const lane = [-1000, -1000, -1000, -1000]; let nL = 0;
    for (const m of POAP.rowMilestones(E, M, list)) {
      let col = C.MS, shp = 'TRI';
      if (m.sym >= 0) { col = E.syms[m.sym].color; shp = E.syms[m.sym].shape; used.sym.add(m.sym); } else used.def = true;
      if (m.t.done) { col = C.MS_DONE; used.done = true; }
      const xc = X(m.t.e);
      P.sym(xc, rowTop + RH / 2, MSZ, shp, col, POAP.fmtDate(m.t.e) + '  ' + m.t.code + '  ' + m.t.name);
      if (!withLabels) continue;
      const lab = POAP.msLabel(E, m.t, m.sym, 30);
      const w = lab.length * 9.5 * 0.52 / 72 + 0.06;
      let lft = xc - 0.03; if (lft + w > x1) lft = x1 - w;
      for (let l = 0; l < 4; l++) {
        if (lane[l] + 0.05 <= lft) {
          nL = Math.max(nL, l + 1);
          P.text(lft, rowTop + RH + l * LH, w, LH, lab, 9.5, C.LBL, false, 0, { title: POAP.fmtDate(m.t.e) + '  ' + m.t.code + '  ' + m.t.name });
          lane[l] = lft + w; break;
        }
      }
    }
    return nL;
  };
  for (let j = j0; j <= j1; j++) {
    const r = M.rows[j];
    if (j === j0) runs.push({ s: y, n: r.vg });
    else if (r.vg !== prevVG) { runs[runs.length - 1].e = y; y += GAP; runs.push({ s: y, n: r.vg }); }
    prevVG = r.vg;
    const gc = r.color;
    if (r.lvl === 1 && r.bold) P.text(xL + 0.02, y, BW - 0.02, RH, POAP.trunc(r.label, 52), 12, gc, true);
    else { const ind = 0.12 * (r.lvl - 1); P.text(xL + 0.02 + ind, y, BW - 0.02 - ind, RH, POAP.trunc(r.label, 56), 11, C.TEXT, r.bold); }
    if (r.has) {
      P.text(xL + BW, y, DW, RH, POAP.fmtDate(r.s), 10, C.TEXT, false, 1);
      P.text(xL + BW + DW, y, DW, RH, POAP.fmtDate(r.e), 10, C.TEXT, false, 1);
      if (r.e >= M.w0 && r.s < M.w1) {
        let xa = X(r.s), xb = X(r.e); if (xb - xa < 0.03) xb = xa + 0.03;
        const yb = y + (RH - BAR) / 2;
        if (!S.Split) P.rect(xa, yb, xb - xa, BAR, POAP.tint(gc, 0.35));
        else {
          const cD = X(M.dd);
          if (xa < cD) P.rect(xa, yb, Math.min(xb, cD) - xa, BAR, gc);
          if (xb > cD) P.rect(Math.max(xa, cD), yb, xb - Math.max(xa, cD), BAR, POAP.tint(gc, 0.6));
        }
      }
    }
    const nL = putMs(r.ms, y, S.MsLabels);
    y += RH + nL * LH + SPACER;
  }
  if (runs.length) runs[runs.length - 1].e = y;
  if (withEnd && M.rest) {
    P.line(xL, y, x1, y, C.MUTED, 0.75);
    P.text(xL + 0.02, y, BW - 0.02, RH, POAP.t(M.rest.label), 12, C.TITLE, true);
    const nL = putMs(M.rest.ms, y, true);
    y += RH + nL * LH + SPACER;
  }
  const yEnd = y;
  for (let yy = y0; yy <= y1; yy++) { const xa = X(POAP.day(yy, 1, 1)); P.line(xa, yHdr, xa, yEnd, '9AA3AD', 0.5); }
  if (M.dd >= M.w0 && M.dd < M.w1) {
    const xa = X(M.dd);
    P.line(xa, yHdr + RW, xa, yEnd, C.DD, 1.5, true);
    P.text(xa - 0.8, yHdr - 0.2, 1.6, 0.18, POAP.t('Stichtag {0}', POAP.fmtDate(M.dd)), 9, C.DD, true, 1);
  }
  if (M.vgOn) for (const r of runs) {
    if (!r.n || !(r.e > r.s)) continue;
    P.rect(xG, r.s, 0.42, r.e - r.s, 'D9DEE4');
    P.text(xG, r.s, 0.42, r.e - r.s, r.n, 16, C.TEXT, true, 1, { rotate: true });
    P.rect(xG, r.s - 0.02, x1 - xG, r.e - r.s + 0.02, '', '6B7785', true);
  }
  let yL = yEnd + 0.15;
  if (withEnd) {
    let x = xL;
    P.text(x, yL, 1.6, 0.24, POAP.t('Balken:'), 10, C.TEXT, true); x += 1.6;
    if (S.Split) {
      P.rect(x, yL + 0.05, 0.35, 0.1, '5B6770'); { const l = POAP.t('bis Stichtag'), wl = Math.max(1.1, l.length * 9 * 0.52 / 72 + 0.1); P.text(x + 0.4, yL, wl, 0.24, l, 9, C.MUTED); x += wl + 0.4; }
      P.rect(x, yL + 0.05, 0.35, 0.1, POAP.tint('5B6770', 0.6)); { const l = POAP.t('ab Stichtag'), wl = Math.max(1.1, l.length * 9 * 0.52 / 72 + 0.1); P.text(x + 0.4, yL, wl, 0.24, l, 9, C.MUTED); x += wl + 0.4; }
    }
    P.text(x, yL, 8, 0.2, POAP.t('Balken = frühester Anfang bis spätestes Ende aller Aktivitäten der Zeile'), 9, C.MUTED);
    if (S.MsSrc > 0 && (used.def || used.done || used.sym.size)) {
      yL += 0.3; x = xL;
      P.text(x, yL, 1.6, 0.24, POAP.t('Meilensteine:'), 10, C.TEXT, true); x += 1.6;
      E.syms.forEach((s, i) => {
        if (!used.sym.has(i)) return;
        const wl = s.label.length * 9.5 * 0.52 / 72 + 0.1;
        P.sym(x + 0.08, yL + 0.1, 0.16, s.shape, s.color); P.text(x + 0.2, yL, wl, 0.24, s.label, 9.5, C.TEXT); x += 0.3 + wl;
      });
      if (used.def) { P.sym(x + 0.08, yL + 0.1, 0.16, 'TRI', C.MS); P.text(x + 0.2, yL, 1.2, 0.24, POAP.t(S.SymMode === 0 ? 'Meilenstein' : 'sonstige'), 9.5, C.TEXT); x += 1.45; }
      if (used.done) { P.sym(x + 0.08, yL + 0.1, 0.16, 'TRI', C.MS_DONE); P.text(x + 0.2, yL, 1.1, 0.24, POAP.t('erreicht'), 9.5, C.TEXT); }
    }
    yL += 0.35;
  }
  const h = Math.max(yL + 0.1, yEnd + 0.3);
  return { svg: P.svg(PW, h), w: PW, h, ops: P.ops };
};

/* Alle Seiten der Vorschau: je MaxRows Zeilen (mode 'pages') oder alles auf einer Seite ('one') */
POAP.renderPages = function (E, M, mode, pageW) {
  if (!M.rows.length) return [];
  if (mode === 'one') return [POAP.drawPage(E, M, 0, M.rows.length - 1, true, '', pageW)];
  const out = [], n = M.rows.length, per = Math.max(1, M.maxRows), pages = Math.ceil(n / per);
  for (let p = 0; p < pages; p++) out.push(POAP.drawPage(E, M, p * per, Math.min(n, (p + 1) * per) - 1, p === pages - 1, pages > 1 ? (p + 1) + '/' + pages : '', pageW));
  return out;
};
})();
