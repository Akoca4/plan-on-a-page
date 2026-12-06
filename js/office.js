/* =============================================================================
   Plan-on-a-Page (Browser) – Ausgabe PowerPoint (.pptx) und Visio (.vsdx)
   Beide nutzen dieselben Zeichenbefehle wie die Vorschau (layout.js):
   rect / line / text / sym in Zoll, y nach unten.
   PowerPoint: je "Zeilen je Seite" eine Folie, Folienformat 16:9, alle Folien gleicher Maßstab.
   Visio     : je "Zeilen je Seite" eine Zeichnungsseite A3 quer (wie PowerPoint), normale Visio-Formen.
   ============================================================================= */
'use strict';
(function () {
const POAP = window.POAP;
const A3W = 16.54, A3H = 11.69;
const stamp = () => { const d = new Date(); return d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0'); };

/* Seiten wie in PowerPoint: je "Zeilen je Seite" Bänder; alle Seiten gleicher Maßstab, passend auf ein Blatt W x H */
POAP.fitPages = function (E, M, W, H, minW) {
  let pages = POAP.renderPages(E, M, 'pages');
  const hMax = Math.max(...pages.map(p => p.h));
  const pw = Math.max(minW || pages[0].w, hMax * W / H);   // Zeitachse an das Seitenformat anpassen
  if (Math.abs(pw - pages[0].w) > 0.01) pages = POAP.renderPages(E, M, 'pages', pw);
  const hMax2 = Math.max(...pages.map(p => p.h));
  const sc = Math.min(W / pw, H / hMax2);
  return { pages, sc, ox: (W - pw * sc) / 2, oy: 0 };
};
/* PowerPoint: Bänder je Folie so wählen, dass die Schrift lesbar bleibt (Maßstab >= minSc),
   höchstens "Zeilen je Seite", gleichmäßig verteilt; alle Folien im gleichen Maßstab */
POAP.fitPagesReadable = function (E, M, W, H, minSc) {
  const n = M.rows.length; if (!n) return POAP.fitPages(E, M, W, H);
  const maxPer = Math.max(1, M.maxRows);
  let best = null;
  for (let np = Math.ceil(n / maxPer); np <= n; np++) {
    const per = Math.ceil(n / np), M2 = Object.assign({}, M, { maxRows: per });
    const fit = POAP.fitPages(E, M2, W, H, 14.6);
    best = fit;
    if (fit.sc >= minSc || per <= 4) break;
  }
  return best;
};
/* Zeichenbefehle maßstäblich verschieben/verkleinern */
POAP.scaleOps = function (ops, sc, ox, oy) {
  const X = (v) => ox + v * sc, Y = (v) => oy + v * sc;
  return ops.map(o => {
    switch (o.t) {
      case 'rect': return Object.assign({}, o, { x: X(o.x), y: Y(o.y), w: o.w * sc, h: o.h * sc });
      case 'line': return Object.assign({}, o, { x1: X(o.x1), y1: Y(o.y1), x2: X(o.x2), y2: Y(o.y2) });
      case 'text': return Object.assign({}, o, { x: X(o.x), y: Y(o.y), w: o.w * sc, h: o.h * sc, pt: Math.max(4, Math.round(o.pt * sc * 10) / 10) });
      case 'sym': return Object.assign({}, o, { xc: X(o.xc), yc: Y(o.yc), s: o.s * sc });
      default: return o;
    }
  });
};

/* ------------------------------- PowerPoint ------------------------------- */
POAP.exportPPTX = async function (E, M) {
  if (!window.PptxGenJS) throw new Error('PptxGenJS fehlt (lib/pptxgen.bundle.js nicht geladen).');
  const pptx = new window.PptxGenJS();
  // Folien 16:9 (13,333 x 7,5 Zoll). Alle Folien gleich: gleiche Breite, gleicher Maßstab, gleiche Lage.
  pptx.layout = 'LAYOUT_WIDE';
  pptx.title = M.title; pptx.author = 'Plan-on-a-Page';
  const SW = 13.333, SH = 7.5;
  const { pages, sc, ox, oy } = POAP.fitPagesReadable(E, M, SW, SH, 0.8);
  const ST = pptx.ShapeType;
  for (const pg of pages) {
    const slide = pptx.addSlide();
    const X = (v) => ox + v * sc, Y = (v) => oy + v * sc, L = (v) => v * sc;
    for (const o of pg.ops) {
      switch (o.t) {
        case 'rect':
          if (o.w <= 0 || o.h <= 0) break;
          slide.addShape(ST.rect, { x: X(o.x), y: Y(o.y), w: L(o.w), h: L(o.h),
            fill: o.fill ? { color: o.fill } : { type: 'none' },
            line: o.line ? { color: o.line, width: 0.75, dashType: o.dash ? 'dash' : 'solid' } : { type: 'none' } });
          break;
        case 'line': {
          const x = Math.min(o.x1, o.x2), y = Math.min(o.y1, o.y2);
          slide.addShape(ST.line, { x: X(x), y: Y(y), w: L(Math.abs(o.x2 - o.x1)), h: L(Math.abs(o.y2 - o.y1)),
            line: { color: o.col, width: o.wPt, dashType: o.dash ? 'sysDash' : 'solid' } });
          break; }
        case 'text': {
          const opt = { fontFace: 'Arial', fontSize: Math.max(4, Math.round(o.pt * sc * 10) / 10), color: o.col, bold: o.bold,
            align: o.align === 1 ? 'center' : o.align === 2 ? 'right' : 'left', valign: 'middle', margin: 0, fit: 'none', wrap: false };
          if (o.rotate) {             // senkrechte Obergruppe: Feld drehen
            const cx = o.x + o.w / 2, cy = o.y + o.h / 2;
            Object.assign(opt, { x: X(cx - o.h / 2), y: Y(cy - o.w / 2), w: L(o.h), h: L(o.w), rotate: 270, align: 'center' });
          } else Object.assign(opt, { x: X(o.x), y: Y(o.y), w: L(o.w), h: L(o.h) });
          slide.addText(o.txt, opt);
          break; }
        case 'sym': {
          const shp = o.shape === 'DIA' ? ST.diamond : o.shape === 'CIR' ? ST.ellipse : o.shape === 'RECT' ? ST.rect : ST.triangle;
          const s = o.shape === 'RECT' ? o.s / 1.2 : o.s;
          slide.addShape(shp, { x: X(o.xc - s / 2), y: Y(o.yc - s / 2), w: L(s), h: L(s), fill: { color: o.col }, line: { color: 'FFFFFF', width: 0.75 } });
          break; }
      }
    }
  }
  const name = 'PlanOnAPage_' + POAP.safeName(M.proj) + '_' + stamp() + '.pptx';
  const blob = await pptx.write({ outputType: 'blob' });
  POAP.download(blob, name);
  return name;
};

/* --------------------------------- Visio --------------------------------- */
const xe = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
const num = (v) => String(Math.round(v * 1e6) / 1e6);
const cell = (n, v, u) => '<Cell N="' + n + '" V="' + v + '"' + (u ? ' U="' + u + '"' : '') + '/>';
const NS = 'http://schemas.microsoft.com/office/visio/2012/main', RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function vsdxShapes(ops, H) {
  let id = 0; const out = [];
  const shape = (cx, cy, w, h, cells, geom, text, sections) => {
    id++;
    out.push('<Shape ID="' + id + '" Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">' +
      cell('PinX', num(cx), 'IN') + cell('PinY', num(H - cy), 'IN') + cell('Width', num(Math.max(w, 0.001)), 'IN') + cell('Height', num(Math.max(h, 0.001)), 'IN') +
      cell('LocPinX', num(Math.max(w, 0.001) / 2), 'IN') + cell('LocPinY', num(Math.max(h, 0.001) / 2), 'IN') + cells +
      (sections || '') + geom + (text !== undefined ? '<Text>' + xe(text) + '</Text>' : '') + '</Shape>');
  };
  const rectGeom = (noFill, noLine) => '<Section N="Geometry" IX="0">' + cell('NoFill', noFill ? 1 : 0) + cell('NoLine', noLine ? 1 : 0) + cell('NoShow', 0) + cell('NoSnap', 0) +
    '<Row T="RelMoveTo" IX="1">' + cell('X', 0) + cell('Y', 0) + '</Row><Row T="RelLineTo" IX="2">' + cell('X', 1) + cell('Y', 0) + '</Row>' +
    '<Row T="RelLineTo" IX="3">' + cell('X', 1) + cell('Y', 1) + '</Row><Row T="RelLineTo" IX="4">' + cell('X', 0) + cell('Y', 1) + '</Row>' +
    '<Row T="RelLineTo" IX="5">' + cell('X', 0) + cell('Y', 0) + '</Row></Section>';
  const style = (fill, line, wPt, dash) =>
    (fill ? cell('FillForegnd', '#' + fill) + cell('FillPattern', 1) : cell('FillPattern', 0)) +
    (line ? cell('LineColor', '#' + line) + cell('LinePattern', dash ? 2 : 1) + cell('LineWeight', num((wPt || 0.75) / 72), 'PT') : cell('LinePattern', 0)) +
    cell('ShdwPattern', 0);
  for (const o of ops) {
    switch (o.t) {
      case 'rect':
        if (o.w <= 0 || o.h <= 0) break;
        shape(o.x + o.w / 2, o.y + o.h / 2, o.w, o.h, style(o.fill, o.line, 0.75, o.dash), rectGeom(!o.fill, !o.line));
        break;
      case 'line': {
        // 1D-Form: Begin/End
        id++;
        const bx = o.x1, by = H - o.y1, ex = o.x2, ey = H - o.y2, len = Math.hypot(ex - bx, ey - by) || 0.001;
        const ang = Math.atan2(ey - by, ex - bx);
        out.push('<Shape ID="' + id + '" Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">' +
          cell('PinX', num((bx + ex) / 2), 'IN') + cell('PinY', num((by + ey) / 2), 'IN') + cell('Width', num(len), 'IN') + cell('Height', 0, 'IN') +
          cell('LocPinX', num(len / 2), 'IN') + cell('LocPinY', 0, 'IN') + cell('Angle', num(ang), 'RAD') +
          cell('BeginX', num(bx), 'IN') + cell('BeginY', num(by), 'IN') + cell('EndX', num(ex), 'IN') + cell('EndY', num(ey), 'IN') +
          cell('ObjType', 2) + style('', o.col, o.wPt, o.dash) +
          '<Section N="Geometry" IX="0">' + cell('NoFill', 1) + cell('NoLine', 0) + cell('NoShow', 0) + cell('NoSnap', 0) +
          '<Row T="MoveTo" IX="1">' + cell('X', 0) + cell('Y', 0) + '</Row><Row T="LineTo" IX="2">' + cell('X', num(len)) + cell('Y', 0) + '</Row></Section></Shape>');
        break; }
      case 'text': {
        let cx = o.x + o.w / 2, cy = o.y + o.h / 2, w = o.w, h = o.h, extra = '';
        if (o.rotate) { w = o.h; h = o.w; extra = cell('Angle', num(Math.PI / 2), 'DEG'); }
        else if (o.align === 0) { const w2 = w * 1.35 + 0.1; cx += (w2 - w) / 2; w = w2; }   // linksbündig: Platz nach rechts, damit Visio nicht umbricht
        const sec = '<Section N="Character"><Row IX="0">' + cell('Font', 'Arial') + cell('Color', '#' + o.col) + cell('Size', num(o.pt / 72), 'PT') + cell('Style', o.bold ? 1 : 0) + '</Row></Section>' +
          '<Section N="Paragraph"><Row IX="0">' + cell('HorzAlign', o.rotate ? 1 : o.align) + '</Row></Section>';
        const cells = cell('FillPattern', 0) + cell('LinePattern', 0) + cell('ShdwPattern', 0) + extra +
          cell('VerticalAlign', 1) + cell('LeftMargin', num(1 / 72), 'PT') + cell('RightMargin', num(1 / 72), 'PT') + cell('TopMargin', 0, 'PT') + cell('BottomMargin', 0, 'PT') +
          (o.tip ? cell('Comment', xe(o.tip)) : '');
        shape(cx, cy, w, h, cells, rectGeom(true, true), o.txt, sec);
        break; }
      case 'sym': {
        const s = o.s; let geom;
        const g0 = '<Section N="Geometry" IX="0">' + cell('NoFill', 0) + cell('NoLine', 0) + cell('NoShow', 0) + cell('NoSnap', 0);
        if (o.shape === 'CIR') geom = g0 + '<Row T="Ellipse" IX="1">' + cell('X', num(s / 2)) + cell('Y', num(s / 2)) + cell('A', num(s)) + cell('B', num(s / 2)) + cell('C', num(s / 2)) + cell('D', num(s)) + '</Row></Section>';
        else {
          let pts;
          if (o.shape === 'DIA') pts = [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5], [0.5, 0]];
          else if (o.shape === 'RECT') pts = [[0.1, 0.1], [0.9, 0.1], [0.9, 0.9], [0.1, 0.9], [0.1, 0.1]];
          else pts = [[0, 0], [1, 0], [0.5, 1], [0, 0]];          // Dreieck, Spitze oben (Visio-y nach oben)
          geom = g0 + pts.map((p, i) => '<Row T="' + (i ? 'LineTo' : 'MoveTo') + '" IX="' + (i + 1) + '">' + cell('X', num(p[0] * s)) + cell('Y', num(p[1] * s)) + '</Row>').join('') + '</Section>';
        }
        shape(o.xc, o.yc, s, s, cell('FillForegnd', '#' + o.col) + cell('FillPattern', 1) + cell('LinePattern', 1) + cell('LineColor', '#FFFFFF') + cell('LineWeight', num(0.75 / 72), 'PT') + cell('ShdwPattern', 0) + (o.tip ? cell('Comment', xe(o.tip)) : ''), geom);
        break; }
    }
  }
  return out.join('');
}

POAP.exportVSDX = async function (E, M) {
  if (!window.JSZip) throw new Error('JSZip fehlt (lib/pptxgen.bundle.js nicht geladen).');
  // A3 quer, Seiten wie in PowerPoint (je "Zeilen je Seite" Bänder, Titel/Zeitachse auf jeder Seite)
  const W = A3W, H = A3H;
  const fit = POAP.fitPages(E, M, W, H), NP = fit.pages.length;
  const zip = new window.JSZip();
  const x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  zip.file('[Content_Types].xml', x + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/>' +
    '<Override PartName="/visio/pages/pages.xml" ContentType="application/vnd.ms-visio.pages+xml"/>' +
    fit.pages.map((p, i) => '<Override PartName="/visio/pages/page' + (i + 1) + '.xml" ContentType="application/vnd.ms-visio.page+xml"/>').join('') +
    '<Override PartName="/visio/windows.xml" ContentType="application/vnd.ms-visio.windows+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>');
  zip.file('_rels/.rels', x + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/document" Target="visio/document.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>');
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  zip.file('docProps/core.xml', x + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title>' + xe(M.title) + '</dc:title><dc:creator>Plan-on-a-Page (Browser)</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>');
  zip.file('docProps/app.xml', x + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Visio</Application></Properties>');
  // Dokument mit Standard-Formatvorlage 0 ("Kein Stil")
  const st0 = '<StyleSheet ID="0" NameU="No Style" Name="Kein Stil" IsCustomNameU="1" IsCustomName="1">' +
    cell('EnableLineProps', 1) + cell('EnableFillProps', 1) + cell('EnableTextProps', 1) + cell('HideForApply', 0) +
    cell('LineWeight', num(0.75 / 72), 'PT') + cell('LineColor', '#000000') + cell('LinePattern', 1) + cell('FillForegnd', '#FFFFFF') + cell('FillBkgnd', '#FFFFFF') + cell('FillPattern', 1) +
    cell('ShdwPattern', 0) + cell('LeftMargin', 0) + cell('RightMargin', 0) + cell('TopMargin', 0) + cell('BottomMargin', 0) + cell('VerticalAlign', 1) + cell('TextBkgnd', 0) +
    '<Section N="Character"><Row IX="0">' + cell('Font', 'Arial') + cell('Color', '#000000') + cell('Style', 0) + cell('Size', num(8 / 72), 'PT') + '</Row></Section>' +
    '<Section N="Paragraph"><Row IX="0">' + cell('HorzAlign', 1) + '</Row></Section></StyleSheet>';
  zip.file('visio/document.xml', x + '<VisioDocument xmlns="' + NS + '" xmlns:r="' + RNS + '" xml:space="preserve">' +
    '<DocumentSettings TopPage="0" DefaultTextStyle="0" DefaultLineStyle="0" DefaultFillStyle="0" DefaultGuideStyle="0"><GlueSettings>9</GlueSettings><SnapSettings>295</SnapSettings>' +
    '<SnapExtensions>34</SnapExtensions><SnapAngles/><DynamicGridEnabled>0</DynamicGridEnabled><ProtectStyles>0</ProtectStyles><ProtectShapes>0</ProtectShapes><ProtectMasters>0</ProtectMasters><ProtectBkgnds>0</ProtectBkgnds></DocumentSettings>' +
    '<Colors><ColorEntry IX="0" RGB="#000000"/><ColorEntry IX="1" RGB="#FFFFFF"/></Colors><FaceNames><FaceName NameU="Arial" UnicodeRanges="-536859905 -1073711037 9 0" CharSets="1073742335 -65536" Panose="2 11 6 4 2 2 2 2 2 4" Flags="325"/></FaceNames>' +
    '<StyleSheets>' + st0 + '</StyleSheets></VisioDocument>');
  zip.file('visio/_rels/document.xml.rels', x + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/pages" Target="pages/pages.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.microsoft.com/visio/2010/relationships/windows" Target="windows.xml"/></Relationships>');
  zip.file('visio/windows.xml', x + '<Windows ClientWidth="1600" ClientHeight="900" xmlns="' + NS + '" xmlns:r="' + RNS + '" xml:space="preserve">' +
    '<Window ID="0" WindowType="Drawing" WindowState="1073741824" ViewScale="-1" ViewCenterX="' + num(W / 2) + '" ViewCenterY="' + num(H / 2) + '" Page="0"><ShowRulers>1</ShowRulers><ShowGrid>0</ShowGrid><ShowPageBreaks>0</ShowPageBreaks><ShowGuides>1</ShowGuides><ShowConnectionPoints>0</ShowConnectionPoints><GlueSettings>9</GlueSettings><SnapSettings>295</SnapSettings><SnapExtensions>34</SnapExtensions><SnapAngles/><DynamicGridEnabled>0</DynamicGridEnabled><TabSplitterPos>0.5</TabSplitterPos></Window></Windows>');
  const pageSheet = '<PageSheet LineStyle="0" FillStyle="0" TextStyle="0">' + cell('PageWidth', num(W), 'IN') + cell('PageHeight', num(H), 'IN') +
    cell('ShdwOffsetX', 0.125) + cell('ShdwOffsetY', -0.125) + cell('PageScale', 1, 'IN') + cell('DrawingScale', 1, 'IN') + cell('DrawingSizeType', 0) + cell('DrawingScaleType', 0) +
    cell('InhibitSnap', 0) + cell('UIVisibility', 0) + cell('ShdwType', 0) + cell('ShdwObliqueAngle', 0) + cell('ShdwScaleFactor', 1) + cell('DrawingResizeType', 1) +
    cell('PageShapeSplit', 1) + cell('PrintPageOrientation', 2) + cell('PaperKind', 8) + cell('CenterX', 1) + cell('CenterY', 1) + cell('OnPage', 1) +
    cell('PagesX', 1) + cell('PagesY', 1) + cell('ScaleX', 1) + cell('ScaleY', 1) + '</PageSheet>';
  const pname = (i) => (NP > 1 ? POAP.t('Seite {0} von {1}', i + 1, NP) : 'Plan-on-a-Page');
  zip.file('visio/pages/pages.xml', x + '<Pages xmlns="' + NS + '" xmlns:r="' + RNS + '" xml:space="preserve">' +
    fit.pages.map((p, i) => '<Page ID="' + i + '" NameU="' + xe(pname(i)) + '" Name="' + xe(pname(i)) + '" ViewScale="-1" ViewCenterX="' + num(W / 2) + '" ViewCenterY="' + num(H / 2) + '">' +
      pageSheet + '<Rel r:id="rId' + (i + 1) + '"/></Page>').join('') + '</Pages>');
  zip.file('visio/pages/_rels/pages.xml.rels', x + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    fit.pages.map((p, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.microsoft.com/visio/2010/relationships/page" Target="page' + (i + 1) + '.xml"/>').join('') + '</Relationships>');
  fit.pages.forEach((p, i) => zip.file('visio/pages/page' + (i + 1) + '.xml', x + '<PageContents xmlns="' + NS + '" xmlns:r="' + RNS + '" xml:space="preserve"><Shapes>' +
    vsdxShapes(POAP.scaleOps(p.ops, fit.sc, fit.ox, fit.oy), H) + '</Shapes></PageContents>'));
  const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.ms-visio.drawing' });
  const name = 'PlanOnAPage_' + POAP.safeName(M.proj) + '_' + stamp() + '.vsdx';
  POAP.download(blob, name);
  return name;
};
})();
