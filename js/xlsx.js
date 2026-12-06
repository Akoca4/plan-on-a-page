/* =============================================================================
   Plan-on-a-Page (Browser) – kleiner XLSX-Schreiber (ohne Internet, nutzt JSZip)
   Unterstützt: Werte, Datumswerte, Schrift, Füllung, Rahmen, Ausrichtung/Drehung,
   verbundene Zellen, Spaltenbreiten, Zeilenhöhen, Notizen (Kommentare), fixierte
   Bereiche, Seite einrichten (A3 quer, 1 Seite breit), Drucktitel, Tabellen (Bänder, Meilensteine).
   ============================================================================= */
'use strict';
(function () {
const POAP = window.POAP;
const xe = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
const colName = (c) => { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
const ref = (r, c) => colName(c) + r;
POAP.colName = colName;

class Sheet {
  constructor(wb, name, idx) {
    this.wb = wb; this.name = name.substr(0, 31); this.idx = idx;
    this.cells = new Map(); this.merges = []; this.cols = new Map(); this.rows = new Map();
    this.comments = []; this.tables = []; this.freezeAt = null; this.setup = null; this.titles = null; this.area = null;
    this.maxR = 0; this.maxC = 0; this.zoom = 100; this.grid = true; this.breaks = []; this.footer = '';
  }
  _c(r, c) {
    const k = r * 20000 + c; let x = this.cells.get(k);
    if (!x) { x = { r, c, v: null, s: {} }; this.cells.set(k, x); if (r > this.maxR) this.maxR = r; if (c > this.maxC) this.maxC = c; }
    return x;
  }
  set(r, c, v, style) { const x = this._c(r, c); x.v = v; if (style) this.style(r, c, style); return this; }
  get(r, c) { const x = this.cells.get(r * 20000 + c); return x ? x.v : null; }
  style(r, c, st) {
    const x = this._c(r, c), s = x.s;
    if (st.font) s.font = Object.assign({}, s.font, st.font);
    if (st.fill !== undefined) s.fill = st.fill;
    if (st.align) s.align = Object.assign({}, s.align, st.align);
    if (st.numFmt) s.numFmt = st.numFmt;
    if (st.border) s.border = Object.assign({}, s.border, st.border);
    return this;
  }
  styleRange(r1, c1, r2, c2, st) { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) this.style(r, c, st); return this; }
  box(r1, c1, r2, c2, b) {          // nur Außenkanten
    for (let c = c1; c <= c2; c++) { this.style(r1, c, { border: { t: b } }); this.style(r2, c, { border: { b: b } }); }
    for (let r = r1; r <= r2; r++) { this.style(r, c1, { border: { l: b } }); this.style(r, c2, { border: { r: b } }); }
  }
  merge(r1, c1, r2, c2) { if (r2 > r1 || c2 > c1) this.merges.push([r1, c1, r2, c2]); this._c(r1, c1); return this; }
  col(c, w, hidden) { this.cols.set(c, { w, hidden }); if (c > this.maxC) this.maxC = c; return this; }
  row(r, h) { this.rows.set(r, h); return this; }
  comment(r, c, text) {
    const old = this.comments.find(x => x.r === r && x.c === c);
    if (old) old.t += '\n\n' + text; else this.comments.push({ r, c, t: text });
  }
  freeze(r, c) { this.freezeAt = [r, c]; }
  pageSetup(o) { this.setup = o; }
  printTitles(r1, r2) { this.titles = [r1, r2]; }
  printArea(r1, c1, r2, c2) { this.area = [r1, c1, r2, c2]; }
  pageBreakAfter(r) { this.breaks.push(r); }
  appendFrom(src, off) {           // Blatt src mit Zeilenversatz off übernehmen (Werte, Formate, Verbünde, Höhen, Notizen)
    for (const x of src.cells.values()) { const y = this._c(x.r + off, x.c); y.v = x.v; y.s = JSON.parse(JSON.stringify(x.s)); }
    src.merges.forEach(m => this.merges.push([m[0] + off, m[1], m[2] + off, m[3]]));
    for (const [r, h] of src.rows) this.rows.set(r + off, h);
    for (const [c, w] of src.cols) this.cols.set(c, w);
    src.comments.forEach(m => this.comments.push({ r: m.r + off, c: m.c, t: m.t }));
    if (src.maxC > this.maxC) this.maxC = src.maxC;
  }
  addTable(name, r1, c1, r2, c2, headers) { this.tables.push({ name, r1, c1, r2, c2, headers }); }

  xml(styleOf, sst) {
    const o = [];
    o.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">');
    if (this.setup && !this.setup.scale) o.push('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
    o.push('<dimension ref="A1:' + ref(Math.max(1, this.maxR), Math.max(1, this.maxC)) + '"/>');
    o.push('<sheetViews><sheetView workbookViewId="0"' + (this.idx === 0 ? ' tabSelected="1"' : '') + (this.zoom !== 100 ? ' zoomScale="' + this.zoom + '" zoomScaleNormal="' + this.zoom + '"' : '') + (this.grid ? '' : ' showGridLines="0"') + '>');
    if (this.freezeAt) {
      const [r, c] = this.freezeAt;
      const xs = c - 1, ys = r - 1;
      o.push('<pane' + (xs > 0 ? ' xSplit="' + xs + '"' : '') + (ys > 0 ? ' ySplit="' + ys + '"' : '') + ' topLeftCell="' + ref(r, c) + '" activePane="' + (xs > 0 && ys > 0 ? 'bottomRight' : ys > 0 ? 'bottomLeft' : 'topRight') + '" state="frozen"/>');
    }
    o.push('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="12"/>');
    if (this.cols.size) {
      o.push('<cols>');
      [...this.cols.keys()].sort((a, b) => a - b).forEach(c => { const x = this.cols.get(c); o.push('<col min="' + c + '" max="' + c + '" width="' + x.w + '" customWidth="1"' + (x.hidden ? ' hidden="1"' : '') + '/>'); });
      o.push('</cols>');
    }
    o.push('<sheetData>');
    const byRow = new Map();
    for (const x of this.cells.values()) { if (!byRow.has(x.r)) byRow.set(x.r, []); byRow.get(x.r).push(x); }
    const rowNums = new Set([...byRow.keys(), ...this.rows.keys()]);
    [...rowNums].sort((a, b) => a - b).forEach(r => {
      const h = this.rows.get(r);
      o.push('<row r="' + r + '"' + (h ? ' ht="' + h + '" customHeight="1"' : '') + '>');
      (byRow.get(r) || []).sort((a, b) => a.c - b.c).forEach(x => {
        const s = styleOf(x.s), a = ' r="' + ref(x.r, x.c) + '"' + (s ? ' s="' + s + '"' : '');
        if (x.v === null || x.v === undefined || x.v === '') o.push('<c' + a + '/>');
        else if (typeof x.v === 'number') o.push('<c' + a + '><v>' + x.v + '</v></c>');
        else if (typeof x.v === 'boolean') o.push('<c' + a + ' t="b"><v>' + (x.v ? 1 : 0) + '</v></c>');
        else o.push('<c' + a + ' t="s"><v>' + sst(String(x.v)) + '</v></c>');
      });
      o.push('</row>');
    });
    o.push('</sheetData>');
    if (this.merges.length) { o.push('<mergeCells count="' + this.merges.length + '">'); this.merges.forEach(m => o.push('<mergeCell ref="' + ref(m[0], m[1]) + ':' + ref(m[2], m[3]) + '"/>')); o.push('</mergeCells>'); }
    if (this.setup && this.setup.center) o.push('<printOptions horizontalCentered="1"/>');
    o.push('<pageMargins left="0.39" right="0.39" top="0.39" bottom="0.39" header="0.2" footer="0.2"/>');
    if (this.setup) o.push('<pageSetup paperSize="' + (this.setup.paper || 8) + '"' + (this.setup.scale ? ' scale="' + this.setup.scale + '"' : '') +
      ' orientation="' + (this.setup.landscape ? 'landscape' : 'portrait') + '"' + (this.setup.scale ? '' : ' fitToWidth="' + (this.setup.fitW || 1) + '" fitToHeight="' + (this.setup.fitH || 0) + '"') + '/>');
    if (this.footer) o.push('<headerFooter><oddFooter>' + xe(this.footer) + '</oddFooter></headerFooter>');
    if (this.breaks.length) { o.push('<rowBreaks count="' + this.breaks.length + '" manualBreakCount="' + this.breaks.length + '">'); this.breaks.forEach(r => o.push('<brk id="' + r + '" max="16383" man="1"/>')); o.push('</rowBreaks>'); }
    let rid = 1;
    if (this.comments.length) { o.push('<legacyDrawing r:id="rId' + (rid + 1) + '"/>'); }
    if (this.tables.length) { o.push('<tableParts count="' + this.tables.length + '">'); this.tables.forEach((t, i) => o.push('<tablePart r:id="rIdT' + (i + 1) + '"/>')); o.push('</tableParts>'); }
    o.push('</worksheet>');
    return o.join('');
  }
}

class Workbook {
  constructor() { this.sheets = []; this.tableCount = 0; }
  addSheet(name) { const s = new Sheet(this, name, this.sheets.length); this.sheets.push(s); return s; }

  async toBlob() {
    if (!window.JSZip) throw new Error('JSZip fehlt (lib/pptxgen.bundle.js nicht geladen).');
    const zip = new window.JSZip();
    // Formate
    const fonts = ['<font><sz val="8"/><name val="Arial"/><family val="2"/></font>'], fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'], numFmts = [], xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
    const fIdx = new Map([[fonts[0], 0]]), flIdx = new Map(), bIdx = new Map([[borders[0], 0]]), nIdx = new Map(), xIdx = new Map();
    const get = (arr, map, k) => { if (map.has(k)) return map.get(k); arr.push(k); map.set(k, arr.length - 1); return arr.length - 1; };
    const styleOf = (s) => {
      if (!s || (!s.font && !s.fill && !s.align && !s.numFmt && !s.border)) return 0;
      let fontId = 0, fillId = 0, borderId = 0, numFmtId = 0;
      if (s.font) {
        const f = s.font;
        fontId = get(fonts, fIdx, '<font>' + (f.b ? '<b/>' : '') + (f.i ? '<i/>' : '') + (f.u ? '<u/>' : '') + '<sz val="' + (f.sz || 8) + '"/>' +
          (f.color ? '<color rgb="FF' + f.color + '"/>' : '') + '<name val="' + (f.name || 'Arial') + '"/><family val="2"/></font>');
      }
      if (s.fill) fillId = get(fills, flIdx, '<fill><patternFill patternType="solid"><fgColor rgb="FF' + s.fill + '"/><bgColor indexed="64"/></patternFill></fill>') + 0;
      if (s.border) {
        const b = s.border, e = (n, x) => (x ? '<' + n + ' style="' + (x.style || 'thin') + '"><color rgb="FF' + (x.color || '000000') + '"/></' + n + '>' : '<' + n + '/>');
        borderId = get(borders, bIdx, '<border>' + e('left', b.l) + e('right', b.r) + e('top', b.t) + e('bottom', b.b) + '<diagonal/></border>');
      }
      if (s.numFmt) {
        if (s.numFmt === '@') numFmtId = 49;
        else { if (!nIdx.has(s.numFmt)) { nIdx.set(s.numFmt, 164 + nIdx.size); numFmts.push('<numFmt numFmtId="' + nIdx.get(s.numFmt) + '" formatCode="' + xe(s.numFmt) + '"/>'); } numFmtId = nIdx.get(s.numFmt); }
      }
      let al = '';
      if (s.align) {
        const a = s.align;
        al = '<alignment' + (a.h ? ' horizontal="' + a.h + '"' : '') + (a.v ? ' vertical="' + a.v + '"' : '') + (a.rot ? ' textRotation="' + a.rot + '"' : '') +
          (a.wrap ? ' wrapText="1"' : '') + (a.indent ? ' indent="' + a.indent + '"' : '') + '/>';
      }
      const k = '<xf numFmtId="' + numFmtId + '" fontId="' + fontId + '" fillId="' + fillId + '" borderId="' + borderId + '" xfId="0"' +
        (numFmtId ? ' applyNumberFormat="1"' : '') + (fontId ? ' applyFont="1"' : '') + (fillId ? ' applyFill="1"' : '') + (borderId ? ' applyBorder="1"' : '') +
        (al ? ' applyAlignment="1">' + al + '</xf>' : '/>');
      return get(xfs, xIdx, k);
    };
    // Texte
    const strs = [], sIdx = new Map();
    const sst = (t) => { if (sIdx.has(t)) return sIdx.get(t); strs.push(t); sIdx.set(t, strs.length - 1); return strs.length - 1; };
    const ct = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>', '<Default Extension="xml" ContentType="application/xml"/>',
      '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'];
    let wbRels = '', sheetsXml = '', defNames = '', tableNo = 0, commentNo = 0;
    this.sheets.forEach((sh, i) => {
      const n = i + 1;
      zip.file('xl/worksheets/sheet' + n + '.xml', sh.xml(styleOf, sst));
      ct.push('<Override PartName="/xl/worksheets/sheet' + n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
      wbRels += '<Relationship Id="rId' + n + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + n + '.xml"/>';
      sheetsXml += '<sheet name="' + xe(sh.name) + '" sheetId="' + n + '" r:id="rId' + n + '"/>';
      const qn = "'" + sh.name.replace(/'/g, "''") + "'";
      if (sh.titles) defNames += '<definedName name="_xlnm.Print_Titles" localSheetId="' + i + '">' + xe(qn) + '!$' + sh.titles[0] + ':$' + sh.titles[1] + '</definedName>';
      if (sh.area) defNames += '<definedName name="_xlnm.Print_Area" localSheetId="' + i + '">' + xe(qn) + '!$' + colName(sh.area[1]) + '$' + sh.area[0] + ':$' + colName(sh.area[3]) + '$' + sh.area[2] + '</definedName>';
      let rels = '';
      if (sh.comments.length) {
        commentNo++;
        rels += '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments' + commentNo + '.xml"/>' +
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing' + commentNo + '.vml"/>';
        let cx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Plan-on-a-Page</author></authors><commentList>';
        let vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
          '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="' + commentNo + '"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">' +
          '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';
        sh.comments.forEach((m, j) => {
          cx += '<comment ref="' + ref(m.r, m.c) + '" authorId="0"><text><r><rPr><sz val="8"/><rFont val="Arial"/></rPr><t xml:space="preserve">' + xe(m.t) + '</t></r></text></comment>';
          vml += '<v:shape id="_x0000_s' + (commentNo * 1024 + j + 1) + '" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:2pt;width:220pt;height:70pt;z-index:' + (j + 1) + ';visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">' +
            '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
            '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>' + (m.r - 1) + '</x:Row><x:Column>' + (m.c - 1) + '</x:Column></x:ClientData></v:shape>';
        });
        zip.file('xl/comments' + commentNo + '.xml', cx + '</commentList></comments>');
        zip.file('xl/drawings/vmlDrawing' + commentNo + '.vml', vml + '</xml>');
        ct.push('<Override PartName="/xl/comments' + commentNo + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>');
      }
      sh.tables.forEach((t, j) => {
        tableNo++;
        rels += '<Relationship Id="rIdT' + (j + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table' + tableNo + '.xml"/>';
        const rr = ref(t.r1, t.c1) + ':' + ref(t.r2, t.c2);
        let tx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="' + tableNo + '" name="' + xe(t.name) + '" displayName="' + xe(t.name) + '" ref="' + rr + '" totalsRowShown="0">' +
          '<autoFilter ref="' + rr + '"/><tableColumns count="' + t.headers.length + '">';
        t.headers.forEach((h, k) => (tx += '<tableColumn id="' + (k + 1) + '" name="' + xe(h) + '"/>'));
        tx += '</tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>';
        zip.file('xl/tables/table' + tableNo + '.xml', tx);
        ct.push('<Override PartName="/xl/tables/table' + tableNo + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>');
      });
      if (rels) zip.file('xl/worksheets/_rels/sheet' + n + '.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels + '</Relationships>');
    });
    const ns = this.sheets.length;
    wbRels += '<Relationship Id="rId' + (ns + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId' + (ns + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>';
    zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000"/></bookViews><sheets>' + sheetsXml + '</sheets>' + (defNames ? '<definedNames>' + defNames + '</definedNames>' : '') + '<calcPr calcId="191029"/></workbook>');
    zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + wbRels + '</Relationships>');
    zip.file('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      (numFmts.length ? '<numFmts count="' + numFmts.length + '">' + numFmts.join('') + '</numFmts>' : '') +
      '<fonts count="' + fonts.length + '">' + fonts.join('') + '</fonts><fills count="' + fills.length + '">' + fills.join('') + '</fills>' +
      '<borders count="' + borders.length + '">' + borders.join('') + '</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + xfs.length + '">' + xfs.join('') + '</cellXfs><cellStyles count="1"><cellStyle name="Standard" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
    zip.file('xl/sharedStrings.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + strs.length + '" uniqueCount="' + strs.length + '">' +
      strs.map(t => '<si><t xml:space="preserve">' + xe(t) + '</t></si>').join('') + '</sst>');
    const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    zip.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>Plan-on-a-Page</dc:title><dc:creator>Plan-on-a-Page (Browser)</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>');
    zip.file('docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>');
    zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>');
    zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + ct.join('') + '</Types>');
    return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
}
POAP.Workbook = Workbook;
POAP.xlDate = (d) => Math.floor(d) + 25569;      // Tageszahl -> Excel-Seriennummer
})();
