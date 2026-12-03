/*
 * Небольшой генератор .xlsx без зависимостей (кроме JSZip для упаковки).
 * Поддерживает: числа, строки, даты, формулы с готовыми значениями, стили по имени,
 * объединение ячеек, ширину столбцов, высоту строк, альбомную печать «в ширину листа».
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else { root.WA = root.WA || {}; root.WA.xlsx = api; }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

  // Порядок здесь = индекс в cellXfs
  const STYLE_NAMES = [
    'default', 'title', 'header', 'date', 'int', 'dec', 'text',
    'totalLabel', 'totalInt', 'totalDec', 'note', 'bold',
    'grandLabel', 'grandInt', 'grandDec', 'textCenter', 'subtitle', 'warn',
  ];
  const STYLE = Object.fromEntries(STYLE_NAMES.map((n, i) => [n, i]));

  function esc(s) {
    return String(s)
      // eslint-disable-next-line no-control-regex
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function colName(c) {
    let s = '';
    while (c > 0) {
      const m = (c - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      c = Math.floor((c - 1) / 26);
    }
    return s;
  }
  const ref = (r, c) => colName(c) + r;

  function dateSerial(iso) {
    const [y, m, d] = iso.split('-').map(Number);
    return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;
  }

  function sanitizeSheetName(name, used) {
    let base = String(name || 'Лист').replace(/[\[\]:*?/\\]/g, ' ').replace(/^'+|'+$/g, '').trim() || 'Лист';
    base = base.slice(0, 31);
    let n = base;
    let i = 2;
    while (used.has(n.toLowerCase())) {
      const suffix = ' (' + i++ + ')';
      n = base.slice(0, 31 - suffix.length) + suffix;
    }
    used.add(n.toLowerCase());
    return n;
  }

  class Sheet {
    constructor(name) {
      this.name = name;
      this.rows = new Map(); // r -> Map(c -> cell)
      this.heights = new Map();
      this.widths = [];
      this.merges = [];
      this.landscape = false;
    }
    /**
     * value: число | строка | {date:'YYYY-MM-DD'} | null
     * opts.formula — формула без «=»; value тогда — заранее посчитанный результат.
     */
    set(r, c, value, style, formula) {
      if (!this.rows.has(r)) this.rows.set(r, new Map());
      this.rows.get(r).set(c, { value, style: STYLE[style || 'default'] || 0, formula });
      return this;
    }
    merge(r1, c1, r2, c2) { this.merges.push(ref(r1, c1) + ':' + ref(r2, c2)); return this; }
    height(r, h) { this.heights.set(r, h); return this; }
    cols(widths) { this.widths = widths; return this; }
  }

  function cellXml(r, c, cell) {
    const a = ref(r, c);
    const s = cell.style ? ' s="' + cell.style + '"' : '';
    let v = cell.value;
    if (v && typeof v === 'object' && v.date) v = dateSerial(v.date);
    if (cell.formula) {
      const f = '<f>' + esc(cell.formula) + '</f>';
      if (typeof v === 'number' && Number.isFinite(v)) return '<c r="' + a + '"' + s + '>' + f + '<v>' + v + '</v></c>';
      if (typeof v === 'string') return '<c r="' + a + '"' + s + ' t="str">' + f + '<v>' + esc(v) + '</v></c>';
      return '<c r="' + a + '"' + s + '>' + f + '</c>';
    }
    if (typeof v === 'number' && Number.isFinite(v)) return '<c r="' + a + '"' + s + '><v>' + v + '</v></c>';
    if (typeof v === 'string' && v !== '') {
      return '<c r="' + a + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + esc(v) + '</t></is></c>';
    }
    return '<c r="' + a + '"' + s + '/>';
  }

  function sheetXml(sheet, index) {
    const rowNums = [...sheet.rows.keys()].sort((a, b) => a - b);
    let maxC = 1;
    for (const r of rowNums) for (const c of sheet.rows.get(r).keys()) maxC = Math.max(maxC, c);
    const maxR = rowNums.length ? rowNums[rowNums.length - 1] : 1;

    let x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    x += '<worksheet xmlns="' + MAIN_NS + '" xmlns:r="' + REL_NS + '">';
    x += '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>';
    x += '<dimension ref="A1:' + ref(maxR, maxC) + '"/>';
    x += '<sheetViews><sheetView workbookViewId="0"' + (index === 0 ? ' tabSelected="1"' : '') + '/></sheetViews>';
    x += '<sheetFormatPr defaultRowHeight="15"/>';
    if (sheet.widths.length) {
      x += '<cols>';
      sheet.widths.forEach((w, i) => {
        x += '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>';
      });
      x += '</cols>';
    }
    x += '<sheetData>';
    for (const r of rowNums) {
      const h = sheet.heights.get(r);
      x += '<row r="' + r + '"' + (h ? ' ht="' + h + '" customHeight="1"' : '') + '>';
      const cells = sheet.rows.get(r);
      for (const c of [...cells.keys()].sort((a, b) => a - b)) x += cellXml(r, c, cells.get(c));
      x += '</row>';
    }
    x += '</sheetData>';
    if (sheet.merges.length) {
      x += '<mergeCells count="' + sheet.merges.length + '">';
      for (const m of sheet.merges) x += '<mergeCell ref="' + m + '"/>';
      x += '</mergeCells>';
    }
    x += '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>';
    x += '<pageSetup paperSize="9" orientation="' + (sheet.landscape ? 'landscape' : 'portrait') + '" fitToWidth="1" fitToHeight="0"/>';
    x += '</worksheet>';
    return x;
  }

  function stylesXml() {
    const border = '<border><left style="thin"><color rgb="FF8C8C8C"/></left><right style="thin"><color rgb="FF8C8C8C"/></right>' +
      '<top style="thin"><color rgb="FF8C8C8C"/></top><bottom style="thin"><color rgb="FF8C8C8C"/></bottom><diagonal/></border>';
    const xf = (numFmtId, fontId, fillId, borderId, align) =>
      '<xf numFmtId="' + numFmtId + '" fontId="' + fontId + '" fillId="' + fillId + '" borderId="' + borderId + '" xfId="0"' +
      (numFmtId ? ' applyNumberFormat="1"' : '') + (fontId ? ' applyFont="1"' : '') +
      (fillId ? ' applyFill="1"' : '') + (borderId ? ' applyBorder="1"' : '') +
      (align ? ' applyAlignment="1"><alignment ' + align + '/></xf>' : '/>');
    const center = 'horizontal="center" vertical="center"';
    const xfs = {
      default: xf(0, 0, 0, 0),
      title: xf(0, 2, 0, 0),
      header: xf(0, 1, 2, 1, center + ' wrapText="1"'),
      date: xf(164, 0, 0, 1, 'horizontal="center"'),
      int: xf(3, 0, 0, 1),
      dec: xf(4, 0, 0, 1),
      text: xf(0, 0, 0, 1, 'vertical="center" wrapText="1"'),
      totalLabel: xf(0, 1, 3, 1),
      totalInt: xf(3, 1, 3, 1),
      totalDec: xf(4, 1, 3, 1),
      note: xf(0, 3, 0, 0, 'vertical="top" wrapText="1"'),
      bold: xf(0, 1, 0, 0),
      grandLabel: xf(0, 4, 4, 1),
      grandInt: xf(3, 4, 4, 1),
      grandDec: xf(4, 4, 4, 1),
      textCenter: xf(0, 0, 0, 1, 'horizontal="center"'),
      subtitle: xf(0, 4, 0, 0),
      warn: xf(0, 5, 0, 0, 'wrapText="1"'),
    };
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<styleSheet xmlns="' + MAIN_NS + '">' +
      '<numFmts count="1"><numFmt numFmtId="164" formatCode="dd\\.mm\\.yyyy"/></numFmts>' +
      '<fonts count="6">' +
      '<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="14"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><i/><sz val="10"/><color rgb="FF595959"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="12"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="11"/><color rgb="FFC00000"/><name val="Calibri"/><family val="2"/></font>' +
      '</fonts>' +
      '<fills count="5">' +
      '<fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFDDE5F0"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFE2EFDA"/><bgColor indexed="64"/></patternFill></fill>' +
      '</fills>' +
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' + border + '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + STYLE_NAMES.length + '">' + STYLE_NAMES.map(n => xfs[n]).join('') + '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>';
  }

  /** Возвращает {путь: содержимое} для всех частей книги. */
  function buildFiles(sheets, meta) {
    meta = meta || {};
    const used = new Set();
    sheets.forEach(s => { s.name = sanitizeSheetName(s.name, used); });
    const files = {};
    files['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      sheets.map((s, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
      '</Types>';
    files['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="' + PKG_REL_NS + '">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
      '</Relationships>';
    const created = (meta.created || new Date()).toISOString().replace(/\.\d+Z$/, 'Z');
    files['docProps/core.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(meta.title || 'Отчёт') + '</dc:title><dc:creator>Учёт склада</dc:creator>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + created + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + created + '</dcterms:modified>' +
      '</cp:coreProperties>';
    files['docProps/app.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>';
    files['xl/workbook.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<workbook xmlns="' + MAIN_NS + '" xmlns:r="' + REL_NS + '">' +
      '<bookViews><workbookView activeTab="0"/></bookViews><sheets>' +
      sheets.map((s, i) => '<sheet name="' + esc(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') +
      '</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>';
    files['xl/_rels/workbook.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="' + PKG_REL_NS + '">' +
      sheets.map((s, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') +
      '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';
    files['xl/styles.xml'] = stylesXml();
    sheets.forEach((s, i) => { files['xl/worksheets/sheet' + (i + 1) + '.xml'] = sheetXml(s, i); });
    return files;
  }

  /** Упаковывает книгу через JSZip. type: 'blob' (браузер) или 'nodebuffer' (Node). */
  function pack(JSZip, sheets, meta, type) {
    const zip = new JSZip();
    const files = buildFiles(sheets, meta);
    // [Content_Types].xml должен идти первым
    zip.file('[Content_Types].xml', files['[Content_Types].xml']);
    for (const [p, content] of Object.entries(files)) if (p !== '[Content_Types].xml') zip.file(p, content);
    return zip.generateAsync({
      type: type || 'blob',
      compression: 'DEFLATE',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  }

  return { Sheet, buildFiles, pack, colName, ref, dateSerial, sanitizeSheetName, STYLE };
});
