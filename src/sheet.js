'use strict';
// Excel：.xlsx、.xls（以及內容其實是網頁或純文字的 .xls）讀成同一種結構，再畫成表格。
// 一張工作表切成數個「頁」，畫面上首尾相接，列印時各佔一張紙；其餘功能沿用 office.js 的頁面。
//
// book  = { sheets, styles, theme, date1904, base }
// sheet = { name, rows: Map(列 -> { h, hidden, s, cells: Map(欄 -> 儲存格) }), cols, merges, drawings, tables, frozen, grid, zeros, defW, defH }
// 儲存格 = { v, t: 'n' 數字 | 's' 文字 | 'b' 真假 | 'e' 錯誤, runs, s: 樣式, link, note }
const SHEET = /\.xl(s|t|sx|sm|sb|tx|tm)$/i;
const SHEET_CELLS = 250000;                // 全部工作表合計顯示的儲存格上限，避免瀏覽器停住
const EMU = 9525;                          // 1 px
const colName = c => (c > 25 ? colName(Math.floor(c / 26) - 1) : '') + String.fromCharCode(65 + c % 26);
const htmlText = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
function cellRef(ref) {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(ref ?? '');
  return m && { c: [...m[1].toUpperCase()].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0) - 1, r: m[2] - 1 };
}
function rangeRef(ref) {
  const [a, b = a] = (ref ?? '').split(':').map(cellRef);
  return a && b && { r1: a.r, c1: a.c, r2: b.r, c2: b.c };
}
const newSheet = name => ({ name, rows: new Map(), cols: [], merges: [], drawings: [], tables: [], frozen: 0, grid: true, zeros: true });
function rowOf(sheet, r) {
  if (!sheet.rows.has(r)) sheet.rows.set(r, { cells: new Map() });
  return sheet.rows.get(r);
}

async function readSheets({ lib, bytes, kind, stage, cleanup, alive, say }) {
  const book = await { xlsx: readXlsx, xls: readXls, table: readTableText }[kind]({ lib, bytes });
  if (!book.sheets.length) throw friendly('這份活頁簿沒有可顯示的工作表');
  return drawBook({ lib, book, stage, cleanup, alive, say });
}

/* ---------- 色彩與數字格式 ---------- */
const hex2 = n => Math.round(Math.min(255, Math.max(0, n))).toString(16).padStart(2, '0');
const OFFICE_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
const PALETTE = ('000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF '
  + '800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF '
  + '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 '
  + '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333').split(' ');
// 明度調整（ECMA-376 18.8.19）：負值變暗，正值變亮
function tintColor(rgb, tint) {
  if (!tint) return '#' + rgb;
  const [r, g, b] = [0, 2, 4].map(i => parseInt(rgb.slice(i, i + 2), 16) / 255);
  const max = Math.max(r, g, b), min = Math.min(r, g, b), d = max - min, l = (max + min) / 2;
  const s = d ? d / (1 - Math.abs(2 * l - 1)) : 0;
  const h = !d ? 0 : max === r ? ((g - b) / d + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  const L = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint, c = (1 - Math.abs(2 * L - 1)) * s;
  const x = c * (1 - Math.abs(h % 2 - 1)), m = L - c / 2;
  const rgb2 = [[c, x, 0], [x, c, 0], [0, c, x], [0, x, c], [x, 0, c], [c, 0, x]][Math.floor(h) % 6];
  return '#' + rgb2.map(v => hex2((v + m) * 255)).join('');
}

// 內建格式：27–36、50–58 依繁體中文版 Excel
const ROC = { date: '[$-404]e/m/d', long: '[$-404]e"年"m"月"d"日"', hm: '上午/下午hh"時"mm"分"', hms: '上午/下午hh"時"mm"分"ss"秒"' };
const BUILT_IN = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '"$"#,##0;-"$"#,##0', 6: '"$"#,##0;[Red]-"$"#,##0', 7: '"$"#,##0.00;-"$"#,##0.00', 8: '"$"#,##0.00;[Red]-"$"#,##0.00',
  9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'yyyy/m/d', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy/m/d h:mm',
  37: '#,##0;-#,##0', 38: '#,##0;[Red]-#,##0', 39: '#,##0.00;-#,##0.00', 40: '#,##0.00;[Red]-#,##0.00',
  41: '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-', 42: '_-"$"* #,##0_-;-"$"* #,##0_-;_-"$"* "-"_-;_-@_-', 43: '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-', 44: '_-"$"* #,##0.00_-;-"$"* #,##0.00_-;_-"$"* "-"??_-;_-@_-',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
  27: ROC.date, 28: ROC.long, 29: ROC.long, 30: 'm/d/yy', 31: 'yyyy"年"m"月"d"日"', 32: 'hh"時"mm"分"', 33: 'hh"時"mm"分"ss"秒"', 34: ROC.hm, 35: ROC.hms, 36: ROC.date,
  50: ROC.date, 51: ROC.long, 52: ROC.hm, 53: ROC.hms, 54: ROC.long, 55: ROC.hm, 56: ROC.hms, 57: ROC.date, 58: ROC.long,
};
const FILL = '\u0001';                     // 會計格式中「填滿欄寬」的位置
function bigCjk(n, legal) {
  if (n === 0) return '零';
  let out = '';
  for (let [i, unit] = [0, ['', '萬', '億', '兆']]; n > 0 && i < 4; i++, n = Math.floor(n / 1e4)) {
    const part = n % 1e4;
    if (part) out = (n > 1e4 && part < 1000 ? '零' : '') + (legal ? cjkNumber(part, true) : cjkNumber(part)) + unit[i] + out;
  }
  return out;
}
const formatInfo = new Map();              // 格式字串 -> 前置處理的結果
function formatValue(lib, pattern, v, date1904) {
  let f = formatInfo.get(pattern);
  if (!f) {
    const bare = pattern.replace(/"[^"]*"|\\./g, '');
    f = { text: pattern.replaceAll('上午/下午', 'AM/PM'), cjk: /上午\/下午/.test(pattern), roc: /\[\$-(404|zh-TW|1030404)[^\]]*\]/i.test(pattern) && /e/i.test(bare.replace(/\[[^\]]*\]|E[+-]|General/gi, '')),
      words: +/^\s*\[DBNum([12])\](\[[^\]]*\])*(General|0)(;.*)?$/i.exec(pattern)?.[1] };
    formatInfo.set(pattern, f);
  }
  if (f.words && Number.isInteger(v) && Math.abs(v) < 1e15) return { text: (v < 0 ? '-' : '') + bigCjk(Math.abs(v), f.words === 2) };
  let text = f.text;
  if (date1904) v += lib.isDateFormat(text) ? 1462 : 0;
  if (f.roc) {
    // 民國年：先算好年份，以文字代入
    const year = lib.dateFromSerial(v)?.[0] - 1911;
    text = text.replace(/"[^"]*"|\\.|\[[^\]]*\]|e+/gi, m => (/^e/i.test(m) ? `"${m.length > 1 ? String(year).padStart(m.length, '0') : year}"` : m));
  }
  const o = { locale: /AM\/PM/i.test(text) && !f.cjk ? 'en-US' : 'zh-TW', throws: false, nbsp: false, fillChar: FILL };
  return { text: lib.format(text, v, o), color: lib.formatColor(text, v, o) };
}

/* ---------- .xlsx ---------- */
const kids = (e, name) => (e ? [...e.children].filter(x => x.localName === name) : []);
const kid = (e, name) => { for (let x = e?.firstElementChild; x; x = x.nextElementSibling) if (x.localName === name) return x; return null; };
const all = (e, name) => [...e?.getElementsByTagNameNS('*', name) ?? []];
const on = v => v != null && v !== '0' && v !== 'false';
const relId = e => { for (const a of e?.attributes ?? []) if (a.localName === 'id' && /relationships/.test(a.namespaceURI)) return a.value; };
function joinPath(from, target) {
  if (target.startsWith('/')) return target.slice(1);
  const out = from.split('/').slice(0, -1);
  for (const p of target.split('/')) p === '..' ? out.pop() : p !== '.' && out.push(p);
  return out.join('/');
}
async function openZip(lib, bytes) {
  const zip = await lib.JSZip.loadAsync(bytes), files = new Map();
  let total = 0;
  for (const f of Object.values(zip.files)) {
    if (f.dir) continue;
    total += f._data?.uncompressedSize ?? 0;
    files.set(f.name.replace(/\\/g, '/').toLowerCase(), f);
  }
  if (total > 1e9) throw friendly('這份檔案解壓縮後太大，無法開啟');
  const text = path => files.get(path?.toLowerCase())?.async('string');
  const xml = async path => {
    const s = await text(path);
    if (s == null) return null;
    const d = new DOMParser().parseFromString(s, 'application/xml');
    if (d.getElementsByTagName('parsererror').length) throw new Error(`${path} 內容有誤`);
    return d.documentElement;
  };
  // 關聯檔：id -> { type, target, external }
  const rels = async path => {
    const out = new Map(), root = await xml(path.replace(/([^/]*)$/, '_rels/$1.rels'));
    for (const e of kids(root, 'Relationship')) {
      const external = e.getAttribute('TargetMode') === 'External', target = e.getAttribute('Target') ?? '';
      out.set(e.getAttribute('Id'), { type: e.getAttribute('Type').split('/').pop(), target: external ? target : joinPath(path, target), external });
    }
    return out;
  };
  return { text, xml, rels, data: path => files.get(path?.toLowerCase())?.async('uint8array') };
}

async function readXlsx({ lib, bytes }) {
  const zip = await openZip(lib, bytes);
  const main = [...(await zip.rels('')).values()].find(r => r.type === 'officeDocument')?.target ?? 'xl/workbook.xml';
  if (/\.bin$/i.test(main)) throw friendly('這是 .xlsb 二進位格式，請在 Excel 另存成 .xlsx');
  const [root, rels] = await Promise.all([zip.xml(main), zip.rels(main)]);
  if (root?.localName !== 'workbook') throw friendly('檔案內容不是 Excel 格式，或已損毀');
  const part = type => [...rels.values()].find(r => r.type === type)?.target;
  const [themeXml, stylesXml, stringsXml] = await Promise.all([zip.text(part('theme')), zip.xml(part('styles')), zip.xml(part('sharedStrings'))]);
  const book = { sheets: [], date1904: on(kid(root, 'workbookPr')?.getAttribute('date1904')), themeXml, theme: themeColors(themeXml), palette: PALETTE };
  const custom = kids(kid(kid(stylesXml, 'colors'), 'indexedColors'), 'rgbColor').map(e => e.getAttribute('rgb').slice(-6));
  if (custom.length) book.palette = custom;
  readStyles(book, stylesXml);
  const strings = kids(stringsXml, 'si').map(e => richText(book, e));
  for (const e of kids(kid(root, 'sheets'), 'sheet')) {
    const rel = rels.get(relId(e));
    if (!rel || /hidden/i.test(e.getAttribute('state') ?? '') || !/^(work|chart)sheet$/.test(rel.type)) continue;
    const sheet = newSheet(e.getAttribute('name'));
    await readWorksheet({ lib, zip, book, sheet, path: rel.target, strings });
    book.sheets.push(sheet);
  }
  return book;
}
function themeColors(xml) {
  if (!xml) return OFFICE_THEME;
  const scheme = all(new DOMParser().parseFromString(xml, 'application/xml'), 'clrScheme')[0];
  return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map((n, i) => {
    const c = kid(scheme, n)?.firstElementChild;
    return c?.getAttribute('lastClr') ?? (c?.localName === 'srgbClr' ? c.getAttribute('val') : null) ?? OFFICE_THEME[i];
  });
}
function xmlColor(book, e) {
  if (!e || on(e.getAttribute('auto'))) return null;
  const get = n => e.getAttribute(n), tint = Number(get('tint')) || 0;
  const rgb = get('rgb')?.slice(-6) ?? (get('theme') != null ? book.theme[+get('theme')] : get('indexed') != null ? book.palette[+get('indexed')] : null);
  return /^[\da-f]{6}$/i.test(rgb ?? '') ? tintColor(rgb, tint) : null;
}
function xmlFont(book, e) {
  const val = n => kid(e, n)?.getAttribute('val'), flag = n => { const x = kid(e, n); return !!x && (x.getAttribute('val') == null || on(x.getAttribute('val'))); };
  const u = kid(e, 'u');
  return { name: val('name') ?? val('rFont'), size: Number(val('sz')) || undefined, bold: flag('b'), italic: flag('i'), strike: flag('strike'),
    underline: u && u.getAttribute('val') !== 'none' ? (/^double/.test(u.getAttribute('val')) ? 'double' : 'single') : '', color: xmlColor(book, kid(e, 'color')), pos: val('vertAlign') };
}
function readStyles(book, root) {
  const fonts = kids(kid(root, 'fonts'), 'font').map(e => xmlFont(book, e));
  const fills = kids(kid(root, 'fills'), 'fill').map(e => {
    const p = kid(e, 'patternFill'), type = p?.getAttribute('patternType');
    if (p) return type === 'solid' ? xmlColor(book, kid(p, 'fgColor')) : type && type !== 'none' ? xmlColor(book, kid(p, 'bgColor')) ?? (type === 'gray125' ? null : '#d9d9d9') : null;
    return xmlColor(book, kid(kid(kid(e, 'gradientFill'), 'stop'), 'color'));
  });
  const borders = kids(kid(root, 'borders'), 'border').map(e => Object.fromEntries([['left', 'start'], ['right', 'end'], ['top'], ['bottom']].map(([side, alt]) => {
    const x = kid(e, side) ?? kid(e, alt), style = x?.getAttribute('style');
    return [side, style && style !== 'none' ? { style, color: xmlColor(book, kid(x, 'color')) } : null];
  })));
  const formats = new Map(kids(kid(root, 'numFmts'), 'numFmt').map(e => [+e.getAttribute('numFmtId'), e.getAttribute('formatCode')]));
  book.styles = kids(kid(root, 'cellXfs'), 'xf').map(e => {
    const n = k => Number(e.getAttribute(k)) || 0, a = kid(e, 'alignment'), id = n('numFmtId'), at = k => a?.getAttribute(k);
    return { font: fonts[n('fontId')] ?? {}, fill: fills[n('fillId')], border: borders[n('borderId')] ?? {}, format: formats.get(id) ?? BUILT_IN[id] ?? 'General',
      h: at('horizontal'), v: at('vertical'), wrap: on(at('wrapText')), indent: Number(at('indent')) || 0, turn: Number(at('textRotation')) || 0, shrink: on(at('shrinkToFit')) };
  });
  book.base = fonts[0] ?? {};
}
// <si>、<is>、批註內容 -> 文字或分段文字
function richText(book, e) {
  const runs = kids(e, 'r');
  const text = x => kids(x, 't').map(t => t.textContent).join('').replace(/_x([\da-f]{4})_/gi, (m, h) => String.fromCharCode(parseInt(h, 16))).replace(/\r\n?/g, '\n');
  if (!runs.length) return { v: text(e) };
  const list = runs.map(r => ({ text: text(r), font: kid(r, 'rPr') ? xmlFont(book, kid(r, 'rPr')) : null }));
  return { v: list.map(r => r.text).join(''), runs: list };
}

async function readWorksheet({ lib, zip, book, sheet, path, strings }) {
  const [root, rels] = await Promise.all([zip.xml(path), zip.rels(path)]);
  if (!root) return;
  sheet.canvas = root.localName === 'chartsheet';
  const view = kid(kid(root, 'sheetViews'), 'sheetView'), pane = kid(view, 'pane'), base = kid(root, 'sheetFormatPr');
  if (view?.getAttribute('showGridLines') === '0') sheet.grid = false;
  if (view?.getAttribute('showZeros') === '0') sheet.zeros = false;
  if (/^frozen/.test(pane?.getAttribute('state') ?? '')) sheet.frozen = Number(pane.getAttribute('ySplit')) || 0;
  sheet.defW = Number(base?.getAttribute('defaultColWidth')) || 0;
  sheet.baseW = Number(base?.getAttribute('baseColWidth')) || 8;
  sheet.defH = Number(base?.getAttribute('defaultRowHeight')) || 0;
  sheet.hideRows = on(base?.getAttribute('zeroHeight'));
  for (const e of kids(kid(root, 'cols'), 'col')) {
    sheet.cols.push({ from: e.getAttribute('min') - 1, to: e.getAttribute('max') - 1, w: Number(e.getAttribute('width')) || 0, hidden: on(e.getAttribute('hidden')), s: Number(e.getAttribute('style')) || 0 });
  }
  let r = -1;
  for (let e = kid(root, 'sheetData')?.firstElementChild; e; e = e.nextElementSibling) {
    r = e.getAttribute('r') ? e.getAttribute('r') - 1 : r + 1;
    const row = { h: Number(e.getAttribute('ht')) || 0, hidden: on(e.getAttribute('hidden')), s: on(e.getAttribute('customFormat')) ? Number(e.getAttribute('s')) || 0 : undefined, cells: new Map() };
    if (e.getAttribute('ht') === '0') row.hidden = true;
    sheet.rows.set(r, row);
    let c = -1;
    for (let x = e.firstElementChild; x; x = x.nextElementSibling) {
      c = cellRef(x.getAttribute('r'))?.c ?? c + 1;
      const type = x.getAttribute('t') ?? 'n', v = kid(x, 'v')?.textContent, cell = { s: Number(x.getAttribute('s')) || 0 };
      if (type === 's') Object.assign(cell, strings[+v], { t: 's' });
      else if (type === 'inlineStr') Object.assign(cell, richText(book, kid(x, 'is')), { t: 's' });
      else if (v != null) {
        if (type === 'str') Object.assign(cell, { v, t: 's' });
        else if (type === 'b') Object.assign(cell, { v: on(v) ? 'TRUE' : 'FALSE', t: 'b' });
        else if (type === 'e') Object.assign(cell, { v, t: 'e' });
        else if (type === 'd') Object.assign(cell, { v: Date.parse(v + (/T.*(Z|[+-]\d\d:?\d\d)$/.test(v) ? '' : v.includes('T') ? 'Z' : '')) / 864e5 + 25569 - (book.date1904 ? 1462 : 0), t: 'n' });
        else if (v !== '' && !isNaN(v)) Object.assign(cell, { v: Number(v), t: 'n' });
      }
      row.cells.set(c, cell);
    }
  }
  sheet.merges = kids(kid(root, 'mergeCells'), 'mergeCell').map(e => rangeRef(e.getAttribute('ref'))).filter(Boolean);
  for (const e of kids(kid(root, 'hyperlinks'), 'hyperlink')) {
    const at = rangeRef(e.getAttribute('ref')), to = rels.get(relId(e))?.target ?? '', place = e.getAttribute('location');
    if (!at) continue;
    const link = to + (place ? '#' + place : '');
    for (let r = at.r1; r <= Math.min(at.r2, at.r1 + 999); r++) for (let c = at.c1; c <= Math.min(at.c2, at.c1 + 99); c++) {
      const cell = sheet.rows.get(r)?.cells.get(c);
      if (cell) cell.link = link;
    }
  }
  for (const { type, target, external } of rels.values()) {
    if (external) continue;
    if (type === 'comments') {
      for (const e of all(await zip.xml(target), 'comment')) {
        const at = cellRef(e.getAttribute('ref'));
        if (at) noteAt(sheet, at.r, at.c, richText(book, kid(e, 'text')).v);
      }
    } else if (type === 'table') {
      const t = await zip.xml(target), at = rangeRef(t?.getAttribute('ref')), look = kid(t, 'tableStyleInfo');
      if (at && look?.getAttribute('name')) {
        sheet.tables.push({ ...at, head: t.getAttribute('headerRowCount') !== '0', total: Number(t.getAttribute('totalsRowCount')) || 0, style: look.getAttribute('name'),
          stripes: on(look.getAttribute('showRowStripes')), first: on(look.getAttribute('showFirstColumn')), last: on(look.getAttribute('showLastColumn')) });
      }
    } else if (type === 'drawing') await readDrawings({ lib, zip, sheet, path: target });
  }
}
function noteAt(sheet, r, c, text) {
  const { cells } = rowOf(sheet, r);
  if (!cells.has(c)) cells.set(c, { s: rowOf(sheet, r).s ?? sheet.cols.find(x => x.from <= c && c <= x.to)?.s ?? 0 });
  cells.get(c).note = text.trim();
}

// 圖片直接顯示；圖表與圖案交給簡報的繪圖元件（兩者的 XML 結構相同，只有前綴不同）
async function readDrawings({ lib, zip, sheet, path }) {
  const [root, rels] = await Promise.all([zip.xml(path), zip.rels(path)]);
  const num = (e, n) => Number(kid(e, n)?.textContent) || 0;
  const mark = e => ({ c: num(e, 'col'), x: num(e, 'colOff') / EMU, r: num(e, 'row'), y: num(e, 'rowOff') / EMU });
  for (const alt of all(root, 'AlternateContent')) {
    const pick = kids(alt, 'Fallback').find(e => e.children.length) ?? kid(alt, 'Choice');
    alt.replaceWith(...pick?.childNodes ?? []);
  }
  for (const e of [...root?.children ?? []]) {
    const body = [...e.children].find(x => /^(pic|sp|cxnSp|grpSp|graphicFrame)$/.test(x.localName));
    if (!body || on(all(body, 'cNvPr')[0]?.getAttribute('hidden'))) continue;
    const ext = kid(e, 'ext'), pos = kid(e, 'pos');
    const at = { from: kid(e, 'from') && mark(kid(e, 'from')), to: kid(e, 'to') && mark(kid(e, 'to')),
      x: (pos?.getAttribute('x') ?? 0) / EMU, y: (pos?.getAttribute('y') ?? 0) / EMU, w: (ext?.getAttribute('cx') ?? 0) / EMU, h: (ext?.getAttribute('cy') ?? 0) / EMU };
    const blip = body.localName === 'pic' && all(body, 'blip')[0], alt = all(body, 'cNvPr')[0]?.getAttribute('descr') ?? '';
    const crop = all(body, 'srcRect')[0]?.attributes.length;
    const embed = blip && [...blip.attributes].find(a => a.localName === 'embed')?.value, turned = Number(all(body, 'xfrm')[0]?.getAttribute('rot'));
    if (embed && !crop && !turned) {
      const rel = rels.get(embed), data = rel && !rel.external && await zip.data(rel.target);
      if (data) sheet.drawings.push({ ...at, image: imageUrl(lib, data, rel.target), alt });
      continue;
    }
    sheet.drawings.push({ ...at, shape: await shapeParts({ lib, zip, body, rels }) });
  }
}
function imageUrl(lib, data, path = '') {
  const svg = metafile(lib, data);
  if (svg) return svg.dataUrl;
  const head = String.fromCharCode(...data.subarray(0, 4));
  const type = head.startsWith('\x89PNG') ? 'png' : head.startsWith('\xff\xd8') ? 'jpeg' : head.startsWith('GIF8') ? 'gif' : head.startsWith('BM') ? 'bmp' : head === 'RIFF' ? 'webp' : /\.svg$/i.test(path) ? 'svg+xml' : 'png';
  let s = '';
  for (let i = 0; i < data.length; i += 32768) s += String.fromCharCode(...data.subarray(i, i + 32768));
  return `data:image/${type};base64,${btoa(s)}`;
}
async function shapeParts({ lib, zip, body, rels }) {
  const files = { charts: new Map(), chartRels: new Map(), chartStyles: new Map(), chartColors: new Map(), themeOverrides: new Map(), media: new Map(), diagramDrawings: new Map() };
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/', out = [];
  const put = (map, key, value) => { if (value != null) map.set(key, value); };
  const xml = new XMLSerializer().serializeToString(body);
  for (const [id, r] of rels) {
    if (r.external || !xml.includes(`"${id}"`)) continue;
    const name = r.target.split('/').pop();
    if (r.type === 'image') {
      let data = await zip.data(r.target), to = name;
      const svg = data && metafile(lib, data);
      if (svg) { data = svg.bytes; to += '.svg'; }
      put(files.media, 'ppt/media/' + to, data);
      out.push(`<Relationship Id="${id}" Type="${REL}image" Target="../media/${to}"/>`);
    } else if (r.type === 'chart') {
      put(files.charts, 'ppt/charts/' + name, await zip.text(r.target));
      const more = [];
      for (const [cid, c] of await zip.rels(r.target)) {
        const map = { chartStyle: files.chartStyles, chartColorStyle: files.chartColors, themeOverride: files.themeOverrides }[c.type], file = c.target.split('/').pop();
        if (!map) continue;
        put(map, 'ppt/charts/' + file, await zip.text(c.target));
        more.push(`<Relationship Id="${cid}" Type="${/chart/.test(c.type) ? 'http://schemas.microsoft.com/office/2011/relationships/' : REL}${c.type}" Target="${file}"/>`);
      }
      files.chartRels.set(`ppt/charts/_rels/${name}.rels`, RELS(more.join('')));
      out.push(`<Relationship Id="${id}" Type="${REL}chart" Target="../charts/${name}"/>`);
    }
  }
  return { files, xml, rels: out.join('') };
}
const RELS = s => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${s}</Relationships>`;
function drawShape({ lib, book, shape, width, height, cleanup }) {
  const P = 'http://schemas.openxmlformats.org/presentationml/2006/main', A = 'http://schemas.openxmlformats.org/drawingml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NS = `xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${R}"`, w = Math.round(width * EMU), h = Math.round(height * EMU);
  const d = new DOMParser().parseFromString(shape.xml.replaceAll('http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing', P).replace(/<(\/?)xdr:/g, '<$1p:').replace(/xmlns:xdr=/g, 'xmlns:p='), 'application/xml');
  const top = d.documentElement, xfrm = kid(top, 'xfrm') ?? kid(kid(top, 'spPr') ?? kid(top, 'grpSpPr'), 'xfrm');
  // 群組與旋轉的圖形要保留原本的比例，其餘以儲存格位置為準
  const turned = /^(54|162)00000$/.test(xfrm?.getAttribute('rot') ?? '');
  const [ow, oh] = turned ? [h, w] : [w, h];
  for (const e of xfrm?.children ?? []) {
    if (e.localName === 'off') { e.setAttribute('x', (w - ow) / 2); e.setAttribute('y', (h - oh) / 2); }
    if (e.localName === 'ext') { e.setAttribute('cx', ow); e.setAttribute('cy', oh); }
  }
  const tree = s => `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${s}</p:spTree></p:cSld>`;
  const rel = (type, target) => RELS(`<Relationship Id="rId1" Type="${R}/${type}" Target="${target}"/>`);
  const deck = lib.buildPresentation({
    ...shape.files, contentTypes: '', slides: new Map([['ppt/slides/slide1.xml', `<p:sld ${NS}>${tree(new XMLSerializer().serializeToString(top))}</p:sld>`]]),
    presentation: `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="${w}" cy="${h}"/></p:presentation>`, presentationRels: rel('slide', 'slides/slide1.xml'),
    slideRels: new Map([['ppt/slides/_rels/slide1.xml.rels', RELS(`<Relationship Id="layout" Type="${R}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` + shape.rels)]]),
    slideLayouts: new Map([['ppt/slideLayouts/slideLayout1.xml', `<p:sldLayout ${NS}>${tree('')}</p:sldLayout>`]]),
    slideLayoutRels: new Map([['ppt/slideLayouts/_rels/slideLayout1.xml.rels', rel('slideMaster', '../slideMasters/slideMaster1.xml')]]),
    slideMasters: new Map([['ppt/slideMasters/slideMaster1.xml', `<p:sldMaster ${NS}>${tree('')}<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:sldMaster>`]]),
    slideMasterRels: new Map([['ppt/slideMasters/_rels/slideMaster1.xml.rels', rel('theme', '../theme/theme1.xml')]]),
    themes: new Map(book.themeXml ? [['ppt/theme/theme1.xml', book.themeXml]] : []),
  });
  const charts = new Set();
  const handle = lib.renderPptxSlide(deck, deck.slides[0], { chartInstances: charts, externalMedia: 'block', pdfjs: false, onNodeError: (id, e) => console.warn('圖案無法顯示', e) });
  cleanup.push(() => handle.dispose());
  handle.element.style.background = 'none';
  // 圖表畫好後換成圖片：頁面在畫面外時，畫布會被重設成空白
  const ready = handle.ready.then(async () => {
    for (const c of [...charts]) {
      c.setOption({ animation: false });
      const box = c.getDom(), img = el('img'), size = box.getBoundingClientRect();
      img.src = c.getDataURL({ type: 'png', pixelRatio: 2 });
      img.alt = '圖表';
      img.style.cssText = `display:block;width:${size.width}px;height:${size.height}px`;
      await img.decode();
      c.dispose();
      charts.delete(c);
      box.replaceChildren(img);
    }
  });
  return { element: handle.element, ready };
}

/* ---------- .xls（BIFF8） ---------- */
async function readXls({ lib, bytes }) {
  const cfb = lib.parseCFB(bytes.slice().buffer), stream = cfb.getStream('/Workbook');
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  // 一次取出一個工作表（或開頭的共用資料）的紀錄；內嵌圖表自成一段，略過
  const records = start => {
    const out = [];
    for (let at = start, depth = 0; at + 4 <= stream.length;) {
      const id = view.getUint16(at, true), n = view.getUint16(at + 2, true), data = stream.subarray(at + 4, at + 4 + n);
      if (id === 0x809 && ++depth === 1 && view.getUint16(at + 4, true) !== 0x600) throw friendly('這是 Excel 95 以前的格式，請在 Excel 另存成 .xlsx');
      if (id === 0x0a && --depth <= 0) break;
      if (depth === 1 && id === 0x2f) throw friendly('這份文件有密碼保護，請先在 Office 移除密碼再開啟');
      // CONTINUE 接在前一筆之後
      if (depth === 1) id === 0x3c && out.length ? out.at(-1).more.push(data) : out.push({ id, data, more: [], v: new DataView(data.buffer, data.byteOffset, data.byteLength) });
      at += 4 + n;
    }
    return out;
  };
  const book = { sheets: [], palette: [...PALETTE], theme: OFFICE_THEME, styles: [], base: {} };
  const fonts = [], formats = new Map(), xfs = [], extra = new Map(), found = [];
  let strings = [], blips = [], drawing = [];
  for (const { id, data, more, v } of records(0)) {
    if (id === 0x22) book.date1904 = !!v.getUint16(0, true);
    else if (id === 0x92) for (let i = 0; i < v.getUint16(0, true); i++) book.palette[8 + i] = [0, 1, 2].map(k => hex2(data[2 + i * 4 + k])).join('');
    else if (id === 0x31) fonts.push({ size: v.getUint16(0, true) / 20, italic: !!(data[2] & 2), strike: !!(data[2] & 8), icv: v.getUint16(4, true), bold: v.getUint16(6, true) >= 600,
      pos: ['', 'superscript', 'subscript'][v.getUint16(8, true)], underline: data[10] ? (data[10] & 2 ? 'double' : 'single') : '', name: biffString([data.subarray(14)], 1).v });
    else if (id === 0x41e) formats.set(v.getUint16(0, true), biffString([data.subarray(2)], 2).v);
    else if (id === 0xe0) xfs.push(v);
    else if (id === 0x87d) extra.set(v.getUint16(14, true), v);
    else if (id === 0x85) found.push({ at: v.getUint32(0, true), hidden: data[4] & 3, type: data[5], name: biffString([data.subarray(6)], 1).v });
    else if (id === 0xfc) strings = biffStrings([data.subarray(8), ...more], v.getUint32(4, true));
    else if (id === 0xeb) drawing.push(data, ...more);
    else if (id === 0x896 && data.length > 16) {
      // 佈景主題以 zip 存放
      try {
        const zip = await openZip(lib, joinBytes([data.subarray(16), ...more]));
        book.theme = themeColors(await zip.text('theme/theme/theme1.xml'));
      } catch (e) { console.warn('佈景主題無法讀取', e); }
    }
  }
  if (drawing.length) blips = escherBlips(joinBytes(drawing));
  const indexed = i => (i >= 0 && i < 64 ? '#' + book.palette[i] : null);
  // 新版 Excel 存的 .xls 另外記錄精確的色彩
  const exact = i => {
    const v = extra.get(i), out = {};
    for (let n = v?.getUint16(18, true) ?? 0, at = 20; n > 0 && at + 12 <= v.byteLength; n--) {
      const kind = v.getUint16(at + 4, true), tint = v.getInt16(at + 6, true) / 32767, rgb = [8, 9, 10].map(k => hex2(v.getUint8(at + k))).join('');
      const color = kind === 2 ? rgb : kind === 3 ? book.theme[v.getUint32(at + 8, true)] : null;
      if (color) out[v.getUint16(at, true)] = tintColor(color, tint);
      at += v.getUint16(at + 2, true) || 4;
    }
    return out;
  };
  for (const f of fonts) f.color = f.icv === 0x7fff ? null : indexed(f.icv);
  const fontAt = i => fonts[i > 3 ? i - 1 : i];                                  // 編號 4 從缺
  const LINES = ['', 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];
  book.styles = xfs.map((v, i) => {
    const more = exact(i), a = v.getUint8(6), l = v.getUint16(10, true), c = v.getUint16(12, true), d = v.getUint32(14, true), f = v.getUint16(18, true), pattern = d >>> 26, id = v.getUint16(2, true);
    const side = (n, icv, k) => (n ? { style: LINES[n], color: more[k] ?? indexed(icv) } : null), font = fontAt(v.getUint16(0, true)) ?? {};
    return { font: more[13] ? { ...font, color: more[13] } : font, fill: pattern === 1 ? more[4] ?? indexed(f & 127) : pattern ? more[5] ?? indexed(f >> 7 & 127) ?? '#d9d9d9' : null,
      border: { left: side(l & 15, c & 127, 9), right: side(l >> 4 & 15, c >> 7 & 127, 10), top: side(l >> 8 & 15, d & 127, 7), bottom: side(l >> 12, d >> 7 & 127, 8) },
      format: formats.get(id) ?? BUILT_IN[id] ?? 'General', h: ['', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'][a & 7], wrap: !!(a & 8),
      v: ['top', 'center', 'bottom', 'justify', 'distributed'][a >> 4 & 7], turn: v.getUint8(7), indent: v.getUint8(8) & 15, shrink: !!(v.getUint8(8) & 16) };
  });
  book.base = fonts[0] ?? {};
  for (const f of found) {
    if (f.hidden || (f.type !== 0 && f.type !== 2)) continue;
    const sheet = newSheet(f.name);
    if (f.type === 2) Object.assign(sheet, { canvas: true, drawings: [{ x: 0, y: 0, w: 480, h: 120, box: CHART_NOTE }] });
    else readBiffSheet({ lib, sheet, list: records(f.at), strings, fontAt, blips });
    book.sheets.push(sheet);
  }
  return book;
}
const CHART_NOTE = '圖表（舊格式 .xls 的圖表無法顯示，請在 Excel 另存成 .xlsx）';
function joinBytes(list) {
  const out = new Uint8Array(list.reduce((n, d) => n + d.length, 0));
  let at = 0;
  for (const d of list) { out.set(d, at); at += d.length; }
  return out;
}
const biffString = (parts, size) => biffReader(parts).string(size);
function biffStrings(parts, count) {
  const read = biffReader(parts), out = [];
  while (out.length < count && !read.done()) out.push(read.string(2));
  return out;
}
// 字串可能跨越數筆紀錄；字元接續時，新紀錄的第一個位元組重新說明編碼
function biffReader(parts) {
  let k = 0, at = 0;
  const room = () => { while (k < parts.length && at >= parts[k].length) { k++; at = 0; } return k < parts.length; };
  const byte = () => (room() ? parts[k][at++] : 0);
  const num = n => { let v = 0; for (let i = 0; i < n; i++) v += byte() * 256 ** i; return v; };
  return {
    done: () => !room(),
    string(size) {
      const length = num(size), flags = byte(), runs = flags & 8 ? num(2) : 0, more = flags & 4 ? num(4) : 0;
      let wide = flags & 1, v = '';
      for (let i = 0; i < length; i++) {
        if (at >= parts[k]?.length) { if (!room()) break; wide = byte() & 1; }
        v += String.fromCharCode(wide ? num(2) : byte());
      }
      const marks = Array.from({ length: runs }, () => [num(2), num(2)]);
      for (let i = 0; i < more; i++) byte();
      return { v: v.replace(/\r\n?/g, '\n'), marks };
    },
  };
}
function readBiffSheet({ lib, sheet, list, strings, fontAt, blips }) {
  const drawing = [], objects = [], notes = [];
  const cellAt = (v, more) => rowOf(sheet, v.getUint16(0, true)).cells.set(v.getUint16(2, true), { s: v.getUint16(4, true), ...more });
  const rk = n => { const x = n & 2 ? n >> 2 : new Float64Array(new Uint32Array([0, n & ~3]).buffer)[0]; return n & 1 ? x / 100 : x; };
  const ERRORS = { 0: '#NULL!', 7: '#DIV/0!', 15: '#VALUE!', 23: '#REF!', 29: '#NAME?', 36: '#NUM!', 42: '#N/A' };
  const flag = (value, error) => (error ? { v: ERRORS[value] ?? '#N/A', t: 'e' } : { v: value ? 'TRUE' : 'FALSE', t: 'b' });
  const words = ({ v, marks }) => {
    if (!marks?.length) return { v, t: 's' };
    const cuts = [[0, null], ...marks, [v.length]];
    return { v, t: 's', runs: cuts.slice(0, -1).map(([from, font], i) => ({ text: v.slice(from, cuts[i + 1][0]), font: font == null ? null : fontAt(font) })).filter(r => r.text) };
  };
  let pending = null;
  for (const { id, data, more, v } of list) {
    if (id === 0x208) {
      const flags = v.getUint32(12, true), h = v.getUint16(6, true);
      Object.assign(rowOf(sheet, v.getUint16(0, true)), { h: h & 0x8000 ? 0 : h / 20, hidden: !!(flags & 0x20), s: flags & 0x80 ? flags >>> 16 & 0xfff : undefined });
    } else if (id === 0x7d) sheet.cols.push({ from: v.getUint16(0, true), to: v.getUint16(2, true), w: v.getUint16(4, true) / 256, s: v.getUint16(6, true), hidden: !!(data[8] & 1) });
    else if (id === 0x55) sheet.baseW = v.getUint16(0, true);
    else if (id === 0x99) sheet.defW = v.getUint16(0, true) / 256;
    else if (id === 0x225) { sheet.defH = v.getUint16(2, true) / 20; sheet.hideRows = !!(data[0] & 2); }
    else if (id === 0xfd) cellAt(v, words(strings[v.getUint32(6, true)] ?? { v: '' }));
    else if (id === 0x204 || id === 0xd6) cellAt(v, { v: biffString([data.subarray(6), ...more], 2).v, t: 's' });
    else if (id === 0x203) cellAt(v, { v: v.getFloat64(6, true), t: 'n' });
    else if (id === 0x27e) cellAt(v, { v: rk(v.getInt32(6, true)), t: 'n' });
    else if (id === 0x205) cellAt(v, flag(data[6], data[7]));
    else if (id === 0x201) cellAt(v);
    else if (id === 0xbd || id === 0xbe) {
      const size = id === 0xbd ? 6 : 2, { cells } = rowOf(sheet, v.getUint16(0, true));
      for (let at = 4, c = v.getUint16(2, true); at + size <= data.length - 2; at += size, c++) cells.set(c, { s: v.getUint16(at, true), ...(size === 6 ? { v: rk(v.getInt32(at + 2, true)), t: 'n' } : {}) });
    } else if (id === 0x06) {
      const special = v.getUint16(12, true) === 0xffff;
      cellAt(v, !special ? { v: v.getFloat64(6, true), t: 'n' } : data[6] === 1 || data[6] === 2 ? flag(data[8], data[6] === 2) : { v: '', t: 's' });
      pending = special && data[6] === 0 ? rowOf(sheet, v.getUint16(0, true)).cells.get(v.getUint16(2, true)) : null;
    } else if (id === 0x207) { if (pending) pending.v = biffString([data, ...more], 2).v; }
    else if (id === 0xe5) for (let i = 0; i < v.getUint16(0, true); i++) sheet.merges.push({ r1: v.getUint16(2 + i * 8, true), r2: v.getUint16(4 + i * 8, true), c1: v.getUint16(6 + i * 8, true), c2: v.getUint16(8 + i * 8, true) });
    else if (id === 0x23e) { const f = v.getUint16(0, true); sheet.grid = !!(f & 2); sheet.zeros = !!(f & 16); sheet.isFrozen = !!(f & 8); }
    else if (id === 0x41) sheet.split = v.getUint16(2, true);
    else if (id === 0x1b8) { try { biffLink(sheet, v); } catch (e) { console.warn('連結無法讀取', e); } }
    else if (id === 0xec) drawing.push(data, ...more);
    else if (id === 0x5d) { objects.push({ type: v.getUint16(4, true), id: v.getUint16(6, true), text: '' }); drawing.push(...more); }
    else if (id === 0x1b6) {
      const n = v.getUint16(10, true);
      if (n && more[0] && objects.length) {
        // 內容放在接續的紀錄，每筆開頭重新說明編碼；最後一筆是格式
        let s = '';
        for (const part of more) for (let at = 1, wide = part[0] & 1; at < part.length && s.length < n; at += wide ? 2 : 1) s += String.fromCharCode(part[at] + (wide ? part[at + 1] * 256 : 0));
        objects.at(-1).text = s.replace(/\r\n?/g, '\n');
      }
    } else if (id === 0x1c) notes.push({ r: v.getUint16(0, true), c: v.getUint16(2, true), id: v.getUint16(6, true) });
  }
  if (sheet.isFrozen) sheet.frozen = sheet.split || 0;
  for (const n of notes) { const o = objects.find(x => x.id === n.id && x.type === 25); if (o) noteAt(sheet, n.r, n.c, o.text); }
  escherAnchors(joinBytes(drawing)).forEach((a, i) => {
    const o = objects[i];
    if (!o || !a.at) return;
    const image = o.type === 8 && blips[a.blip - 1];
    if (image) sheet.drawings.push({ ...a.at, image: imageUrl(lib, image), alt: '' });
    else if (o.type === 5) sheet.drawings.push({ ...a.at, box: CHART_NOTE });
    else if (o.type !== 25 && o.text.trim()) sheet.drawings.push({ ...a.at, box: o.text });
  });
}
function biffLink(sheet, v) {
  const [r1, r2, c1, c2] = [0, 2, 4, 6].map(i => v.getUint16(i, true)), flags = v.getUint32(28, true);
  let at = 32, to = '', place = '';
  const wide = n => { let s = ''; for (let i = 0; i < n; i++) s += String.fromCharCode(v.getUint16(at + i * 2, true)); at += n * 2; return s.replace(/\0.*$/s, ''); };
  const text = () => { const n = v.getUint32(at, true); at += 4; return wide(n); };
  if (flags & 0x10) text();
  if (flags & 0x80) text();
  if (flags & 1) {
    if (flags & 0x100) to = text();
    else {
      const url = v.getUint32(at, true) === 0x79eac9e0;
      at += 16;
      if (url) { const n = v.getUint32(at, true), end = at + 4 + n; at += 4; to = wide(n >> 1); at = end; } else {
        const up = v.getUint16(at, true), n = v.getUint32(at + 2, true), bytes = new Uint8Array(v.buffer, v.byteOffset + at + 6, n);
        to = '../'.repeat(up) + new TextDecoder('big5').decode(bytes).replace(/\0.*$/s, '').replaceAll('\\', '/');
        at += 6 + n + 24;
        const size = v.getUint32(at, true);
        at += 4;
        if (size) { const chars = v.getUint32(at, true); at += 6; to = '../'.repeat(up) + wide(chars >> 1).replaceAll('\\', '/'); }
      }
    }
  }
  if (flags & 8) place = text();
  const link = to + (place ? '#' + place : '');
  for (let r = r1; r <= Math.min(r2, r1 + 999); r++) for (let c = c1; c <= Math.min(c2, c1 + 99); c++) { const cell = sheet.rows.get(r)?.cells.get(c); if (cell) cell.link = link; }
}
// Office 繪圖紀錄（[MS-ODRAW]）
function* escher(d, from = 0, to = d.length) {
  const v = new DataView(d.buffer, d.byteOffset, d.byteLength);
  for (let at = from; at + 8 <= to;) {
    const head = v.getUint16(at, true), type = v.getUint16(at + 2, true), end = Math.min(to, at + 8 + v.getUint32(at + 4, true));
    yield { type, inst: head >> 4, at: at + 8, end, v };
    at = end;
  }
}
function escherBlips(d) {
  const out = [];
  for (const top of escher(d)) for (const store of top.type === 0xf000 ? escher(d, top.at, top.end) : []) for (const e of store.type === 0xf001 ? escher(d, store.at, store.end) : []) {
    const b = e.type === 0xf007 ? escher(d, e.at + 36 + e.v.getUint8(e.at + 33), e.end).next().value : e;
    // 開頭是一或兩組 16 位元組的識別碼，點陣圖再多 1 個位元組；舊式向量圖需解壓縮，不顯示
    const pixels = b && [0xf01d, 0xf01e, 0xf01f, 0xf02a].includes(b.type), twice = b && [0x46b, 0x6e3, 0x6e1, 0x7a9].includes(b.inst);
    out.push(pixels && b.type !== 0xf01f ? d.subarray(b.at + (twice ? 33 : 17), b.end) : null);
  }
  return out;
}
function escherAnchors(d) {
  const out = [];
  const walk = (from, to) => {
    for (const e of escher(d, from, to)) {
      if (e.type === 0xf002 || e.type === 0xf003) walk(e.at, e.end);
      if (e.type !== 0xf004) continue;
      const shape = { at: null, blip: 0 };
      let client = false;
      for (const x of escher(d, e.at, e.end)) {
        if (x.type === 0xf011) client = true;
        if (x.type === 0xf00b) for (let i = 0; i < x.inst; i++) if ((x.v.getUint16(x.at + i * 6, true) & 0x3fff) === 0x104) shape.blip = x.v.getUint32(x.at + i * 6 + 2, true);
        if (x.type === 0xf010) {
          const n = i => x.v.getUint16(x.at + 2 + i * 2, true);     // 位移以欄寬的 1/1024、列高的 1/256 表示
          shape.at = { from: { c: n(0), fx: n(1) / 1024, r: n(2), fy: n(3) / 256 }, to: { c: n(4), fx: n(5) / 1024, r: n(6), fy: n(7) / 256 } };
        }
      }
      if (client) out.push(shape);
    }
  };
  walk(0, d.length);
  return out;
}

/* ---------- 內容是網頁或純文字的 .xls ---------- */
// 許多系統匯出的「.xls」其實是 HTML 表格或以定位字元分隔的文字
async function readTableText({ bytes }) {
  const text = decode(bytes.slice().buffer), book = { sheets: [], styles: [], theme: OFFICE_THEME, palette: PALETTE, base: { name: '新細明體', size: 12 } };
  const plain = { font: book.base, border: {}, format: '@' }, line = { style: 'thin', color: '#808080' };
  const looks = new Map(), look = (o = {}) => {
    const key = JSON.stringify(o);
    if (!looks.has(key)) { looks.set(key, book.styles.length); book.styles.push({ ...plain, ...o, font: { ...book.base, bold: o.bold, color: o.color } }); }
    return looks.get(key);
  };
  look();
  const put = (sheet, r, c, value, s = 0) => { const v = value.trim(); if (v || s) rowOf(sheet, r).cells.set(c, { v, t: 's', s }); };
  if (/<table[\s>]/i.test(text)) {
    const doc = new DOMParser().parseFromString(text, 'text/html'), sheet = newSheet('工作表');
    const rgb = v => (/^#?[\da-f]{6}$/i.test(v ?? '') ? '#' + v.replace('#', '') : /^[a-z]+$/i.test(v ?? '') || /^rgb\([\d, ]+\)$/.test(v ?? '') ? v : undefined);
    for (const e of doc.querySelectorAll('script, style')) e.remove();
    let r = 0;
    for (const table of doc.querySelectorAll('table')) {
      if (table.parentElement.closest('table')) continue;
      const bordered = Number(table.getAttribute('border')) > 0, taken = new Set();
      for (const row of table.rows) {
        let c = 0;
        for (const cell of row.cells) {
          while (taken.has(r + ',' + c)) c++;
          const [w, h] = [cell.colSpan, cell.rowSpan || 1], css = cell.style, back = rgb(cell.getAttribute('bgcolor') ?? row.getAttribute('bgcolor') ?? '') ?? rgb(css.backgroundColor);
          const s = look({ bold: cell.localName === 'th' || /bold|[6-9]00/.test(css.fontWeight) || undefined, color: rgb(css.color), fill: back, h: /^(left|right|center)$/i.exec(css.textAlign || cell.align || (cell.localName === 'th' ? 'center' : ''))?.[0].toLowerCase(),
            wrap: true, v: 'center', border: bordered ? { left: line, right: line, top: line, bottom: line } : {} });
          for (const br of cell.querySelectorAll('br')) br.replaceWith('\u2028');
          put(sheet, r, c, cell.textContent.replace(/[\t\n\r ]+/g, ' ').replaceAll('\u2028', '\n'), s);
          if (w > 1 || h > 1) sheet.merges.push({ r1: r, c1: c, r2: r + h - 1, c2: c + w - 1 });
          for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) taken.add(r + i + ',' + (c + j));
          c += w;
        }
        r++;
      }
      r++;                                 // 表格之間空一列
    }
    sheet.auto = true;
    book.sheets.push(sheet);
  } else {
    const sheet = newSheet('工作表'), split = text.includes('\t') ? '\t' : ',';
    text.replace(/\r\n?/g, '\n').split('\n').forEach((s, r) => s.split(split).forEach((v, c) => put(sheet, r, c, v.replace(/^"(.*)"$/s, '$1').replaceAll('""', '"'))));
    sheet.auto = true;
    book.sheets.push(sheet);
  }
  return book;
}

/* ---------- 畫成表格 ---------- */
const penBox = document.createElement('canvas').getContext('2d');
const charWidths = new Map();              // 字型 -> (字元 -> 寬度)；逐字量測後累加，大量儲存格時快得多
function textWidth(font, text) {
  let known = charWidths.get(font), sum = 0;
  if (!known) charWidths.set(font, known = new Map());
  for (const c of text) {
    let w = known.get(c);
    if (w === undefined) {
      if (penBox.asked !== font) penBox.font = penBox.asked = font;
      known.set(c, w = penBox.measureText(c).width);
    }
    sum += w;
  }
  return sum;
}
const fontPx = f => (f.size || 11) * 4 / 3;
const fontList = f => `"${(f.name ?? '新細明體').replace(/["\\;{}<>\0-\x1f]/g, '')}", "Microsoft JhengHei", sans-serif`;
function fontCss(f, base = {}) {
  const lines = [f.underline && 'underline', f.strike && 'line-through'].filter(Boolean).join(' ');
  return [f.name && f.name !== base.name ? `font-family:${fontList(f)}` : '', f.size && f.size !== base.size ? `font-size:${fontPx(f)}px` : '', f.bold !== base.bold ? `font-weight:${f.bold ? 700 : 400}` : '',
    f.italic !== base.italic ? `font-style:${f.italic ? 'italic' : 'normal'}` : '', lines ? `text-decoration:${lines}${f.underline === 'double' ? ' double' : ''}` : '',
    f.color ? `color:${f.color}` : '', /^su(b|per)/.test(f.pos) ? `vertical-align:${f.pos.slice(0, -6)}` : ''].filter(Boolean).join(';');
}
function borderCss(side, b) {
  const [w, kind] = { thin: [1, 'solid'], hair: [1, 'dotted'], dotted: [1, 'dotted'], medium: [2, 'solid'], thick: [3, 'solid'], double: [3, 'double'], dashed: [1, 'dashed'], dashDot: [1, 'dashed'], dashDotDot: [1, 'dashed'] }[b.style] ?? [2, 'dashed'];
  return `border-${side}:${w}px ${kind} ${b.color ?? '#000'}`;
}
function styleCss(s, base) {
  const css = [fontCss({ ...s.font, bold: !!s.font.bold, italic: !!s.font.italic }, { name: base.name, size: base.size, bold: false, italic: false })];
  if (s.fill) css.push(`background:${s.fill}`);
  for (const side of ['left', 'right', 'top', 'bottom']) if (s.border[side]) css.push(borderCss(side, s.border[side]));
  const h = { left: 'left', center: 'center', centerContinuous: 'center', right: 'right', justify: 'justify', distributed: 'justify' }[s.h];
  if (h) css.push(`text-align:${h}`);
  if (s.v && s.v !== 'bottom') css.push(`vertical-align:${s.v === 'center' || s.v === 'distributed' ? 'middle' : 'top'}`);
  if (s.wrap || s.h === 'justify' || s.h === 'distributed') css.push('white-space:pre-wrap;overflow-wrap:anywhere');
  if (s.indent) css.push(`padding-${s.h === 'right' ? 'right' : 'left'}:${2 + s.indent * 9}px`);
  return css.filter(Boolean).join(';');
}
// 「格式化為表格」的內建樣式：以佈景主題色彩近似
function tableLook(book, t) {
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(t.style);
  if (!m) return null;
  const n = m[2] - 1, k = n % 7, main = book.theme[k ? 3 + k : 1], light = tintColor(main, k ? .8 : .85), solid = !(m[1] === 'Light' && n < 7), line = m[1] === 'Dark' ? null : tintColor(main, k ? .4 : .5);
  return { head: solid && !(m[1] === 'Light' && n > 13) ? `background:#${main};color:#fff;font-weight:700` : 'font-weight:700', stripe: `background:${light}`, line, total: 'font-weight:700;border-top:3px double ' + (line ?? '#000'), headLine: !solid || n > 13 };
}

async function drawBook({ lib, book, stage, cleanup, alive, say }) {
  const id = 'xl' + ++officeCount, base = { ...book.base, name: book.base.name ?? '新細明體', size: book.base.size ?? 12 };
  const digit = Math.max(5, Math.round(textWidth(`${fontPx(base)}px ${fontList(base)}`, '0')));     // 欄寬以「0」的寬度為單位
  const colPx = w => Math.trunc((256 * w + Math.trunc(128 / digit)) / 256 * digit);
  const styles = book.styles.length ? book.styles : [{ font: base, border: {}, format: 'General' }];
  for (const s of styles) {
    s.pen = `${s.font.italic ? 'italic ' : ''}${s.font.bold ? 700 : 400} ${fontPx(s.font.size ? s.font : base)}px ${fontList(s.font.name ? s.font : base)}`;
    s.px = fontPx(s.font.size ? s.font : base);
  }
  const sheetCss = el('style');
  sheetCss.textContent = `.sheet.${id}.${id}{font:${fontPx(base)}px/1.2 ${fontList(base)}}\n` + styles.map((s, i) => `.${id} .s${i}{${styleCss(s, base)}}`).join('\n');
  document.head.append(sheetCss);
  cleanup.push(() => sheetCss.remove());

  const pages = [], rows = [], tools = { lib, book, base, styles, colPx, digit, id, left: SHEET_CELLS };
  for (const [i, sheet] of book.sheets.entries()) {
    say(`讀取 Excel 中… ${i + 1} / ${book.sheets.length} 張工作表`);
    await pause();
    if (!alive()) break;
    const plan = planSheet(tools, sheet), mine = [];
    rows.push({ page: pages.length, level: 1, title: sheet.name });
    // 分批排版、量測，量完就移出，暫存區不會越積越多
    for (let from = 0; from < plan.parts.length; from += 20) {
      if (from) { await pause(); if (!alive()) break; }
      const batch = plan.parts.slice(from, from + 20).map((part, k) => {
        const n = from + k, last = n === plan.parts.length - 1, box = el('div', `sheet ${id}`);
        box.innerHTML = (n ? '' : `<div class="sheet-name">${htmlText(sheet.name)}\n</div>`) + tableHtml(tools, sheet, plan, part, !n)
          + (plan.cut && last ? `<div class="sheet-cut">${htmlText(plan.cut)}\n</div>` : '');
        return { box, part, last };
      });
      // 列高確定的段落直接算出高度，等捲到時瀏覽器才排版；內容可能把列撐高的才實際量測
      const unsure = m => m === batch[0] && !from || m.last || !m.part.sure || sheet.drawings.length > 0;
      stage.append(...batch.filter(unsure).map(m => m.box));
      if (sheet.drawings.length) for (const { box, part } of batch) await placeDrawings(tools, sheet, plan, part, box, cleanup);
      const sizes = batch.map(m => (unsure(m) ? m.box.getBoundingClientRect()
        : { width: plan.width, height: plan.list.slice(m.part.from, m.part.to).reduce((h, l) => h + l.h, 1) }));
      for (const [k, { box, last }] of batch.entries()) {
        const page = officePage(box, pages.length, sizes[k]);
        page.el.classList.add('sheet-page');
        if (last) page.el.classList.add('sheet-end');
        mine.push(Object.assign(page, { sheet, cols: plan.cols, first: mine[0]?.first ?? box }));
        pages.push(page);
      }
    }
    // 同一張工作表的各頁使用相同大小的紙
    const paper = { width: Math.max(...mine.map(p => p.width)), height: Math.max(...mine.map(p => p.height)) };
    for (const p of mine) p.paper = paper;
  }
  return { pages, rows };
}

// 決定要顯示的範圍，並切成數段
function planSheet(tools, sheet) {
  const { styles, colPx, digit } = tools, shows = s => styles[s] && (styles[s].fill || Object.values(styles[s].border).some(Boolean));
  let lastR = -1, lastC = -1, styledR = -1, styledC = -1;
  for (const [r, row] of sheet.rows) for (const [c, cell] of row.cells) {
    if (cell.v !== undefined && cell.v !== '' || cell.note) { lastR = Math.max(lastR, r); lastC = Math.max(lastC, c); }
    else if (shows(cell.s)) { styledR = Math.max(styledR, r); styledC = Math.max(styledC, c); }
  }
  for (const m of sheet.merges) if (m.r1 <= lastR && m.c1 <= lastC) { lastR = Math.max(lastR, Math.min(m.r2, lastR + 200)); lastC = Math.max(lastC, Math.min(m.c2, lastC + 50)); }
  for (const d of sheet.drawings) if (d.to ?? d.from) { lastR = Math.max(lastR, (d.to ?? d.from).r + (d.to ? 0 : 12)); lastC = Math.max(lastC, (d.to ?? d.from).c + (d.to ? 0 : 5)); }
  // 只有格式、沒有內容的儲存格（空白表格）也顯示，但避免整欄上色時多出上萬列
  lastR = Math.max(lastR, Math.min(styledR, Math.max(lastR, 0) + 100));
  lastC = Math.max(lastC, Math.min(styledC, Math.max(lastC, 0) + 30));
  if (!sheet.canvas) { lastR = Math.max(lastR, 9); lastC = Math.max(lastC, 7); }
  const defW = sheet.defW ? colPx(sheet.defW) : Math.ceil(((sheet.baseW ?? 8) * digit + 5) / 8) * 8;
  const info = c => sheet.cols.find(x => x.from <= c && c <= x.to);
  if (sheet.auto) sheet.cols = autoWidths(tools, sheet, lastC, digit);
  const widthOf = c => { const i = info(c); return i?.hidden || i?.w === 0 && !sheet.auto && i ? 0 : i ? colPx(i.w) : defW; };
  // 最右邊的長文字會延伸到空白的欄
  if (!sheet.canvas) {
    const widths = Array.from({ length: lastC + 1 }, (_, c) => widthOf(c));
    let need = 0;
    for (const row of sheet.rows.values()) {
      if (row.hidden || !row.cells.size) continue;
      let c = -1, cell;
      for (const [k, x] of row.cells) if (x.t && x.v !== '' && k > c) { c = k; cell = x; }
      if (!cell || cell.t !== 's' || styles[cell.s]?.wrap || /center|right|fill/.test(styles[cell.s]?.h) || cell.v.length < 8) continue;
      need = Math.max(need, Math.min(900, textWidth(styles[cell.s]?.pen ?? '', cell.v.split('\n')[0])) + 8 - widths.slice(c).reduce((a, b) => a + b, 0));
    }
    for (let n = 0; need > 0 && n < 14 && lastC < 16383; n++) need -= widthOf(++lastC);
  }
  const cols = [];
  let x = 0;
  for (let c = 0; c <= lastC; c++) { const w = widthOf(c); if (w) { cols.push({ c, w, x, s: info(c)?.s ?? 0 }); x += w; } }
  const list = [], defH = (sheet.defH || fontPx(tools.base) * .9 + 3) * 4 / 3;
  let cut = '', total = 0;
  const most = Math.max(200, Math.floor(tools.left / Math.max(1, cols.length)));
  for (let r = 0; r <= lastR; r++) {
    const row = sheet.rows.get(r);
    if (row ? row.hidden : sheet.hideRows) continue;
    total++;
    if (list.length < most) list.push({ r, h: Math.round(row?.h ? row.h * 4 / 3 : defH) });
  }
  if (total > list.length) cut = `資料太多，這裡只顯示到第 ${list.at(-1).r + 1} 列，後面還有 ${total - list.length} 列。請用 Excel 查看完整內容。`;
  tools.left -= list.length * cols.length;
  const head = 14 + String(lastR + 1).length * 8, width = x + head;
  // 每段的高度接近紙張比例；合併儲存格與圖形盡量不切開
  const limit = Math.max(500, width <= 800 ? Math.max(width, 720) * 1.35 : width * .68), at = new Map(list.map((l, i) => [l.r, i]));
  const index = r => { while (r <= lastR && !at.has(r)) r++; return at.get(r) ?? list.length - 1; };
  const holds = [...sheet.merges.filter(m => m.r2 > m.r1 && m.r1 <= lastR && m.c1 <= lastC).map(m => [index(m.r1), index(m.r2), false]),
    ...sheet.drawings.filter(d => d.from).map(d => [index(d.from.r), index(d.to?.r ?? d.from.r + 12), true])].filter(([a, b]) => b > a).sort((a, b) => a[0] - b[0]);
  const parts = [];
  let from = 0, height = 0, h = 0, soft = 0, hard = 0;
  list.forEach((l, i) => {
    if (i > from && height + l.h > limit && i > hard && (i > soft || height > limit * 1.4)) { parts.push({ from, to: i }); from = i; height = 0; }
    for (; h < holds.length && holds[h][0] <= i; h++) holds[h][2] ? hard = Math.max(hard, holds[h][1]) : soft = Math.max(soft, holds[h][1]);
    height += l.h;
  });
  parts.push({ from, to: list.length });
  return { cols, list, parts, cut, head, width, index, limit };
}
function autoWidths(tools, sheet, lastC, digit) {
  const w = new Array(lastC + 1).fill(6), merged = new Set(sheet.merges.filter(m => m.c2 > m.c1).map(m => m.r1 + ',' + m.c1));
  for (const [r, row] of sheet.rows) for (const [c, cell] of row.cells) {
    if (merged.has(r + ',' + c) || !cell.v) continue;
    for (const s of cell.v.split('\n')) w[c] = Math.max(w[c], Math.min(45, textWidth(tools.styles[cell.s].pen, s) / digit + 1.5));
  }
  return w.map((v, c) => ({ from: c, to: c, w: v }));
}

function tableHtml(tools, sheet, plan, part, first) {
  const { styles } = tools, { cols, list, head } = plan;
  if (sheet.canvas) return '';
  const lines = list.slice(part.from, part.to), colAt = new Map(cols.map((c, i) => [c.c, i]));
  const spans = new Map();                 // 列,欄 -> 合併儲存格（null 表示被涵蓋）
  const low = lines[0]?.r ?? 0, high = lines.at(-1)?.r ?? 0;
  for (const m of sheet.merges) {
    if (m.r2 < low || m.r1 > high) continue;
    const rs = lines.filter(l => l.r >= m.r1 && l.r <= m.r2), cs = cols.filter(c => c.c >= m.c1 && c.c <= m.c2);
    if (!rs.length || !cs.length) continue;
    for (const l of rs) for (const c of cs) spans.set(l.r + ',' + c.c, null);
    spans.set(rs[0].r + ',' + cs[0].c, { ...m, rows: rs.length, cols: cs.length, w: cs.reduce((n, c) => n + c.w, 0), show: list[plan.index(m.r1)]?.r === rs[0].r });
  }
  part.sure = true;
  const tables = sheet.tables.filter(t => t.r1 <= high && t.r2 >= low).map(t => ({ ...t, look: tableLook(tools.book, t) })).filter(t => t.look);
  const out = [`<table class="${sheet.grid ? 'grid' : ''}" style="width:${plan.width}px"><colgroup><col style="width:${head}px">${cols.map(c => `<col style="width:${c.w}px">`).join('')}</colgroup>`];
  if (first) out.push(`<tr class="letters"><th></th>${cols.map(c => `<th data-n="${colName(c.c)}"></th>`).join('')}</tr>`);
  for (const { r, h } of lines) {
    const row = sheet.rows.get(r), cells = row?.cells;
    out.push(`<tr style="height:${h}px"><th data-n="${r + 1}"></th>`);
    for (let i = 0; i < cols.length; i++) {
      const { c } = cols[i], span = spans.get(r + ',' + c);
      if (span === null) continue;
      const cell = (span && span.show ? sheet.rows.get(span.r1)?.cells.get(span.c1) : span ? null : cells?.get(c)) ?? null;
      const s = cell?.s ?? sheet.rows.get(span?.r1)?.cells.get(span?.c1)?.s ?? row?.s ?? cols[i].s, look = styles[s] ?? styles[0];
      const css = [];
      let width = cols[i].w, attr = '', kind = `s${s}`;
      if (span) {
        width = span.w;
        attr += (span.cols > 1 ? ` colspan="${span.cols}"` : '') + (span.rows > 1 ? ` rowspan="${span.rows}"` : '');
        const far = styles[sheet.rows.get(span.r2)?.cells.get(span.c2)?.s]?.border ?? {};
        for (const side of ['right', 'bottom']) if (far[side] && !look.border[side]) css.push(borderCss(side, far[side]));
      }
      for (const t of tables) if (r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2) {
        const isHead = t.head && r === t.r1, isTotal = t.total && r > t.r2 - t.total;
        if (isHead) css.push(t.look.head);
        else if (isTotal) css.push(t.look.total);
        else if (t.stripes && !look.fill && (r - t.r1 - (t.head ? 1 : 0)) % 2 === 0) css.push(t.look.stripe);
        if (!isHead && (t.first && c === t.c1 || t.last && c === t.c2)) css.push('font-weight:700');
        if (t.look.line && !look.border.bottom && (!isHead || t.look.headLine)) css.push(`border-bottom:1px solid ${t.look.line}`);
      }
      let html = '';
      if (cell && cell.t && cell.v !== '' && !(cell.t === 'n' && cell.v === 0 && !sheet.zeros)) {
        // 文字超出欄寬時延伸到相鄰的空白儲存格
        const blank = k => k >= 0 && k < cols.length && !spans.has(r + ',' + cols[k].c) && !(cells?.get(cols[k].c)?.v ?? '').toString();
        const body = cellHtml(tools, cell, look, { width, span, css, room: () => { let n = width; for (let k = i + 1; blank(k); k++) n += cols[k].w; return n; }, leftRoom: () => { let n = 0; for (let k = i - 1; blank(k); k--) n += cols[k].w; return n; }, center: () => {
          // 「跨欄置中」：右側相同設定的空白儲存格一起計算
          let n = width; for (let k = i + 1; blank(k) && styles[cells?.get(cols[k].c)?.s]?.h === 'centerContinuous'; k++) n += cols[k].w; return n; } });
        html = body.html;
        if (!span && part.sure && !fits(tools, cell, look, width, h)) part.sure = false;
        kind += body.kind;
      }
      if (cell?.note) { kind += ' noted'; attr += ` title="${htmlText('批註：' + cell.note)}"`; }
      if (css.length) attr += ` style="${htmlText(css.join(';'))}"`;
      out.push(`<td class="${kind}"${attr}>${html}</td>`, html ? '\t' : '');
    }
    out.push('</tr>\n');
  }
  out.push('</table>');
  return out.join('');
}
function cellHtml(tools, cell, look, { width, span, css, room, leftRoom, center }) {
  let kind = '', html, plain = String(cell.v);
  if (cell.t === 'n') {
    if (!Number.isFinite(cell.v)) return { kind: ' n', html: '' };
    const general = /^general$/i.test(look.format), f = formatValue(tools.lib, look.format, cell.v, tools.book.date1904), size = s => textWidth(look.pen, s.replaceAll(FILL, ''));
    plain = f.text;
    if (f.color) css.push(`color:${/^[a-z]+$/i.test(f.color) ? f.color : '#' + String(f.color).replace('#', '')}`);
    if (!look.h) kind = ' n';
    if (!look.wrap && !look.turn) {
      let wide = plain.length * look.px * .62 > width - 4 ? size(plain) : 0;
      // 欄寬不足：一般格式減少小數位數，其他格式縮小字型，不讓數字被截斷而看錯
      if (general && wide > width - 4 && /\.\d/.test(plain) && !/E/.test(plain)) {
        for (let n = plain.split('.')[1].length - 1; n >= 0 && wide > width - 4; n--) { plain = String(+cell.v.toFixed(n)); wide = size(plain); }
      }
      if (wide > width - 4) css.push(`font-size:${Math.max(4, look.px * Math.max(8, width - 4) / wide).toFixed(1)}px`);
    }
    const at = plain.indexOf(FILL);
    html = at < 0 ? htmlText(plain) : `<div class="fill"><span>${htmlText(plain.slice(0, at))}</span><span>${htmlText(plain.slice(at + 1).replaceAll(FILL, ''))}</span></div>`;
    if (at >= 0) kind += ' spread';
  } else {
    if (cell.t !== 's' && !look.h) kind = ' b';
    const show = s => htmlText(look.wrap ? s : s.replace(/\n/g, ''));
    if (cell.t === 's') {
      // 文字也可能套用「;;;」（隱藏）或「@"元"」之類的格式
      const f = look.format.includes(';') || /@./.test(look.format) || /.@/.test(look.format) ? tools.lib.format(look.format, plain, { throws: false, nbsp: false, fillChar: '' }) : plain;
      html = cell.runs && f === plain ? cell.runs.map(r => (r.font ? `<span style="${htmlText(fontCss({ ...r.font, bold: !!r.font.bold, italic: !!r.font.italic }, { bold: !!look.font.bold, italic: !!look.font.italic }))}">${show(r.text)}</span>` : show(r.text))).join('') : show(f);
    } else html = show(plain);
    if (look.h === 'centerContinuous') { const w = center(); if (w > width) return { kind: ' spill', html: `<div style="width:${w - 4}px;overflow:hidden">${link(cell, html)}</div>` }; }
    if (cell.t === 's' && !look.wrap && !look.turn && !span && plain.length * look.px > width - 4 && look.h !== 'fill') {
      const wide = textWidth(look.pen, plain) + 6;
      if (wide > width) {
        if (look.shrink) css.push(`font-size:${Math.max(4, look.px * width / wide).toFixed(1)}px`);
        else if (!look.h || look.h === 'left') { const w = room(); if (w > width) { kind += ' spill'; html = `<div style="width:${w - 4}px;overflow:hidden">${link(cell, html)}</div>`; return { kind, html }; } }
        else if (/center|right/.test(look.h)) {
          const l = leftRoom(), side = look.h === 'right' ? Math.min(l, wide - width) : Math.min(l, room() - width, (wide - width) / 2);
          if (side > 0) { kind += ' spill'; html = `<div style="overflow:hidden;margin:0 ${look.h === 'right' ? 0 : -side}px 0 ${-side}px">${link(cell, html)}</div>`; return { kind, html }; }
        }
      }
    }
  }
  html = link(cell, html);
  if (look.turn) {
    const mode = look.turn === 255 ? 'stack' : look.turn > 90 ? (look.turn >= 135 ? 'down' : '') : look.turn >= 45 ? 'up' : '';
    if (mode) html = `<div class="turn ${mode}">${html}</div>`;
  }
  return { kind, html };
}
// 內容確定放得進列高
function fits(tools, cell, look, width, h) {
  const size = Math.max(look.px, ...(cell.runs ?? []).map(r => (r.font?.size ? fontPx(r.font) : 0)));
  const lines = !look.wrap ? 1 : String(cell.v).split('\n').reduce((n, s) => n + Math.max(1, Math.ceil(textWidth(look.pen, s) / Math.max(1, width - 12) + .3)), 0);
  return !look.turn && lines * size * 1.2 + 1 <= h;
}
function link(cell, html) {
  if (!cell.link) return html;
  // 只保留安全的網址、相對路徑與活頁簿內的位置
  const ok = /^(https?:|mailto:|#.)/i.test(cell.link) || !/^[a-z][a-z\d+.-]*:|^[\\/]{2}/i.test(cell.link);
  return ok ? `<a href="${htmlText(cell.link)}">${html}</a>` : html;
}

async function placeDrawings(tools, sheet, plan, part, box, cleanup) {
  const here = sheet.drawings.filter(d => {
    if (!d.from) return part === plan.parts[0];
    const i = plan.index(d.from.r);
    return i >= part.from && i < part.to;
  });
  if (!here.length) return;
  const layer = el('div', 'sheet-layer'), trs = [...box.querySelectorAll('tr:not(.letters)')], top = box.getBoundingClientRect().top;
  const table = box.querySelector('table'), headY = table ? table.getBoundingClientRect().top - top + (box.querySelector('.letters')?.offsetHeight ?? 0) : box.querySelector('.sheet-name')?.offsetHeight ?? 0, headX = table ? plan.head : 0;
  const lineAt = r => trs[Math.min(plan.index(r), part.to - 1) - part.from]?.getBoundingClientRect();
  const xAt = m => { const k = plan.cols.find(c => c.c >= m.c), w = k?.c === m.c ? k.w : 0; return headX + (k ? k.x : plan.width - plan.head) + Math.min(w, m.x ?? m.fx * w); };
  const yAt = m => { const b = lineAt(m.r); return b ? b.top - top + Math.min(b.height, m.y ?? m.fy * b.height) : headY; };
  box.append(layer);                       // 圖表要在頁面中才會繪製
  let right = 0, bottom = 0;
  for (const d of here) {
    const x = d.from ? xAt(d.from) : headX + d.x, y = d.from ? yAt(d.from) : headY + d.y;
    const w = d.to ? xAt(d.to) - x : d.w, h = d.to ? yAt(d.to) - y : d.h;
    if (w < 1 && h < 1) continue;          // 所在的欄列已隱藏
    const [W, H] = [Math.max(1, w), Math.max(1, h)], item = el('div', 'sheet-item');
    item.style.cssText = `left:${x}px;top:${y}px;width:${W}px;height:${H}px`;
    layer.append(item);
    if (d.image) { const img = el('img'); img.alt = d.alt; img.src = d.image; item.append(img); }
    else if (d.box) { item.classList.add('sheet-box'); item.textContent = d.box; }
    else {
      try {
        const shape = drawShape({ lib: tools.lib, book: tools.book, shape: d.shape, width: W, height: H, cleanup });
        item.append(shape.element);
        await shape.ready;
      } catch (e) { console.warn('圖案無法顯示', e); item.classList.add('sheet-box'); item.textContent = '（這個圖案無法顯示）'; }
    }
    right = Math.max(right, x + W);
    bottom = Math.max(bottom, y + H);
  }
  sanitizeOffice(layer);
  separateBlocks(layer);
  // 圖形超出表格時，把頁面撐大
  const now = box.getBoundingClientRect();
  if (right > now.width) box.style.width = Math.ceil(right + 4) + 'px';
  if (bottom > now.height) box.style.height = Math.ceil(bottom + 4) + 'px';
  await Promise.allSettled([...layer.querySelectorAll('img')].map(i => i.decode()));
}

/* ---------- 位置 ---------- */
// 連結「工作表!A1」、「工作表」或「A1」
function sheetDest(pdf, id) {
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(id), name = m ? m[1]?.replaceAll("''", "'") ?? m[2] : null;
  const at = cellRef((m ? m[3] : id).split(':')[0]);
  const same = p => p.sheet.name.toLowerCase() === (name ?? id).toLowerCase();
  let pages = pdf.pages.filter(same);
  if (!pages.length && !m && at) pages = pdf.pages.filter(p => p.sheet === pdf.pages[pageNow() - 1].sheet);
  if (!pages.length) return null;
  if (at) for (const p of pages) {
    const tr = [...p.el.querySelectorAll('tr:not(.letters)')].find(t => +t.firstChild.dataset.n > at.r);
    if (tr) return { ...placeOf(pdf, tr), x: p.cols.find(c => c.c >= at.c)?.x ?? 0 };
  }
  return { page: pdf.pages.indexOf(pages[0]), y: 0 };
}
// 文字所在的位置：「工作表「銷售」B12」
function sheetPlace(pdf, node) {
  const e = node.nodeType === 1 ? node : node.parentElement, page = pdf.pages[e.closest('.pdf-page')?.dataset.page - 1];
  if (!page) return '';
  const td = e.closest('td'), x = td ? td.offsetLeft - td.parentElement.firstChild.offsetWidth : 0;
  const col = td && page.cols.reduce((a, b) => (Math.abs(b.x - x) < Math.abs(a.x - x) ? b : a));
  return `工作表「${page.sheet.name}」` + (td ? colName(col.c) + td.parentElement.firstChild.dataset.n : '');
}

/* ---------- 固定在上方的欄名與凍結列 ---------- */
function sheetHead(pane) {
  const pdf = currentOf(pane)?.pdf, { main } = pane;
  let bar = main.querySelector(':scope > .sheet-head');
  if (!pdf?.sheet) { bar?.remove(); return; }
  if (!bar) { bar = el('div', 'sheet-head'); bar.setAttribute('aria-hidden', 'true'); bar.append(el('div')); main.prepend(bar); }
  const top = main.getBoundingClientRect().top, clip = bar.firstChild;
  const page = pdf.pages.findLast(p => p.el.getBoundingClientRect().top <= top), table = page?.first.querySelector('table');
  const own = page && pdf.pages.filter(p => p.sheet === page.sheet), letters = table?.querySelector('.letters');
  const scale = pdf.scale * PT, end = own?.at(-1).el.getBoundingClientRect().bottom;
  if (!letters || letters.getBoundingClientRect().top >= top || end < top + 60) { clip.hidden = true; return; }
  if (bar.page !== own[0]) {
    bar.page = own[0];
    const copy = table.cloneNode(false), keep = [];
    let h = letters.offsetHeight;
    for (const tr of table.rows) {
      if (tr === letters) continue;
      if (+tr.firstChild.dataset.n > page.sheet.frozen) break;
      keep.push(tr);
      h += tr.offsetHeight;
    }
    copy.append(table.querySelector('colgroup').cloneNode(true), letters.cloneNode(true));
    // 凍結的列太高時只留欄名，以免蓋住整個畫面
    if (h * scale < main.clientHeight / 2) copy.append(...keep.map(tr => tr.cloneNode(true)));
    for (const m of copy.querySelectorAll('mark')) m.replaceWith(...m.childNodes);
    const inner = el('div', page.first.className);
    inner.append(copy);
    const sheet = el('div', 'office-sheet');
    sheet.append(inner);
    clip.replaceChildren(sheet);
  }
  clip.hidden = false;
  const sheet = clip.firstChild;
  sheet.style.transform = `scale(${scale})`;
  sheet.style.marginLeft = page.el.getBoundingClientRect().left - main.getBoundingClientRect().left + 'px';
  clip.style.width = main.clientWidth + 'px';
  clip.style.height = sheet.firstChild.offsetHeight * scale + 'px';
}
// 捲到指定位置時，避開固定的欄名與凍結列
function sheetCover(pane = active) {
  const clip = pane.main.querySelector(':scope > .sheet-head > div');
  return clip && !clip.hidden ? clip.offsetHeight : 0;
}
for (const p of panes) {
  let queued = 0;
  const later = () => { queued ||= requestAnimationFrame(() => { queued = 0; sheetHead(p); }); };
  p.main.addEventListener('scroll', later);
  new ResizeObserver(later).observe(p.main);
}
