'use strict';
// Word、PowerPoint 與 Excel（解析見 sheet.js）：轉成固定大小的頁面，借用 pdf.js 的縮放、跳頁、圈畫與列印。
// 內容是一般 HTML 文字，因此搜尋、批改與摘錄不需另外處理。
const OFFICE = /\.(docx|docm|dotx|dotm|doc|dot|pptx|pptm|ppsx|ppsm|potx|ppt|pps|pot|xlsx|xlsm|xlsb|xltx|xltm|xls|xlt)$/i;
const WORD = /\.do[ct][xm]?$/i;
const PT = 72 / 96;                        // 頁面尺寸以 pt 記錄，內容以 px 排版
const A4 = { width: 11906, height: 16838, left: 1440, right: 1440, top: 1440, bottom: 1440 };   // twips
let officeLib = null;
let officeCount = 0;

function loadOfficeLib() {
  return officeLib ??= (async () => {
    const zipped = Uint8Array.from(atob($('office-lib').textContent.trim()), c => c.charCodeAt(0));
    const code = await new Response(new Blob([zipped]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
    return import(URL.createObjectURL(new Blob([code], { type: 'text/javascript' })));
  })().catch(e => { officeLib = null; throw e; });
}
const friendly = text => Object.assign(new Error(text), { friendly: text });

// 以檔案內容判斷格式，副檔名不一定正確（例如把 .docx 改名成 .doc）
function officeKind(lib, bytes, path) {
  const head = String.fromCharCode(...bytes.subarray(0, 8));
  const word = WORD.test(path), sheet = SHEET.test(path);
  if (head.startsWith('PK')) return sheet ? 'xlsx' : word ? 'docx' : 'pptx';
  if (head.startsWith('\xd0\xcf\x11\xe0')) {
    const cfb = lib.parseCFB(bytes.slice().buffer);
    const has = name => { try { return !!cfb.getStream(name); } catch { return false; } };
    if (has('/EncryptedPackage')) throw friendly('這份文件有密碼保護，請先在 Office 移除密碼再開啟');
    if (has('/WordDocument')) return 'doc';
    if (has('/PowerPoint Document')) return 'ppt';
    if (has('/Workbook')) return 'xls';
    throw friendly('這種舊格式無法開啟，請在 Office 另存成 .docx、.pptx 或 .xlsx');
  }
  if (head.startsWith('{\\rtf')) throw friendly('這個檔案其實是 RTF，請在 Word 另存成 .docx');
  if (sheet) {
    // 有些系統匯出的 .xls 其實是網頁表格或純文字
    const start = decode(bytes.slice(0, 2000).buffer);
    if (/urn:schemas-microsoft-com:office:spreadsheet/.test(start) && /<\?xml/.test(start)) throw friendly('這是 XML 試算表格式，請在 Excel 另存成 .xlsx');
    const wide = /^(\xff\xfe|\xfe\xff)/.test(head);
    if (/<(html|table|meta|!doctype)/i.test(start) || ((wide || !bytes.subarray(0, 2000).includes(0)) && /[\t,]/.test(start))) return 'table';
  }
  throw friendly('檔案內容不是 Word、PowerPoint 或 Excel 格式，或已損毀');
}

async function openOffice(file, path, { alive, quiet }) {
  const say = text => { if (!quiet) toast(text); };
  say(`讀取 ${WORD.test(path) ? 'Word' : SHEET.test(path) ? 'Excel' : 'PowerPoint'} 中…`);
  await new Promise(ok => setTimeout(ok, 30));           // 先讓提示顯示出來
  const [lib, buffer] = await Promise.all([loadOfficeLib(), file.arrayBuffer()]);
  const bytes = new Uint8Array(buffer);
  const kind = officeKind(lib, bytes, path);
  const cleanup = [];
  const pdf = {
    office: kind, pages: [], headings: [], scale: 1, body: document.createElement('div'),
    destroy() { for (const f of cleanup.splice(0)) f(); },
  };
  // 分頁需要實際量測，先放在畫面外排版
  const stage = el('div', 'doc pdf office office-stage');
  stage.style.setProperty('--total-scale-factor', 1 / PT);
  document.body.append(stage);
  try {
    if (/^(xlsx|xls|table)$/.test(kind)) {
      const { pages, rows } = await readSheets({ lib, bytes, kind, stage, cleanup, alive, say });
      if (alive()) {
        pdf.sheet = true;
        pdf.pages = pages;
        makeHeadings(pdf, rows.map(r => ({ ...r, at: { page: r.page, y: 0 } })));
        pdf.body.append(...pages.map(p => p.el));
      }
      if (!quiet) $('toast').hidden = true;
      return pdf;
    }
    const read = { docx: readDocx, doc: readDoc, pptx: readPptx, ppt: readPpt }[kind];
    // 回傳 { sheets: [元素], rows: [{ el | page, title, level }] }
    const { sheets, rows } = await read({ lib, bytes, stage, cleanup, alive, say });
    if (alive()) {
      pdf.pages = sheets.map((s, i) => officePage(s, i));
      stage.replaceChildren(...pdf.pages.map(p => p.el));
      sanitizeOffice(stage);
      separateBlocks(stage);
      const places = rows.map(r => ({ title: r.title, level: r.level, at: r.el ? placeOf(pdf, r.el) : { page: r.page, y: 0 } })).filter(r => r.at);
      makeHeadings(pdf, places.length ? places : pageRows(pdf));
      pdf.body.append(...stage.childNodes);
    }
    if (!quiet) $('toast').hidden = true;
    return pdf;
  } catch (e) {
    pdf.destroy();
    if (/encrypt|password/i.test(`${e.code} ${e.message}`)) throw friendly('這份文件有密碼保護，請先在 Office 移除密碼再開啟');
    throw e;
  } finally { stage.remove(); }
}

function officePage(sheet, i, r = sheet.getBoundingClientRect()) {
  const width = r.width * PT, height = r.height * PT;
  const box = el('div', 'pdf-page office-page'), inner = el('div', 'office-sheet');
  box.dataset.page = i + 1;
  box.style.width = `calc(var(--total-scale-factor) * ${width}px)`;
  box.style.height = `calc(var(--total-scale-factor) * ${height}px)`;
  inner.style.width = r.width + 'px';
  inner.style.height = r.height + 'px';
  inner.append(sheet);
  box.append(inner);
  return { el: box, width, height };
}
// 元素所在的頁與頁內比例
function placeOf(pdf, e) {
  const box = e.closest('.pdf-page'), page = pdf.pages.findIndex(p => p.el === box);
  if (page < 0) return null;
  const a = box.getBoundingClientRect(), b = e.getBoundingClientRect();
  return { page, y: Math.min(1, Math.max(0, (b.top - a.top) / a.height)) };
}
function officeDest(pdf, id) {
  if (pdf.sheet) return sheetDest(pdf, id);
  const target = pdf.pages.map(p => p.el.querySelector(`[data-bookmark="${CSS.escape(id)}"]`)).find(Boolean);
  return target ? placeOf(pdf, target) : null;
}

/* ---------- 整理內容 ---------- */
function sanitizeOffice(root) {
  for (const e of root.querySelectorAll('script, iframe, object, embed, link, meta, base, form, video, audio')) {
    const poster = e.getAttribute('poster');
    const img = /^(blob|data):/.test(poster ?? '') ? el('img') : null;
    if (img) { img.src = poster; img.style.cssText = 'width:100%;height:100%;object-fit:contain'; }
    img ? e.replaceWith(img) : e.remove();
  }
  for (const e of root.querySelectorAll('*')) {
    for (const { name } of [...e.attributes]) if (/^on/i.test(name)) e.removeAttribute(name);
    // 書籤改名，避免與介面的 id 衝突；圖形內的 id 供填色參照，保留
    if (e.id && !e.closest('svg')) { e.dataset.bookmark = e.id; e.removeAttribute('id'); }
    if (e.localName === 'a') {
      const href = e.getAttribute('href') ?? e.getAttribute('xlink:href') ?? '';
      e.removeAttribute('xlink:href');
      if (/^(https?:|mailto:|tel:|#.)/i.test(href)) e.setAttribute('href', href);
      else if (href && !/^[a-z][a-z\d+.-]*:|^[\\/]{2}/i.test(href)) e.setAttribute('href', href);   // 相對路徑
      else e.removeAttribute('href');
    }
    // 不連網載入文件中連結的圖片
    if (e.localName === 'img' && !/^(blob|data):/.test(e.getAttribute('src') ?? '')) e.removeAttribute('src');
    if (e.localName === 'image' && !/^(blob:|data:|$)/.test(e.getAttribute('href') ?? e.getAttribute('xlink:href') ?? '')) e.remove();
  }
}
function separateBlocks(root) {
  // 段落之間補上換行字元，搜尋與摘錄時前後段才不會黏在一起
  const inline = /^(span|a|b|i|u|s|em|strong|sub|sup|ins|del|mark|font|code|small)$/i;
  const blocks = new Set(), walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  while (walk.nextNode()) {
    let e = walk.currentNode.parentElement;
    if (e.namespaceURI !== root.namespaceURI) continue;
    while (inline.test(e.localName)) e = e.parentElement;
    blocks.add(e);
  }
  for (const e of blocks) if (!/flex|grid|table$|row/.test(getComputedStyle(e).display)) e.append('\n');
}
// 舊式向量圖 (EMF/WMF) 瀏覽器不支援，轉成 SVG
function metafile(lib, bytes) {
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes.length < 44) return null;
  const mime = v.getUint32(0, true) === 1 && v.getUint32(40, true) === 0x464d4520 ? 'image/emf'
    : v.getUint32(0, true) === 0x9ac6cdd7 || (v.getUint16(0, true) <= 2 && v.getUint16(2, true) === 9) ? 'image/wmf' : '';
  try { return mime && lib.convertMetafileToSvg(mime, bytes) || null; } catch (e) { console.warn('向量圖無法轉換', e); return null; }
}

/* ---------- 分頁 ---------- */
// Word 檔不一定記錄分頁位置；內容超出一頁時，依紙張高度切開（表格以列為單位）
function splitSheet(sheet, limit) {
  const box = sheet.getBoundingClientRect();
  const parts = [...sheet.children].filter(e => e.localName === 'article');
  // 與 Word 的字型、行高略有出入時，寧可讓頁面稍長，也不多切出一小頁
  if (!parts.length || box.height <= limit * 1.12 || parts.some(p => +p.style.columnCount > 1)) return [sheet];
  const last = parts.at(-1).getBoundingClientRect();
  const room = limit - (parts[0].getBoundingClientRect().top - box.top) - (box.bottom - Math.max(last.bottom, last.top));
  if (room < 100) return [sheet];
  const items = [];
  for (const part of parts) for (const node of [...part.childNodes]) {
    if (node.nodeType !== 1) { if (node.data?.trim()) items.push({ part, node, top: NaN, bottom: NaN }); continue; }
    const rows = node.localName === 'table' ? [...node.rows].filter(r => r.closest('table') === node) : [];
    if (rows.length < 2) {
      const r = node.getBoundingClientRect();
      items.push({ part, node, top: r.top, bottom: r.bottom, keep: node.matches(HEADING) });
      continue;
    }
    let spanned = 0;                       // 跨列儲存格涵蓋的列不切開
    rows.forEach((row, i) => {
      const r = row.getBoundingClientRect();
      items.push({ part, node, row, top: r.top, bottom: r.bottom, stuck: i < spanned });
      for (const c of row.cells) spanned = Math.max(spanned, i + c.rowSpan);
    });
  }
  const groups = [[]];
  let start = items.find(i => i.top === i.top)?.top ?? 0;
  for (const it of items) {
    const now = groups.at(-1);
    if (now.length && it.bottom - start > room && !it.stuck) {
      const next = [];
      while (now.length > 1 && now.at(-1).keep) next.unshift(now.pop());   // 標題跟著下一段走
      start = (next[0] ?? it).top;
      groups.push(next);
    }
    groups.at(-1).push(it);
  }
  const out = [sheet];
  for (const group of groups.slice(1)) {
    const next = sheet.cloneNode(false);
    for (const e of sheet.children) if (e.localName === 'header' || e.localName === 'footer') next.append(e.cloneNode(true));
    let part, from, table;
    for (const it of group) {
      if (it.part !== from) {
        from = it.part;
        table = null;
        part = it.part.cloneNode(false);
        const foot = next.querySelector(':scope > footer');
        foot ? foot.before(part) : next.append(part);
      }
      if (!it.row) { part.append(it.node); continue; }
      if (table?.from !== it.node) {
        table = { from: it.node, el: it.node.cloneNode(false) };
        const cols = it.node.querySelector(':scope > colgroup');
        if (cols) table.el.append(cols.cloneNode(true));
        part.append(table.el);
      }
      table.el.append(it.row);
    }
    out.at(-1).after(next);
    out.push(next);
  }
  // 註腳留在內容的最後一頁
  const foot = out.at(-1).querySelector(':scope > footer');
  for (const e of [...sheet.children]) {
    if (out.length > 1 && !/^(header|footer|article)$/.test(e.localName)) foot ? foot.before(e) : out.at(-1).append(e);
  }
  for (const t of sheet.querySelectorAll('article > table')) if (!t.rows.length) t.remove();
  return out;
}
const HEADING = '[data-outline]';
const titleText = e => e.textContent.replace(/\s+/g, ' ').trim();
const headingRows = sheets => sheets.flatMap(s => [...s.querySelectorAll(`article ${HEADING}`)])
  .map(e => ({ el: e, title: titleText(e), level: +e.dataset.outline })).filter(r => r.title);

/* ---------- .docx ---------- */
const PAGE_NO = '\ue000', PAGE_ALL = '\ue001';           // 頁碼欄位的暫代字元，分頁後才填入
async function readDocx({ lib, bytes, stage, cleanup, alive }) {
  const name = 'dx' + ++officeCount;
  const options = {
    className: name, useBase64URL: true, ignoreLastRenderedPageBreak: false, renderAltChunks: false, experimental: true,
  };
  const doc = await lib.parseDocx(new Blob([bytes]), options);
  if (!doc.documentPart?.body) throw friendly('這份 Word 檔缺少內文，可能已損毀');
  placeBreaks(doc);
  for (const part of doc.parts) if (/^(header|footer)$/.test(part.rootElement?.type)) markPageNumbers(part.rootElement);
  const nodes = await lib.renderDocx(doc, options);
  for (const style of nodes.filter(n => n.localName === 'style')) {
    document.head.append(style);
    cleanup.push(() => style.remove());
    const { sheet } = style;
    for (let i = sheet.cssRules.length - 1; i >= 0; i--) {
      const rule = sheet.cssRules[i], s = rule.selectorText;
      // 只留下針對這份文件的規則，並去掉函式庫自己的灰底外框
      if (s === undefined ? rule.type !== CSSRule.FONT_FACE_RULE
        : !s.split(',').every(x => x.includes(name)) || (s.includes(name + '-wrapper') && /padding|margin/.test(rule.cssText))) sheet.deleteRule(i);
    }
  }
  const wrap = nodes.find(n => n.localName === 'div');
  // 清單編號以 CSS 計數器跨頁累計，計數起點要放在所有頁的共同上層
  const root = [...document.styleSheets].flatMap(s => s.ownerNode && nodes.includes(s.ownerNode) ? [...s.cssRules] : [])
    .filter(r => r.selectorText === `.${name}-wrapper`);
  for (const r of root) r.selectorText = `:is(.pane .doc, .office-stage):has(> .pdf-page .${name}), .office-stage .${name}-wrapper`;
  stage.append(wrap);
  for (const img of wrap.querySelectorAll('img')) {
    const m = /^data:([^,]*);base64,/.exec(img.src);
    if (!m || /png|jpe?g|gif|svg|webp|bmp/i.test(m[1])) continue;
    const svg = metafile(lib, Uint8Array.from(atob(img.src.slice(m[0].length)), c => c.charCodeAt(0)));
    if (svg) img.src = svg.dataUrl;
  }
  await Promise.allSettled([document.fonts.ready, ...[...wrap.querySelectorAll('img')].map(i => i.decode())]);
  if (!alive()) return { sheets: [], rows: [] };
  const levels = outlineLevels(doc);
  for (const p of wrap.querySelectorAll('article p')) {
    const level = [...p.classList].map(c => levels.get(c)).find(Boolean);
    if (level) p.dataset.outline = level;
  }
  const sheets = [...wrap.children].flatMap(s => splitSheet(s, parseFloat(s.style.minHeight) / PT || Infinity));
  sheets.forEach((s, i) => {
    const w = document.createTreeWalker(s, NodeFilter.SHOW_TEXT);
    while (w.nextNode()) {
      const t = w.currentNode;
      if (/[\ue000\ue001]/.test(t.data)) t.data = t.data.replaceAll(PAGE_NO, i + 1).replaceAll(PAGE_ALL, sheets.length);
    }
  });
  return { sheets, rows: headingRows(sheets) };
}
// 樣式的大綱層級（可繼承）：CSS 類別 -> 1–6
function outlineLevels(doc) {
  const list = doc.stylesPart?.styles ?? [], byId = new Map(list.map(s => [s.id, s])), out = new Map();
  for (const s of list) {
    let level;
    for (let x = s, n = 0; x && level == null && n < 20; x = byId.get(x.basedOn), n++) level = x.paragraphProps?.outlineLevel;
    if (level >= 0 && level < 6 && s.cssName) out.set(s.cssName, level + 1);
  }
  return out;
}
// 把段落中的分頁（手動分頁與 Word 上次排版的分頁）改成「這一段之前換頁」：
// 函式庫直接切開段落時，清單編號會重複計算，手動分頁後也會多出空白頁
function placeBreaks(doc) {
  const { body } = doc.documentPart;
  const isBreak = e => e.type === 'break' && (e.break === 'page' || e.break === 'lastRenderedPageBreak');
  const hasContent = p => p.children?.some(r => r.children ? hasContent(r) : !/^(bookmark|comment)/.test(r.type));
  const out = [];
  let turn = false, section = null;        // turn：下一段要換到新頁
  const sections = [...body.children.filter(e => e.sectionProps).map(e => e.sectionProps), body.props ?? {}];
  for (const e of body.children) {
    if (e.type !== 'paragraph') {
      if (turn) { out.push({ type: 'paragraph', children: [], cssStyle: { 'line-height': '0', 'min-height': '0', margin: '0' }, pageBreakBefore: true }); turn = false; }
      out.push(e);
      continue;
    }
    const pieces = [[]];
    const kinds = [];
    for (const run of e.children ?? []) {
      if (!run.children?.some(isBreak)) { pieces.at(-1).push(run); continue; }
      let part = [];
      for (const c of run.children) {
        if (!isBreak(c)) { part.push(c); continue; }
        if (part.length) pieces.at(-1).push({ ...run, children: part });
        part = [];
        pieces.push([]);
        kinds.push(c.break);
      }
      if (part.length) pieces.at(-1).push({ ...run, children: part });
    }
    let first = true, placed = false;
    pieces.forEach((children, i) => {
      if (i) turn ||= kinds[i - 1] === 'page' || hasContent({ children: pieces.slice(0, i).flat() }) || out.length > 0;
      const end = i === pieces.length - 1;
      if (!hasContent({ children }) && !(end && !placed)) return;
      const p = { ...e, children, sectionProps: end ? e.sectionProps : undefined };
      if (!first) Object.assign(p, { numbering: null, cssStyle: { ...e.cssStyle, 'text-indent': '0', 'margin-top': '0' } });
      if (turn && !(end && !hasContent({ children }))) { p.pageBreakBefore = true; turn = false; }
      first = false;
      placed = true;
      out.push(p);
    });
    if (e.sectionProps) {
      section = sections[sections.indexOf(e.sectionProps) + 1];
      if (section?.type !== 'continuous') turn = true;
      else if (out.at(-1) && !out.at(-1).sectionProps) out.at(-1).sectionProps = e.sectionProps;
    }
  }
  if (out.length) out[0].pageBreakBefore = false;
  body.children = out;
}
// 頁首頁尾的 PAGE、NUMPAGES 欄位：檔案裡只存了最後一次的數字，改放暫代字元
function markPageNumbers(root) {
  let code = '', on = '', done = false;
  const visit = e => {
    if (e.type === 'complexField') {
      if (e.charType === 'begin') { code = ''; on = ''; done = false; }
      if (e.charType === 'separate') on = /^\s*PAGE\b/i.test(code) ? PAGE_NO : /^\s*(NUM|SECTION)PAGES\b/i.test(code) ? PAGE_ALL : '';
      if (e.charType === 'end') on = '';
    } else if (e.type === 'instruction') code += e.text;
    else if (e.type === 'text' && on) { e.text = done ? '' : on; done = true; }
    e.children?.forEach(visit);
  };
  visit(root);
}

/* ---------- .doc ---------- */
async function readDoc({ lib, bytes, stage }) {
  const doc = lib.parseDoc(bytes.slice().buffer, { includePageGeometry: true });
  try { numberParagraphs(doc, docLists(lib, bytes)); } catch (e) { console.warn('清單編號無法讀取', e); }
  // 函式庫不輸出轉換後的向量圖，先給代號，產生內容後再換回
  const vectors = doc.assets.filter(a => a.meta?.vectorConverted && a.dataUrl);
  vectors.forEach((a, i) => { a.sourceUrl = `https://vector.invalid/${i}`; });
  const marks = (doc.pageSections ?? []).filter(s => s.section?.pageWidthTwips);
  if (!marks.length || marks[0].blockIndex > 0) marks.unshift({ blockIndex: 0, section: marks[0]?.section ?? {} });
  const sheets = [];
  marks.forEach(({ blockIndex, section }, i) => {
    const m = section.marginsTwips ?? {}, px = n => Math.abs(n) / 15 + 'px';
    const make = () => {
      const s = el('section', 'msdoc-root');
      s.style.cssText = `width:${px(section.pageWidthTwips || A4.width)};min-height:${px(section.pageHeightTwips || A4.height)};`
        + `padding:${['top', 'right', 'bottom', 'left'].map(k => px(m[k] ?? A4[k])).join(' ')}`;
      s.append(document.createElement('article'));
      stage.append(s);
      sheets.push(s);
      return s.firstChild;
    };
    const { html } = lib.renderDoc({ ...doc, textboxLayout: undefined, pageSections: undefined, blocks: doc.blocks.slice(blockIndex, marks[i + 1]?.blockIndex) }, { externalLinkPolicy: 'allow', externalResourcePolicy: 'allow' });
    const parsed = new DOMParser().parseFromString(DOMPurify.sanitize(html, { FORBID_TAGS: ['style', 'form'], ADD_DATA_URI_TAGS: ['a'] }), 'text/html').body;
    for (const img of parsed.querySelectorAll('img[src^="https://vector.invalid/"]')) img.src = vectors[img.src.split('/').pop()].dataUrl;
    sanitizeOffice(parsed);               // 放進頁面之前先去掉連網的圖片
    let to = section.breakKind === 0 && sheets.length ? sheets.at(-1).firstChild : make();   // 0：接續本頁
    for (const node of [...parsed.childNodes]) {
      const cut = node.querySelector?.('.msdoc-page-break');
      if (node.style?.breakBefore === 'page' && to.childNodes.length) to = make();
      if (!cut) { to.append(node); continue; }
      // 分頁符號之後的文字移到下一頁
      const r = document.createRange();
      r.setStartBefore(node);
      r.setEndBefore(cut);
      const before = r.extractContents();
      cut.remove();
      if (before.textContent.trim() || before.querySelector('img')) to.append(before);
      to = make();
      if (node.textContent.trim() || node.querySelector('img')) to.append(node);
    }
  });
  for (const h of stage.querySelectorAll('[class*="msdoc-style-heading-"]')) {
    const level = +/msdoc-style-heading-(\d)/.exec(h.className)?.[1];
    if (level && level < 7) h.dataset.outline = level;
  }
  await Promise.allSettled([...stage.querySelectorAll('img')].map(i => i.decode()));
  const filled = sheets.filter(s => s.textContent.trim() || s.querySelector('img'));
  for (const s of sheets) if (!filled.includes(s)) s.remove();
  const pages = (filled.length ? filled : sheets.slice(0, 1)).flatMap(s => {
    if (!s.isConnected) stage.append(s);
    return splitSheet(s, parseFloat(s.style.minHeight));
  });
  return { sheets: pages, rows: headingRows(pages) };
}

// 清單定義（[MS-DOC] PlfLst、PlfLfo）：ilfo -> { id, levels, starts }
function docLists(lib, bytes) {
  const cfb = lib.parseCFB(bytes.slice().buffer), fib = lib.parseFib(cfb.getStream('/WordDocument'));
  const table = cfb.getStream(fib.base.fWhichTblStm ? '/1Table' : '/0Table');
  const v = new DataView(table.buffer, table.byteOffset, table.byteLength);
  const pairs = fib.fibRgFcLcb._pairs, lists = [], lfos = [];
  if (!pairs[73]?.lcb || !pairs[74]?.lcb) return lfos;
  const level = at => {
    const papx = v.getUint8(at + 25), chpx = v.getUint8(at + 24), text = at + 28 + papx + chpx, n = v.getUint16(text, true);
    let s = '';
    for (let i = 0; i < n; i++) s += String.fromCharCode(v.getUint16(text + 2 + i * 2, true));
    return { start: v.getInt32(at, true), format: v.getUint8(at + 4), legal: !!(v.getUint8(at + 5) & 4), text: s, end: text + 2 + n * 2 };
  };
  let at = pairs[73].fc, count = v.getInt16(at, true);
  for (let i = 0; i < count; i++) lists.push({ id: v.getInt32(at + 2 + i * 28, true), simple: v.getUint8(at + 2 + i * 28 + 26) & 1, levels: [] });
  at = pairs[73].fc + pairs[73].lcb;
  for (const l of lists) for (let i = 0; i < (l.simple ? 1 : 9); i++) { const x = level(at); l.levels.push(x); at = x.end; }
  at = pairs[74].fc;
  count = v.getInt32(at, true);
  for (let i = 0; i < count; i++) {
    const list = lists.find(l => l.id === v.getInt32(at + 4 + i * 16, true));
    lfos.push({ id: list?.id, levels: [...list?.levels ?? []], starts: [], count: v.getUint8(at + 4 + i * 16 + 12) });
  }
  at += 4 + count * 16;
  for (const lfo of lfos) {
    at += 4;
    for (let i = 0; i < lfo.count; i++) {
      const start = v.getInt32(at, true), flags = v.getUint32(at + 4, true), n = flags & 15;
      at += 8;
      if (flags & 32) { const x = level(at); lfo.levels[n] = x; lfo.starts[n] = x.start; at = x.end; } else if (flags & 16) lfo.starts[n] = start;
    }
  }
  return lfos;
}
const CJK_DIGITS = '〇一二三四五六七八九', CJK_LEGAL = '零壹貳參肆伍陸柒捌玖';
function cjkNumber(n, legal) {
  if (n < 1 || n > 9999) return String(n);
  const digits = legal ? CJK_LEGAL : '零' + CJK_DIGITS.slice(1), units = legal ? ['', '拾', '佰', '仟'] : ['', '十', '百', '千'];
  let out = '', gapped = false;
  for (let i = 3; i >= 0; i--) {
    const d = Math.floor(n / 10 ** i) % 10;
    if (!d) { gapped = !!out; continue; }
    if (gapped) out += digits[0];
    gapped = false;
    out += (d === 1 && i === 1 && !out && !legal ? '' : digits[d]) + units[i];
  }
  return out;
}
function listNumber(n, format) {
  const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
  const roman = () => [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']]
    .reduce((s, [v, r]) => { while (n >= v) { s += r; n -= v; } return s; }, '');
  const alpha = () => letters[(n - 1) % 26].repeat(Math.ceil(n / 26));
  switch (format) {
    case 1: return roman();
    case 2: return roman().toLowerCase();
    case 3: return alpha();
    case 4: return alpha().toLowerCase();
    case 14: case 19: return String(n).replace(/\d/g, d => String.fromCharCode(0xff10 + +d));
    case 18: case 28: return n >= 1 && n <= 20 ? String.fromCharCode(0x245f + n) : String(n);
    case 22: return String(n).padStart(2, '0');
    case 26: return n >= 1 && n <= 20 ? String.fromCharCode(0x2487 + n) : n + '.';
    case 27: return n >= 1 && n <= 20 ? String.fromCharCode(0x2473 + n) : `(${n})`;
    case 29: return n >= 1 && n <= 10 ? String.fromCharCode(0x327f + n) : cjkNumber(n);
    case 30: return '甲乙丙丁戊己庚辛壬癸'[n - 1] ?? String(n);
    case 31: return '子丑寅卯辰巳午未申酉戌亥'[n - 1] ?? String(n);
    case 10: case 17: case 36: return String(n).replace(/\d/g, d => CJK_DIGITS[d]);
    case 11: case 33: case 35: case 37: case 39: return cjkNumber(n);
    case 16: case 34: case 38: return cjkNumber(n, true);
    case 255: return '';
    default: return String(n);
  }
}
function numberParagraphs(doc, lfos) {
  const counters = new Map(), seen = new Set();
  const visit = blocks => {
    for (const b of blocks ?? []) {
      if (b.type === 'table') { for (const r of b.rows) for (const c of r.cells) visit(c.blocks ?? c.paragraphs); continue; }
      const { listId, listLevel = 0 } = b.paraState ?? {}, lfo = lfos[listId - 1], level = lfo?.levels[listLevel];
      if (b.type !== 'paragraph' || !level || !b.text?.trim()) continue;
      let mark = '•';
      if (level.format !== 23) {
        if (!counters.has(lfo.id)) counters.set(lfo.id, []);
        const now = counters.get(lfo.id), key = listId + ':' + listLevel;
        const first = lfo.starts[listLevel] !== undefined && !seen.has(key);
        seen.add(key);
        now[listLevel] = first ? lfo.starts[listLevel] : now[listLevel] === undefined ? level.start : now[listLevel] + 1;
        now.length = listLevel + 1;
        mark = [...level.text].map(c => {
          const i = c.charCodeAt(0);
          if (i > 8) return c;
          return listNumber(now[i] ??= lfo.starts[i] ?? lfo.levels[i]?.start ?? 1, level.legal ? 0 : lfo.levels[i]?.format);
        }).join('');
      } else if (level.text && !/[\ue000-\uf8ff]/.test(level.text)) mark = level.text;
      if (mark) b.inlines.unshift({ type: 'text', text: mark + '\u00a0\u00a0', style: b.inlines.find(x => x.type === 'text')?.style ?? {} });
    }
  };
  visit(doc.blocks);
}

/* ---------- PowerPoint ---------- */
const slideRow = (title, page) => ({ page, level: 1, title: `${page + 1}. ${title.replace(/\s+/g, ' ').trim() || '（無標題）'}` });
const pause = () => new Promise(ok => setTimeout(ok));

async function readPptx({ lib, bytes, stage, cleanup, alive, say }) {
  const files = await lib.parseZip(bytes.slice().buffer, lib.ZIP_LIMITS);
  // 舊式向量圖先轉成 SVG，並把各頁的參照改到新檔名
  const moved = [];
  for (const [path, data] of [...files.media]) {
    const svg = /\.[ew]mf$/i.test(path) && metafile(lib, data);
    if (!svg) continue;
    files.media.set(path + '.svg', svg.bytes);
    moved.push(path.split('/').pop());
  }
  if (moved.length) for (const rels of [files.slideRels, files.slideLayoutRels, files.slideMasterRels]) for (const [key, xml] of rels) {
    rels.set(key, moved.reduce((s, name) => s.replaceAll(`/${name}"`, `/${name}.svg"`), xml));
  }
  const deck = lib.buildPresentation(files), urls = new Map(), rows = [], sheets = [];
  cleanup.push(() => { for (const u of urls.values()) if (/^blob:/.test(u)) URL.revokeObjectURL(u); });
  for (const [i, slide] of deck.slides.entries()) {
    if (!alive()) break;
    if (i % 5 === 0) { say(`讀取 PowerPoint 中… ${i + 1} / ${deck.slides.length} 頁`); await pause(); }
    const handle = lib.renderPptxSlide(deck, slide, {
      mediaUrlCache: urls, externalMedia: 'block', pdfjs: false,
      onNodeError: (id, e) => console.warn(`第 ${i + 1} 頁有物件無法顯示`, e),
      onNavigate: ({ slideIndex, url }) => {
        if (slideIndex !== undefined) goPage(slideIndex + 1);
        else if (/^(https?|mailto):/i.test(url)) open(url, '_blank', 'noopener,noreferrer');
      },
    });
    cleanup.push(() => handle.dispose());
    stage.append(handle.element);
    await handle.ready;
    // 沒有指定中文字型時，函式庫會退回簡體字型，改以正黑體優先
    for (const e of handle.element.querySelectorAll('[style*="sans-serif"]')) {
      if (/sans-serif, .*(等线|DengXian)/.test(e.style.fontFamily)) e.style.fontFamily = e.style.fontFamily.replace('sans-serif, ', 'sans-serif, "Microsoft JhengHei", ');
    }
    const title = slide.nodes.find(n => /^(title|ctrTitle)$/.test(n.placeholder?.type));
    rows.push(slideRow(title?.textBody?.paragraphs.map(p => p.runs.map(r => r.text).join('')).join(' ') ?? '', i));
    sheets.push(handle.element);
  }
  if (!deck.slides.length) throw friendly('這份簡報沒有投影片');
  return { sheets, rows };
}

async function readPpt({ lib, bytes, stage, alive, say }) {
  const deck = lib.parsePpt(bytes), rows = [], sheets = [];
  if (!deck.slides.length) throw friendly('這份簡報沒有投影片');
  const find = (shapes, test) => { for (const s of shapes ?? []) { const hit = test(s) ? s : find(s.children, test); if (hit) return hit; } };
  for (const [i, slide] of deck.slides.entries()) {
    if (!alive()) break;
    if (i % 5 === 0) { say(`讀取 PowerPoint 中… ${i + 1} / ${deck.slides.length} 頁`); await pause(); }
    const sheet = el('div', 'ppt-slide');
    sheet.style.cssText = `width:${deck.size.width}px;height:${deck.size.height}px`;
    // DOMPurify 會移除 foreignObject 內的文字，因此改用 sanitizeOffice，並在放進頁面之前過濾
    const parsed = new DOMParser().parseFromString(lib.renderPptSlide(deck, i).html, 'text/html').body;
    sanitizeOffice(parsed);
    sheet.append(...parsed.childNodes);
    stage.append(sheet);
    const title = find(slide.shapes, s => [13, 15, 17].includes(s.placeholder?.type));
    rows.push(slideRow(title?.text?.paragraphs.map(p => p.runs.map(r => r.text).join('')).join(' ') ?? '', i));
    sheets.push(sheet);
  }
  return { sheets, rows };
}
