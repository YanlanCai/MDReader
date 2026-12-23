'use strict';
// 批改：以「引文＋前後文」定位，另存於 localStorage，不修改原始 .md
const TYPES = { mark: '標記', delete: '刪除', replace: '替換', note: '註解' };
const CONTEXT = 32;
const emptyAnn = key => ({ key, items: [], summary: '', drawings: [] });
let ann = emptyAnn('');
let positions = new Map();   // id -> 起始位置；原文找不到時沒有紀錄
let editing = null;          // { id, isNew }
let pending = null;          // 目前選取範圍 { start, end, text }

/* ---------- 儲存 ---------- */
const defaultKey = entry => (entry.root ? `${entry.root.key}/${entry.path}` : `file:${entry.path}`);
const clean = v => (typeof v === 'string' ? v : '');
function normalize(data) {
  const items = Array.isArray(data?.items) ? data.items : [];
  return {
    summary: clean(data?.summary),
    drawings: normalizeDrawings(data?.drawings),
    items: items.filter(a => a && Object.hasOwn(TYPES, a.type) && clean(a.quote) && clean(a.id)).map(a => ({
      id: a.id, type: a.type, quote: a.quote, prefix: clean(a.prefix), suffix: clean(a.suffix),
      start: Number(a.start) || 0, replacement: clean(a.replacement), comment: clean(a.comment),
    })),
  };
}
const annKey = entry => entry.noteKey ?? defaultKey(entry);
const noteCount = a => a.items.length + a.drawings.length + (a.summary ? 1 : 0);
function readAnn(key) {
  try { return { key, ...normalize(JSON.parse(localStorage.getItem('mdreader.ann.' + key))) }; }
  catch { return emptyAnn(key); }
}
let syncTimer;
function saveAnn() {
  if (!ann.key) return;
  const items = ann.items.filter(a => !(editing?.isNew && editing.id === a.id));
  try {
    if (items.length || ann.summary || ann.drawings.length) {
      localStorage.setItem('mdreader.ann.' + ann.key, JSON.stringify({ items, summary: ann.summary, drawings: ann.drawings }));
    } else localStorage.removeItem('mdreader.ann.' + ann.key);
  } catch { 
    $('save-state').textContent = '無法儲存，請匯出保留';
    toast('批改無法儲存，請先匯出以免遺失');
    return;
  }
  $('save-state').textContent = `已自動儲存 ${new Date().toLocaleTimeString('zh-TW', { hour: '2-digit', minute: '2-digit' })}`;
  registerNotes(ann);
  // 兩欄開著同一份文件時共用同一個 ann，另一欄稍後重繪
  const other = otherPane(active);
  if (annOf(other) === ann) {
    clearTimeout(syncTimer);
    syncTimer = setTimeout(() => { if (currentOf(other)) withPane(other, paintMarks); }, 120);
  }
}

/* ---------- 定位 ---------- */
function textNodes() {
  const skip = '[data-copy], .missing, .diagram';
  const w = document.createTreeWalker($('doc'), NodeFilter.SHOW_TEXT, $('doc').querySelector(skip) && (n =>
    n.parentElement.closest(skip) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT));
  const out = [];
  let pos = 0;
  while (w.nextNode()) {
    out.push({ node: w.currentNode, start: pos });
    pos += w.currentNode.length;
  }
  return out;
}
const docText = () => textNodes().map(t => t.node.data).join('');

function locate(text, a) {
  const at = i => text.startsWith(a.quote, i);
  const score = i => {
    let n = 0;
    while (n < a.prefix.length && text[i - 1 - n] === a.prefix[a.prefix.length - 1 - n]) n++;
    let m = 0;
    while (m < a.suffix.length && text[i + a.quote.length + m] === a.suffix[m]) m++;
    return n + m;
  };
  const full = a.prefix.length + a.suffix.length;
  if (at(a.start) && score(a.start) === full) return a.start;
  let best = -1, bestScore = -1;
  for (let i = text.indexOf(a.quote); i >= 0; i = text.indexOf(a.quote, i + 1)) {
    const s = score(i);
    if (s > bestScore || (s === bestScore && Math.abs(i - a.start) < Math.abs(best - a.start))) { best = i; bestScore = s; }
  }
  // 短引文容易誤中別處，前後文也要對得上
  if (a.quote.length < 8 && bestScore < Math.min(4, full)) return -1;
  return best;
}

function wrap(a, start) {
  const end = start + a.quote.length;
  let last;
  for (const { node, start: s } of textNodes()) {
    const from = Math.max(start, s) - s;
    const to = Math.min(end, s + node.length) - s;
    if (from >= to) continue;
    const part = from ? node.splitText(from) : node;
    if (to - from < part.length) part.splitText(to - from);
    if (!part.data.trim()) continue;       // 區塊之間的空白不包，避免破壞表格與清單
    const m = document.createElement('mark');
    m.className = 'an an-' + a.type;
    m.dataset.an = a.id;
    if (a.comment) m.title = a.comment;
    part.replaceWith(m);
    m.append(part);
    last = m;
  }
  if (last && a.type === 'replace' && a.replacement) last.dataset.new = a.replacement;
  if (last && a.comment) last.classList.add('has-note');
}

function paintMarks() {
  for (const m of $('doc').querySelectorAll('mark[data-an]')) m.replaceWith(...m.childNodes);
  $('doc').normalize();
  const text = docText();
  positions = new Map();
  for (const a of ann.items) {
    const i = locate(text, a);
    if (i < 0) continue;
    positions.set(a.id, i);
    wrap(a, i);
  }
  paintInk();
  refreshSearch();
}

/* ---------- 面板 ---------- */
function el(tag, cls, text) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text != null) e.textContent = text;
  return e;
}
const sorted = () => [...ann.items].sort((a, b) => (positions.get(a.id) ?? Infinity) - (positions.get(b.id) ?? Infinity) || 0);

function field(label, name, value) {
  const l = el('label', '', label);
  const t = el('textarea');
  t.name = name;
  t.rows = 2;
  t.value = value;
  l.append(t);
  return l;
}
function card(a) {
  const c = el('div', 'card card-' + a.type);
  c.dataset.id = a.id;
  const head = el('div', 'card-head');
  head.append(el('strong', '', TYPES[a.type]));
  const lost = !positions.has(a.id);
  if (lost) head.append(el('span', 'lost', '原文已變更'));
  const quote = el('button', 'quote', a.quote.replace(/\s+/g, ' '));
  quote.dataset.act = 'go';
  quote.disabled = lost;
  c.append(head, quote);
  if (editing?.id === a.id) {
    const form = el('form');
    if (a.type === 'replace') form.append(field('改為', 'replacement', a.replacement));
    form.append(field(a.type === 'note' ? '註解' : '說明（可不填）', 'comment', a.comment));
    const row = el('div', 'row');
    const ok = el('button', '', '儲存');
    const no = el('button', '', '取消');
    no.type = 'button';
    no.dataset.act = 'cancel';
    row.append(ok, no);
    form.append(row);
    c.append(form);
  } else {
    if (a.type === 'replace') c.append(el('p', 'new', a.replacement));
    if (a.comment) c.append(el('p', '', a.comment));
    for (const [act, name] of [['edit', '編輯'], ['remove', '移除']]) {
      const b = el('button', 'link', name);
      b.dataset.act = act;
      head.append(b);
    }
  }
  return c;
}
function paintPanel() {
  if (background) return;
  const n = ann.items.length + ann.drawings.length;
  $('btn-review').textContent = n ? `批改 (${n})` : '批改';
  $('cards').replaceChildren(...sorted().map(card));
  if (ann.drawings.length) {
    const c = el('div', 'card');
    const head = el('div', 'card-head');
    head.append(el('strong', '', `手繪 ${ann.drawings.length} 筆`));
    if (lostInk) head.append(el('span', 'lost', `${lostInk} 筆原文已變更`));
    const b = el('button', 'link', '全部清除');
    b.id = 'btn-clear-ink';
    head.append(b);
    c.append(head);
    $('cards').append(c);
  }
  if (!n) $('cards').append(el('p', 'hint', current ? '在文件中選取文字，即可標記、刪除、替換或加註解；也可用上方的「畫筆」圈畫。' : '開啟文件後即可批改。'));
  if (document.activeElement !== $('summary')) $('summary').value = ann.summary;
  $('summary').disabled = $('btn-export').disabled = $('btn-import').disabled = !current;
  if (editing) $('cards').querySelector('form textarea')?.focus();
}
function repaint() { paintMarks(); paintPanel(); }

function openPanel(on = true) {
  if (on && !$('notebook').hidden) openNotebook(false);
  $('review').hidden = !on;
  prefs.set('review', on ? '1' : '');
  if (on && innerWidth <= 760) $('side').hidden = true;
}
function focusCard(id) {
  openPanel();
  const c = $('cards').querySelector(`[data-id="${CSS.escape(id)}"]`);
  c?.scrollIntoView({ block: 'nearest' });
  flash(c);
}
function flash(e) {
  if (!e) return;
  e.classList.add('flash');
  setTimeout(() => e.classList.remove('flash'), 1200);
}

/* ---------- 編輯 ---------- */
// 結束編輯：有內容就保留，新增但沒填內容的視為取消
function commitEdit() {
  if (!editing) return;
  const a = ann.items.find(x => x.id === editing.id);
  const form = $('cards').querySelector('form');
  if (a && form) {
    const comment = form.elements.comment.value.trim();
    const replacement = form.elements.replacement?.value.trim() ?? '';
    const valid = a.type === 'replace' ? replacement : a.type === 'note' ? comment : true;
    if (valid) Object.assign(a, { comment, replacement });
    else if (editing.isNew) ann.items = ann.items.filter(x => x !== a);
  }
  editing = null;
  saveAnn();
}
function cancelEdit() {
  if (editing?.isNew) ann.items = ann.items.filter(a => a.id !== editing.id);
  editing = null;
  repaint();
}

function addAnnotation(type, sel) {
  commitEdit();
  const text = docText();
  const a = {
    id: Date.now().toString(36) + Math.random().toString(36).slice(2, 7),
    type, quote: sel.text, start: sel.start,
    prefix: text.slice(Math.max(0, sel.start - CONTEXT), sel.start),
    suffix: text.slice(sel.end, sel.end + CONTEXT),
    replacement: '', comment: '',
  };
  ann.items.push(a);
  if (type === 'note' || type === 'replace') {
    editing = { id: a.id, isNew: true };
    openPanel();
  }
  saveAnn();
  getSelection().removeAllRanges();
  $('sel-bar').hidden = true;
  repaint();
}

// 由 app.js 在文件內容換上後呼叫
function beforeShow(entry) { if (current && current.entry !== entry) commitEdit(); }
function afterShow(entry) {
  if (!background) $('sel-bar').hidden = true;
  const key = annKey(entry);
  if (key !== ann.key) { 
    commitEdit();
    const other = annOf(otherPane(active));
    ann = other?.key === key ? other : readAnn(key);
    ann.handle = entry.handle;
    if (!background) $('save-state').textContent = noteCount(ann) ? '已載入先前的批改' : '批改會自動儲存在此瀏覽器';
    stroke = null;
  }
  paintMarks();
}

/* ---------- 選取工具列 ---------- */
function readSelection() {
  const s = getSelection();
  if (!s.rangeCount || s.isCollapsed || !$('doc').contains(s.anchorNode)) return null;
  const r = s.getRangeAt(0);
  let start = -1, end = -1, text = '';
  for (const { node, start: pos } of textNodes()) {
    if (!r.intersectsNode(node)) continue;
    const from = node === r.startContainer ? r.startOffset : 0;
    const to = node === r.endContainer ? r.endOffset : node.length;
    if (from >= to) continue;
    if (start < 0) start = pos + from;
    end = pos + to;
    text += node.data.slice(from, to);
  }
  if (!text.trim()) return null;
  start += text.length - text.trimStart().length;
  end -= text.length - text.trimEnd().length;
  return { start, end, text: text.trim(), rect: r.getBoundingClientRect() };
}
function updateSelBar() {
  pending = readSelection();
  const bar = $('sel-bar');
  bar.hidden = !pending;
  if (!pending) return;
  const { rect } = pending;
  const box = $('main').getBoundingClientRect();
  const above = rect.top - bar.offsetHeight - 8;
  const top = above > box.top ? above : Math.min(rect.bottom + 8, box.bottom - bar.offsetHeight - 8);
  bar.style.top = Math.max(box.top + 8, top) + 'px';
  bar.style.left = Math.max(8, Math.min(innerWidth - bar.offsetWidth - 8, rect.left + rect.width / 2 - bar.offsetWidth / 2)) + 'px';
}
let selTimer;
document.addEventListener('selectionchange', () => {
  clearTimeout(selTimer);
  selTimer = setTimeout(updateSelBar, 150);
});
for (const p of panes) p.main.addEventListener('scroll', () => { $('sel-bar').hidden = true; });
$('sel-bar').onmousedown = e => e.preventDefault();   // 保留選取範圍
$('sel-bar').onclick = e => {
  const type = e.target.dataset.type;
  const sel = readSelection() || pending;
  if (type === 'clip' && sel) clipToNote(sel);
  else if (type && sel) addAnnotation(type, sel);
};

/* ---------- 匯出／匯入 ---------- */
const esc = s => s.replace(/[\\`*_<[]/g, '\\$&');
function headingOf(id) {
  const m = $('doc').querySelector(`mark[data-an="${CSS.escape(id)}"]`);
  let found = '';
  if (m) for (const h of headings) {
    if (h.contains(m) || h.compareDocumentPosition(m) & Node.DOCUMENT_POSITION_FOLLOWING) found = headingText(h);
  }
  if (m && current.pdf?.sheet) return sheetPlace(current.pdf, m);
  const page = m?.closest('.pdf-page')?.dataset.page;
  return page && !/^第 \d+ 頁$/.test(found) ? [found, `第 ${page} 頁`].filter(Boolean).join('，') : found;
}
function buildReport() {
  const out = [`# 批改報告：${esc(current.entry.path)}`, `匯出時間：${new Date().toLocaleString('zh-TW')}，共 ${ann.items.length} 項` + (ann.drawings.length ? `，另有手繪 ${ann.drawings.length} 筆（匯入閱讀器後可見）` : '')];
  if (ann.summary) out.push('## 總評', esc(ann.summary).replace(/\n/g, '\n\n'));
  if (ann.items.length) out.push('## 批改項目');
  sorted().forEach((a, i) => {
    const h = headingOf(a.id);
    out.push(`### ${i + 1}. ${TYPES[a.type]}`);
    if (h) out.push(`段落：${esc(h)}`);
    if (!positions.has(a.id)) out.push('（原文已變更）');
    out.push(esc(a.quote).replace(/^/gm, '> '));
    if (a.type === 'replace') out.push(`改為：${esc(a.replacement).replace(/\n/g, '\n\n')}`);
    if (a.comment) out.push(`${a.type === 'note' ? '註解' : '說明'}：${esc(a.comment).replace(/\n/g, '\n\n')}`);
  });
  // 附上可匯入的資料；跳脫角括號，避免提早結束 HTML 註解
  const data = JSON.stringify({ items: ann.items, summary: ann.summary, drawings: ann.drawings }).replace(/</g, '\\u003c').replace(/>/g, '\\u003e');
  out.push(`<!-- mdreader-annotations ${data} -->`);
  return out.join('\n\n') + '\n';
}
function importReport(text) {
  const m = /<!-- mdreader-annotations (\{.*\}) -->/.exec(text);
  let data;
  try { data = normalize(JSON.parse(m[1])); } catch { return toast('這個檔案沒有可匯入的批改資料'); }
  commitEdit();
  const have = new Set(ann.items.map(a => a.id));
  const fresh = data.items.filter(a => !have.has(a.id) && have.add(a.id));
  ann.items.push(...fresh);
  const inkIds = new Set(ann.drawings.map(d => d.id));
  const freshInk = data.drawings.filter(d => !inkIds.has(d.id) && inkIds.add(d.id));
  ann.drawings = [...ann.drawings, ...freshInk];
  resetInk();
  if (data.summary && !ann.summary.includes(data.summary)) {
    ann.summary = [ann.summary, data.summary].filter(Boolean).join('\n\n');
  }
  saveAnn();
  repaint();
  const lost = fresh.filter(a => !positions.has(a.id)).length;
  toast(`已匯入 ${fresh.length} 項批改` + (freshInk.length ? `、${freshInk.length} 筆手繪` : '') + (lost ? `，其中 ${lost} 項找不到對應原文` : ''));
}

function download(text, name) {
  const url = URL.createObjectURL(new Blob([text], { type: 'text/markdown' }));
  const a = el('a');
  a.href = url;
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

/* ---------- 事件 ---------- */
$('btn-review').onclick = () => openPanel($('review').hidden);
$('btn-export').onclick = () => {
  commitEdit();
  repaint();
  if (!ann.items.length && !ann.summary && !ann.drawings.length) return toast('還沒有批改內容');
  download(buildReport(), current.entry.path.split('/').pop().replace(/\.[^.]+$/, '') + '.批改.md');
};
$('btn-import').onclick = () => $('pick-review').click();
$('pick-review').onchange = async e => {
  const f = e.target.files[0];
  e.target.value = '';
  if (f) importReport(decode(await f.arrayBuffer()));
};
$('summary').oninput = e => { ann.summary = e.target.value; saveAnn(); };
$('cards').onsubmit = e => {
  e.preventDefault();
  const a = ann.items.find(x => x.id === editing?.id);
  const f = e.target.elements;
  if (a?.type === 'replace' && !f.replacement.value.trim()) return toast('請填寫要改成的文字');
  if (a?.type === 'note' && !f.comment.value.trim()) return toast('請填寫註解');
  commitEdit();
  repaint();
};
$('cards').onkeydown = e => {
  if (e.isComposing) return;               // 中文輸入法選字中
  if (e.key === 'Escape' && editing) cancelEdit();
  if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && e.target.form) e.target.form.requestSubmit();
};
$('cards').onclick = e => {
  if (e.target.id === 'btn-clear-ink') {
    changeInk([]);
    return toast('已清除手繪，可在畫筆工具列按「復原」');
  }
  const act = e.target.dataset.act;
  const id = e.target.closest('.card')?.dataset.id;
  if (!act || !id) return;
  if (act === 'go') {
    const m = $('doc').querySelector(`mark[data-an="${CSS.escape(id)}"]`);
    m?.scrollIntoView({ block: 'center' });
    flash(m);
  } else if (act === 'cancel') cancelEdit();
  else {
    commitEdit();
    if (act === 'edit') editing = { id, isNew: false };
    if (act === 'remove') { ann.items = ann.items.filter(a => a.id !== id); saveAnn(); }
    repaint();
  }
};
addEventListener('pagehide', commitEdit);
// 同一份文件在其他分頁被批改時同步
addEventListener('storage', e => {
  if (!e.key?.startsWith('mdreader.ann.') || editing) return;
  const key = e.key.slice('mdreader.ann.'.length), fresh = readAnn(key);
  for (const p of panes) if (currentOf(p) && annOf(p).key === key) withPane(p, () => { fresh.handle = ann.handle; ann = fresh; stroke = null; repaint(); });
});
paintPanel();
if (prefs.get('review') && innerWidth > 760) openPanel();
