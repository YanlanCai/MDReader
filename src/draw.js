'use strict';
// 手繪：畫筆、直線、圈選。筆跡存在 ann.drawings，與批改一起儲存、匯出
// 定位：畫在文字上時跟著最近的字走（座標以 em 計）；畫在圖片或圖表上時依其大小縮放
const INK_COLORS = { red: '紅', blue: '藍', green: '綠', yellow: '黃' };
const INK_TOOLS = ['pen', 'line', 'ellipse'];
const SVG_NS = 'http://www.w3.org/2000/svg';
let drawing = false;                       // 是否在畫筆模式
let tool = INK_TOOLS.includes(prefs.get('tool')) ? prefs.get('tool') : 'pen';
let inkColor = Object.hasOwn(INK_COLORS, prefs.get('ink') ?? '') ? prefs.get('ink') : 'red';
let inkWidth = prefs.get('ink-width') === '6' ? 6 : 3;
let stroke = null;                         // 進行中的筆畫 { points }，座標為 ink 內的 px
let lostInk = 0;

function normalizeDrawings(list) {
  if (!Array.isArray(list)) return [];
  const num = Number.isFinite;
  return list.filter(d => d && clean(d.id) && INK_TOOLS.includes(d.tool) && Object.hasOwn(INK_COLORS, d.color)
    && Array.isArray(d.points) && d.points.length && d.points.every(p => Array.isArray(p) && num(p[0]) && num(p[1]))
    && (clean(d.at?.quote) || clean(d.at?.box))).map(d => ({
    id: d.id, tool: d.tool, color: d.color, width: Math.min(20, Math.max(1, Number(d.width) || 3)),
    points: d.points.map(p => [p[0], p[1]]),
    at: d.at.box ? { box: d.at.box, nth: Number(d.at.nth) || 0 } : {
      quote: d.at.quote, prefix: clean(d.at.prefix), suffix: clean(d.at.suffix), start: Number(d.at.start) || 0,
    },
  }));
}

/* ---------- 定位 ---------- */
const emSize = () => parseFloat(getComputedStyle($('doc')).fontSize);
// 圖片、圖表與 PDF 頁面：{ el, key, nth }
function inkBoxes() {
  if (current.pdf) return current.pdf.pages.map((p, nth) => ({ el: p.el, key: 'page', nth }));
  const count = new Map();
  return [...$('doc').querySelectorAll('img, .diagram')].map(e => {
    const isImg = e.tagName === 'IMG';
    const key = isImg ? 'img:' + e.alt : 'diagram:' + e.dataset.code;
    const nth = count.get(key) || 0;
    count.set(key, nth + 1);
    return { el: isImg ? e : e.querySelector('svg'), key, nth };
  });
}
const gap = (r, x, y) => Math.hypot(Math.max(r.left - x, 0, x - r.right), Math.max(r.top - y, 0, y - r.bottom));

function charRange(node, i) {
  const r = document.createRange();
  r.setStart(node, i);
  r.setEnd(node, i + 1);
  return r;
}
// 找離 (x, y) 最近的字，回傳它在全文中的位置與外框
function nearestChar(x, y) {
  let best = null, dist = Infinity;
  for (const t of textNodes()) {
    if (!t.node.data.trim()) continue;
    const r = document.createRange();
    r.selectNodeContents(t.node);
    for (const box of r.getClientRects()) {
      const d = gap(box, x, y);
      if (d < dist) { dist = d; best = t; }
    }
  }
  if (!best) return null;
  let hit = null;
  dist = Infinity;
  for (let i = 0; i < best.node.length; i++) {
    if (/\s/.test(best.node.data[i])) continue;
    const box = charRange(best.node, i).getBoundingClientRect();
    if (!box.height) continue;
    const d = gap(box, x, y);
    if (d < dist) { dist = d; hit = { pos: best.start + i, rect: box }; }
    if (!d) break;
  }
  return hit;
}

// 把畫面座標的筆畫轉成可儲存的形式
function anchorStroke(points) {
  const base = $('ink').getBoundingClientRect();
  const xs = points.map(p => p[0]), ys = points.map(p => p[1]);
  const lo = a => a.reduce((m, v) => Math.min(m, v)), hi = a => a.reduce((m, v) => Math.max(m, v));
  const x = (lo(xs) + hi(xs)) / 2 + base.left;
  const y = (lo(ys) + hi(ys)) / 2 + base.top;
  const store = (r, sx, sy, digits) => points.map(p => [
    +((p[0] + base.left - r.left) / sx).toFixed(digits), +((p[1] + base.top - r.top) / sy).toFixed(digits)]);
  // PDF 版面固定，一律跟著（最近的）頁面
  const boxes = inkBoxes(), near = b => gap(b.el.getBoundingClientRect(), x, y);
  if (current.pdf) boxes.splice(0, Infinity, boxes.reduce((a, b) => (near(b) < near(a) ? b : a)));
  for (const b of boxes) {
    const r = b.el?.getBoundingClientRect();
    if (r?.width && r.height && (current.pdf || !gap(r, x, y))) return { at: { box: b.key, nth: b.nth }, points: store(r, r.width, r.height, 5) };
  }
  const c = nearestChar(x, y);
  if (!c) return null;
  const text = docText(), em = emSize();
  return {
    at: {
      quote: text.slice(c.pos, c.pos + 12), start: c.pos,
      prefix: text.slice(Math.max(0, c.pos - CONTEXT), c.pos),
      suffix: text.slice(c.pos + 12, c.pos + 12 + CONTEXT),
    },
    points: store(c.rect, em, em, 3),
  };
}

// 回傳 find(d)：字為 { node, i }，圖為 { el }，找不到為 null
function inkFinder() {
  const nodes = textNodes(), text = nodes.map(t => t.node.data).join(''), boxes = inkBoxes();
  return d => {
    if (d.at.box) {
      const b = boxes.find(b => b.key === d.at.box && b.nth === d.at.nth);
      return b?.el ? { el: b.el } : null;
    }
    const pos = locate(text, d.at);
    const t = pos < 0 ? null : nodes.findLast(t => t.start <= pos);
    return t ? { node: t.node, i: pos - t.start } : null;
  };
}

/* ---------- 繪製 ---------- */
function shapePath(kind, p) {
  const [a, z] = [p[0], p[p.length - 1]];
  if (kind === 'line') return `M${a}L${z}`;
  if (kind === 'ellipse') {
    const rx = Math.abs(z[0] - a[0]) / 2, ry = Math.abs(z[1] - a[1]) / 2;
    const cy = (a[1] + z[1]) / 2, x = Math.min(a[0], z[0]);
    return `M${x},${cy}a${rx},${ry} 0 1 0 ${rx * 2},0a${rx},${ry} 0 1 0 ${-rx * 2},0`;
  }
  if (p.length < 3) return `M${a}L${z}`;
  let d = `M${a}`;                         // 以相鄰點的中點做平滑曲線
  for (let i = 1; i < p.length - 1; i++) d += `Q${p[i]} ${(p[i][0] + p[i + 1][0]) / 2},${(p[i][1] + p[i + 1][1]) / 2}`;
  return d + `L${z}`;
}
function shape(d, points) {
  const g = document.createElementNS(SVG_NS, 'g');
  g.setAttribute('class', 'ink-' + d.color);
  if (d.id) g.dataset.id = d.id;
  for (const hit of [true, false]) {       // 較粗的透明線方便橡皮擦點中
    const p = document.createElementNS(SVG_NS, 'path');
    p.setAttribute('d', shapePath(d.tool, points));
    p.setAttribute('stroke-width', hit ? Math.max(16, d.width) : d.width);
    if (hit) p.setAttribute('class', 'hit');
    g.append(p);
  }
  return g;
}
function paintInk() {
  $('ink').toggleAttribute('hidden', !current);
  if (!current) return;
  $('ink').style.height = Math.max($('doc').offsetHeight, $('main').clientHeight) + 'px';
  $('ink').style.width = current.pdf || current.media ? $('doc').offsetWidth + 'px' : '';   // 放大後頁面可能比欄寬
  lostInk = 0;
  const out = [];
  if (ann.drawings.length) {
    const base = $('ink').getBoundingClientRect(), em = emSize(), find = inkFinder();
    for (const d of ann.drawings) {
      const f = find(d);
      if (!f) { lostInk++; continue; }
      const r = (f.el || charRange(f.node, f.i)).getBoundingClientRect();
      const sx = f.el ? r.width : em, sy = f.el ? r.height : em;
      out.push(shape(d, d.points.map(p => [p[0] * sx + r.left - base.left, p[1] * sy + r.top - base.top])));
    }
  }
  $('ink').replaceChildren(...out);
}
// 版面改變（視窗、字級、面板、圖片載入）或區塊內捲動時重新定位
function queueInk(p = active) {
  if (p.inkFrame || p.el.hidden) return;
  p.inkFrame = requestAnimationFrame(() => {
    p.inkFrame = 0;
    if (!(stroke && p === active)) withPane(p, paintInk);
  });
}
for (const p of panes) {
  const watch = new ResizeObserver(() => queueInk(p));
  watch.observe(p.doc);
  watch.observe(p.main);
  p.doc.addEventListener('scroll', () => queueInk(p), true);
}

/* ---------- 修改 ---------- */
function changeInk(next) {
  (ann.undo ??= []).push(ann.drawings);    // 跟著文件走，不寫入儲存
  if (ann.undo.length > 100) ann.undo.shift();
  ann.drawings = next;
  afterInk();
}
function afterInk() {
  saveAnn();
  paintInk();
  if (!editing) paintPanel();
  $('btn-undo').disabled = !ann.undo?.length;
}
function undoInk() {
  if (!ann.undo?.length) return;
  ann.drawings = ann.undo.pop();
  afterInk();
}
function resetInk() {                      // 匯入後，舊的復原記錄不再適用
  ann.undo = [];
  stroke = null;
  $('btn-undo').disabled = true;
}

function setDrawing(on) {
  if (on && !current) return toast('請先開啟文件');
  if (on && current.media?.video) return toast('影片不能圈畫');
  drawing = on;
  $('draw-bar').hidden = !on;
  document.body.classList.toggle('drawing', on);
  $('btn-draw').setAttribute('aria-pressed', on);
  if (on) { getSelection().removeAllRanges(); $('sel-bar').hidden = true; }
}
function syncDrawBar() {
  for (const b of $('draw-bar').querySelectorAll('[data-tool],[data-color],[data-width]')) {
    const { tool: t, color: c, width: w } = b.dataset;
    b.setAttribute('aria-pressed', t ? t === tool : c ? c === inkColor : +w === inkWidth);
  }
  document.body.classList.toggle('erasing', tool === 'erase');
}
$('btn-draw').onclick = () => setDrawing(!drawing);
$('draw-bar').onclick = e => {
  const b = e.target.closest('button');
  if (!b) return;
  if (b.dataset.tool) tool = b.dataset.tool;
  if (b.dataset.color) { inkColor = b.dataset.color; if (tool === 'erase') tool = 'pen'; }
  if (b.dataset.width) inkWidth = +b.dataset.width;
  prefs.set('tool', tool);
  prefs.set('ink', inkColor);
  prefs.set('ink-width', inkWidth);
  syncDrawBar();
};
$('btn-undo').onclick = undoInk;
$('btn-draw-done').onclick = () => setDrawing(false);
addEventListener('keydown', e => {
  if (!drawing || e.target.matches?.('textarea, input')) return;
  if (e.key === 'Escape') setDrawing(false);
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); undoInk(); }
});

const inkPoint = e => { const r = $('ink').getBoundingClientRect(); return [e.clientX - r.left, e.clientY - r.top]; };
function eraseAt(e) {
  const id = document.elementFromPoint(e.clientX, e.clientY)?.closest('.ink g')?.dataset.id;
  if (id) changeInk(ann.drawings.filter(d => d.id !== id));
}
function preview() {
  stroke.view?.remove();
  stroke.view = shape({ tool, color: inkColor, width: inkWidth }, stroke.points);
  $('ink').append(stroke.view);
}
const onInkDown = e => {
  if (!drawing || e.button || stroke) return;
  e.preventDefault();
  $('ink').setPointerCapture(e.pointerId);
  stroke = { pointer: e.pointerId, points: [inkPoint(e)], erase: tool === 'erase' };
  if (stroke.erase) eraseAt(e); else preview();
};
const onInkMove = e => {
  if (!stroke || e.pointerId !== stroke.pointer) return;
  if (stroke.erase) return eraseAt(e);
  for (const ev of e.getCoalescedEvents?.() ?? [e]) {
    const p = inkPoint(ev), last = stroke.points.at(-1);
    if (tool !== 'pen') stroke.points = [stroke.points[0], p];
    else if (Math.hypot(p[0] - last[0], p[1] - last[1]) >= 1.5) stroke.points.push(p);
  }
  preview();
};
const onInkUp = e => {
  if (!stroke || e.pointerId !== stroke.pointer) return;
  const { points, erase } = stroke;
  stroke.view?.remove();
  stroke = null;
  if (erase) return;
  const [a, z] = [points[0], points.at(-1)];
  if (tool !== 'pen' && Math.hypot(z[0] - a[0], z[1] - a[1]) < 5) return;   // 誤點
  const placed = anchorStroke(points);
  if (!placed) return toast('這份文件沒有可供定位的內容');
  const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  changeInk([...ann.drawings, { id, tool, color: inkColor, width: inkWidth, ...placed }]);
};
const onInkCancel = () => { stroke?.view?.remove(); stroke = null; queueInk(); };
for (const p of panes) {
  Object.assign(p.ink, { onpointerdown: onInkDown, onpointermove: onInkMove, onpointerup: onInkUp, onpointercancel: onInkCancel });
}

/* ---------- 列印 ---------- */
// 紙張寬度不同，文字會重新折行；列印期間改把筆跡直接掛在對應的字或圖上
let printMode = false;
addEventListener('beforeprint', () => {
  if (printMode || !current || !ann.drawings.length) return;
  printMode = true;
  const em = emSize();
  for (const d of ann.drawings) {
    const f = inkFinder()(d);
    if (!f) continue;
    const svg = document.createElementNS(SVG_NS, 'svg');
    const holder = document.createElement('span');
    if (f.el) {
      svg.setAttribute('viewBox', '0 0 1 1');
      svg.setAttribute('preserveAspectRatio', 'none');
      svg.append(shape(d, d.points));
      holder.className = 'ink-box';
      if (current.pdf) f.el.append(svg);
      else {
        f.el.replaceWith(holder);
        holder.append(f.el, svg);
      }
    } else {
      svg.append(shape(d, d.points.map(p => [p[0] * em, p[1] * em])));
      holder.className = 'ink-at';
      holder.append(svg);
      const rest = f.i ? f.node.splitText(f.i) : f.node;
      rest.before(holder);
    }
    svg.setAttribute('class', 'ink-print');
  }
});
addEventListener('afterprint', () => {
  if (!printMode) return;
  printMode = false;
  for (const s of $('doc').querySelectorAll('.ink-at, .pdf-page > .ink-print')) s.remove();
  let box;
  while ((box = $('doc').querySelector('.ink-box'))) box.replaceWith(box.firstChild);
  repaint();
});
syncDrawBar();
