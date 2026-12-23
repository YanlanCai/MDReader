'use strict';
// 分欄：左右兩欄各有自己的文件與狀態。
// 其他程式一律透過 $('main')、$('doc')、$('ink')、$('empty') 與全域變數操作「作用中」的欄；
// 切換時把 id 與狀態換過去，所以批改、畫筆、大綱、搜尋在兩欄都能用。
const $ = id => document.getElementById(id);
const PARTS = ['main', 'doc', 'ink', 'empty'];
const panes = [...document.querySelectorAll('.pane')].map(el => {
  const p = { el, state: null, render: 0 };
  for (const k of PARTS) p[k] = el.querySelector('.' + k);
  return p;
});
let active = panes[0];
let background = false;      // 正在暫時操作非作用中的欄，不可更動共用介面（側欄、批改面板等）
const otherPane = p => panes.find(x => x !== p);
const isSplit = () => panes.every(p => !p.el.hidden);
const currentOf = p => (p === active ? current : p.state?.current);
const annOf = p => (p === active ? ann : p.state?.ann);

function swapTo(p) {
  if (p === active) return;
  active.state = { current, headings, blobUrls, ann, positions, editing, lostInk, currentRecent };
  for (const k of PARTS) { active[k].removeAttribute('id'); p[k].id = k; }
  active = p;
  ({ current, headings, blobUrls, ann, positions, editing, lostInk, currentRecent } = p.state ?? {
    current: null, headings: [], blobUrls: [], ann: emptyAnn(''), positions: new Map(), editing: null, lostInk: 0, currentRecent: null,
  });
}
// 同步執行 fn，期間以 p 為作用中的欄
function withPane(p, fn) {
  if (p === active) return fn();
  const back = active, was = background;
  background = true;
  swapTo(p);
  try { return fn(); } finally { swapTo(back); background = was; }
}

function refreshChrome() {
  const name = current ? [current.entry.root?.key, current.entry.path].filter(Boolean).join('/') : '';
  active.el.querySelector('.pane-head span').textContent = name || '（未開啟文件）';
  if (background) return;
  $('doc-name').textContent = $('doc-name').title = name;
  document.title = (current ? current.entry.path.split('/').pop() + ' - ' : '') + 'MD 閱讀器';
  paintToc();
  if (!editing) paintPanel();              // 正在輸入時不重建表單
  markCurrentFile(current?.entry);
  $('btn-undo').disabled = !ann.undo?.length;
  refreshSearch();
}
function activatePane(p) {
  if (p === active || p.el.hidden) return;
  if (editing) { commitEdit(); repaint(); }
  $('sel-bar').hidden = true;
  swapTo(p);
  for (const x of panes) x.el.classList.toggle('active', x === p);
  refreshChrome();
}

function setRatio(r) {
  const ratio = Math.min(.8, Math.max(.2, r));
  const [first, second] = [...panes].sort((a, b) => a.el.style.order - b.el.style.order);
  first.el.style.flexGrow = ratio;
  second.el.style.flexGrow = 1 - ratio;
  $('splitter').setAttribute('aria-valuenow', Math.round(ratio * 100));
  return ratio;
}
let splitRatio = .5;
function paintSplit() {
  const on = isSplit();
  $('panes').classList.toggle('split', on);
  $('splitter').hidden = !on;
  if (!on) for (const p of panes) p.el.style.flexGrow = '';   // 單欄時佔滿整個寬度
  $('btn-split').setAttribute('aria-pressed', on);
  $('btn-split').title = on ? '關閉另一欄' : '左右分欄，同時看兩份文件';
}
function openSplit() {
  if (isSplit()) return;
  const p = panes.find(x => x.el.hidden);
  otherPane(p).el.style.order = 1;
  p.el.style.order = 3;                    // 新開的一律在右邊
  p.el.hidden = false;
  splitRatio = setRatio(.5);
  paintSplit();
  return p;
}
function closePane(p) {
  if (!isSplit()) return;
  if (p === active) activatePane(otherPane(p));
  p.render = ++renderId;                   // 作廢尚未完成的載入
  for (const u of p.state?.blobUrls ?? []) URL.revokeObjectURL(u);
  closePdf(p.state?.current?.pdf);
  p.state = null;
  p.doc.replaceChildren();
  p.doc.hidden = true;
  p.ink.replaceChildren();
  p.ink.toggleAttribute('hidden', true);
  p.empty.hidden = false;
  p.el.hidden = true;
  p.el.querySelector('.pane-head span').textContent = '（未開啟文件）';
  paintSplit();
}
// 在另一欄開啟；沒有分欄時先分欄
function showInOther(entry, opts) {
  if (!isSplit()) openSplit();
  activatePane(otherPane(active));
  return show(entry, opts);
}

$('btn-split').onclick = () => {
  if (isSplit()) return closePane(otherPane(active));
  activatePane(openSplit());
};
for (const p of panes) {
  p.el.addEventListener('pointerdown', e => { if (!e.target.closest('[data-close]')) activatePane(p); }, true);
  p.el.addEventListener('focusin', e => { if (!e.target.closest('[data-close]')) activatePane(p); });
  p.el.addEventListener('drop', () => activatePane(p), true);
  p.el.querySelector('[data-close]').onclick = () => closePane(p);
}
$('splitter').onpointerdown = e => { e.preventDefault(); $('splitter').setPointerCapture(e.pointerId); };
$('splitter').onpointermove = e => {
  if (!$('splitter').hasPointerCapture(e.pointerId)) return;
  const r = $('panes').getBoundingClientRect();
  splitRatio = setRatio((e.clientX - r.left) / r.width);
};
$('splitter').onkeydown = e => {
  const d = { ArrowLeft: -.05, ArrowRight: .05 }[e.key];
  if (d) { e.preventDefault(); splitRatio = setRatio(splitRatio + d); }
};
