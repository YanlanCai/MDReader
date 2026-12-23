'use strict';
// 文件內搜尋：以 CSS Custom Highlight 標示，不更動文件內容
const MAX_HITS = 5000;
let hits = [];
let hitIndex = -1;
const canHighlight = !!window.Highlight && !!CSS.highlights;

// 全文位置 start–end 對應的範圍
function textRange(start, end) {
  const nodes = textNodes(), r = document.createRange();
  const a = nodes.findLast(t => t.start <= start), z = nodes.findLast(t => t.start < end);
  r.setStart(a.node, start - a.start);
  r.setEnd(z.node, end - z.start);
  return r;
}
function findRanges(query) {
  const escape = w => w.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
  // PDF 每行末都有換行，字詞可能被拆在兩行
  const words = query.trim().split(/\s+/).map(w => (current.pdf && !current.pdf.office ? [...w].map(escape).join('\\n?') : escape(w)));
  if (!words[0]) return [];
  const nodes = textNodes(), text = nodes.map(t => t.node.data).join('');
  const re = new RegExp(words.join('\\s+'), $('find-case').getAttribute('aria-pressed') === 'true' ? 'gu' : 'giu');
  const out = [];
  let n = 0;
  for (const m of text.matchAll(re)) {
    const end = m.index + m[0].length;
    while (nodes[n].start + nodes[n].node.length <= m.index) n++;
    let k = n;
    while (nodes[k].start + nodes[k].node.length < end) k++;
    const r = document.createRange();
    r.setStart(nodes[n].node, m.index - nodes[n].start);
    r.setEnd(nodes[k].node, end - nodes[k].start);
    out.push(r);
    if (out.length >= MAX_HITS) break;
  }
  return out;
}
function paintHits() {
  const q = $('find-input').value.trim();
  $('find-count').textContent = !q ? '' : hits.length ? `${hitIndex + 1} / ${hits.length}${hits.length >= MAX_HITS ? '+' : ''}` : '找不到';
  $('find-prev').disabled = $('find-next').disabled = !hits.length;
  if (!canHighlight) return;
  CSS.highlights.set('find', new Highlight(...hits));
  const now = new Highlight(...hits.slice(hitIndex, hitIndex + 1));
  now.priority = 1;
  CSS.highlights.set('find-now', now);
}
function revealHit() { if (hits[hitIndex]) revealRange(hits[hitIndex]); }
function revealRange(r) {
  const el = r.startContainer.parentElement;
  for (let d = el.closest('.doc details:not([open])'); d; d = d.parentElement.closest('.doc details:not([open])')) d.open = true;
  const main = $('main'), box = main.getBoundingClientRect();
  let at = r.getBoundingClientRect();
  const scroller = el.closest('pre, .table');           // 橫向捲動的程式碼與表格
  if (scroller) {
    const s = scroller.getBoundingClientRect();
    if (at.left < s.left || at.right > s.right) scroller.scrollLeft += at.left - s.left - s.width / 3;
    at = r.getBoundingClientRect();
  }
  const cover = current.pdf?.sheet ? sheetCover() : 0;
  if (at.top < box.top + cover + 20 || at.bottom > box.bottom - 20) main.scrollTop += at.top - box.top - box.height / 3;
  if (current.pdf && (at.left < box.left || at.right > box.right)) main.scrollLeft += at.left - box.left - box.width / 3;
  if (!canHighlight) { const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
}
function runSearch() {
  hits = current ? findRanges($('find-input').value) : [];
  // 從目前畫面往下的第一筆開始
  const top = $('main').getBoundingClientRect().top;
  hitIndex = hits.length ? Math.max(0, hits.findIndex(r => r.getBoundingClientRect().bottom > top)) : -1;
  paintHits();
  revealHit();
}
// 文件重繪或切換欄位後更新標示，不捲動畫面
function refreshSearch() {
  if (background || $('find-bar').hidden) return;
  hits = current ? findRanges($('find-input').value) : [];
  hitIndex = Math.min(Math.max(hitIndex, 0), hits.length - 1);
  paintHits();
}
function stepHit(d) {
  if (!hits.length) return;
  hitIndex = (hitIndex + d + hits.length) % hits.length;
  paintHits();
  revealHit();
}
function openSearch() {
  if (!current) return toast('請先開啟文件');
  const picked = readSelection()?.text;
  $('find-bar').hidden = false;
  if (picked && picked.length <= 100 && !picked.includes('\n')) $('find-input').value = picked;
  $('find-input').focus();
  $('find-input').select();
  runSearch();
}
function closeSearch() {
  $('find-bar').hidden = true;
  hits = [];
  hitIndex = -1;
  if (canHighlight) { CSS.highlights.delete('find'); CSS.highlights.delete('find-now'); }
  $('main').focus({ preventScroll: true });
}
$('btn-find').onclick = () => ($('find-bar').hidden ? openSearch() : closeSearch());
$('find-close').onclick = closeSearch;
$('find-next').onclick = () => stepHit(1);
$('find-prev').onclick = () => stepHit(-1);
$('find-case').onclick = e => {
  e.target.setAttribute('aria-pressed', e.target.getAttribute('aria-pressed') !== 'true');
  runSearch();
};
$('find-input').oninput = runSearch;
$('find-input').onkeydown = e => {
  if (e.isComposing) return;
  if (e.key === 'Enter') { e.preventDefault(); stepHit(e.shiftKey ? -1 : 1); }
  if (e.key === 'Escape') { e.stopPropagation(); closeSearch(); }
};
addEventListener('keydown', e => {
  if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'f' && current) { e.preventDefault(); openSearch(); }
  if (e.key === 'F3' && !$('find-bar').hidden) { e.preventDefault(); stepHit(e.shiftKey ? -1 : 1); }
});
