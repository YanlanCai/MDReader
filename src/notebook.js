'use strict';
// 筆記本：與文件無關的 Markdown 筆記，存在 IndexedDB；可從文件摘錄文字並記住出處
let notes = [];              // { id, title, text, sources, time }，新的在前
let openNote = null;         // 編輯中的筆記；null 表示顯示清單
let noteTimer = 0;
const makeId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const byTime = (a, b) => b.time - a.time;
const isBlank = n => !n.title.trim() && !n.text.trim();
const titleOf = n => n.title.trim() || n.text.split('\n').map(s => s.replace(/^[#>\s*-]+/, '').trim()).find(Boolean)?.slice(0, 40) || '未命名筆記';
// 出處連結寫成 [檔名](#src-編號)，資料放在 note.sources
const plainSources = text => text.replace(/\[((?:\\.|[^\]\\])*)\]\(#src-\w+\)/g, '$1');

/* ---------- 儲存 ---------- */
const pingNotes = () => prefs.set('notebook-ping', makeId());   // 通知其他分頁
async function saveNote() {
  clearTimeout(noteTimer);
  noteTimer = 0;
  const n = openNote;
  if (!n) return;
  // 沒有內容的筆記不留
  const blank = isBlank(n);
  const ok = await dbWrite('notebook', s => (blank ? s.delete(n.id) : s.put(n)));
  if (openNote === n) {
    $('note-state').textContent = !ok ? '無法儲存，請匯出保留'
      : blank ? '' : `已儲存 ${new Date(n.time).toLocaleTimeString('zh-TW', { hour: '2-digit', minute: '2-digit' })}`;
  }
  if (ok) pingNotes();
  else toast('筆記無法儲存，請先匯出以免遺失');
}
function touchNote() {
  openNote.title = $('note-title').value;
  openNote.text = $('note-text').value;
  openNote.time = Date.now();
  $('note-state').textContent = '編輯中…';
  clearTimeout(noteTimer);
  noteTimer = setTimeout(saveNote, 400);
}
const flushNote = () => { if (noteTimer) return saveNote(); };
addEventListener('pagehide', flushNote);
document.addEventListener('visibilitychange', () => { if (document.hidden) flushNote(); });

async function loadNotes() {
  try { notes = (await dbAll('notebook')).sort(byTime); }
  catch (e) { console.warn('無法讀取筆記', e); toast('無法讀取筆記本'); }
}
// 其他分頁改了筆記；自己正在輸入時以自己為準
addEventListener('storage', async e => {
  if (e.key !== 'mdreader.notebook-ping' || noteTimer) return;
  const id = openNote?.id;
  await loadNotes();
  if (noteTimer || openNote?.id !== id) return;
  if (id) {
    const fresh = notes.find(n => n.id === id);
    if (!fresh && isBlank(openNote)) return;
    if (fresh?.time === openNote.time) { openNote = fresh; return; }
    return showNote(fresh ?? null, !$('note-view').hidden);
  }
  paintNotes();
});

/* ---------- 畫面 ---------- */
function openNotebook(on = true) {
  if (on) openPanel(false);                // 與批改共用右側，一次顯示一個
  else flushNote();
  $('notebook').hidden = !on;
  $('btn-notebook').setAttribute('aria-pressed', on);
  prefs.set('notebook', on ? '1' : '');
  if (on && innerWidth <= 760) $('side').hidden = true;
}
function paintNotes() {
  const words = $('note-filter').value.trim().toLowerCase().split(/\s+/).filter(Boolean);
  const hit = notes.filter(n => words.every(w => (n.title + '\n' + n.text).toLowerCase().includes(w)));
  $('note-list').replaceChildren(...hit.map(n => {
    const b = el('button', 'note-item');
    b.dataset.id = n.id;
    const body = plainSources(n.text).replace(/[#>*`\\]/g, '').replace(/\s+/g, ' ').trim();
    b.append(el('strong', '', titleOf(n)), el('span', '', body.slice(0, 90)),
      el('small', '', new Date(n.time).toLocaleString('zh-TW', { year: 'numeric', month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' })));
    return b;
  }));
  if (!hit.length) {
    $('note-list').append(el('p', 'hint', notes.length ? '沒有符合的筆記' : '還沒有筆記。按「新增」開始寫，或在文件中選取文字後按「加入筆記」。'));
  }
  $('btn-notes-export').disabled = !notes.length;
}
async function paintPreview() {
  const n = openNote;
  const body = toDom(n.text);
  decorate(body);
  await renderDiagrams(body);
  if (n !== openNote) return;
  $('note-view').replaceChildren(...body.childNodes);
  if (!n.text.trim()) $('note-view').append(el('p', 'hint', '沒有內容'));
}
function setPreview(on) {
  $('note-view').hidden = !on;
  $('note-text').hidden = on;
  $('btn-note-view').setAttribute('aria-pressed', on);
  if (on) paintPreview();
}
function showNote(n, preview = false) {
  openNote = n;
  $('notes-home').hidden = !!n;
  $('note-edit').hidden = !n;
  if (!n) return paintNotes();
  $('note-title').value = n.title;
  $('note-text').value = n.text;
  $('note-state').textContent = '';
  setPreview(preview);
}
async function leaveNote() {
  await flushNote();
  notes = notes.filter(n => !isBlank(n)).sort(byTime);
  showNote(null);
}
function newNote(title = '') {
  const n = { id: makeId(), title, text: '', sources: [], time: Date.now() };
  notes.unshift(n);
  return n;
}

/* ---------- 摘錄與出處 ---------- */
const pageAt = start => Number(textNodes().findLast(t => t.start <= start)?.node.parentElement.closest('.pdf-page')?.dataset.page) || 0;
// PDF 每行都有換行，摘錄時接回同一段；中文之間不留空白
const joinLines = s => s.replace(/\s*\n\s*/g, (m, i) => {
  const wide = /[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f]/;
  return wide.test(s[i - 1] ?? '') || wide.test(s[i + m.length] ?? '') ? '' : ' ';
});
async function clipToNote(sel) {
  const { entry, pdf } = current, text = docText(), page = pdf ? pageAt(sel.start) : 0;
  const src = {
    id: makeId(), key: entry.root?.key ?? null, path: entry.path, handle: entry.handle ?? null, noteKey: annKey(entry), page,
    quote: sel.text, start: sel.start,
    prefix: text.slice(Math.max(0, sel.start - CONTEXT), sel.start), suffix: text.slice(sel.end, sel.end + CONTEXT),
  };
  getSelection().removeAllRanges();
  $('sel-bar').hidden = true;
  await notesReady;
  await flushNote();
  const name = entry.path.split('/').pop();
  // 優先放進開著的筆記，其次是最近摘錄過這份文件的筆記，都沒有才新增
  const n = openNote ?? notes.find(x => x.sources.some(s => s.noteKey === src.noteKey)) ?? newNote(name.replace(/\.[^.]+$/, ''));
  const quote = esc(pdf && !pdf.office ? joinLines(sel.text) : sel.text).replace(/^/gm, '> ');
  const place = pdf?.sheet ? sheetPlace(pdf, textNodes().findLast(t => t.start <= sel.start).node) : page ? `第 ${page} 頁` : '';
  const label = esc(name + (place && ' ' + place)).replace(/\]/g, '\\]');
  n.text = (n.text.trimEnd() + `\n\n${quote}\n>\n> —— [${label}](#src-${src.id})\n\n`).trimStart();
  n.sources = [...n.sources, src];
  n.time = Date.now();
  const preview = n === openNote && !$('note-view').hidden;
  showNote(n, preview);
  openNotebook();
  await saveNote();
  $('note-text').scrollTop = $('note-text').scrollHeight;
  toast(`已加入筆記：${titleOf(n)}`);
}

async function goSource(src) {
  const isIt = p => !p.el.hidden && currentOf(p)?.entry.noteKey === src.noteKey;
  const pane = isIt(active) ? active : panes.find(isIt);
  if (pane) activatePane(pane);
  else {
    await ready;
    const root = roots.find(r => r.key === src.key);
    const loaded = root?.map?.get(src.path);
    if (loaded) await show(loaded);
    else if (src.key && (root?.handle || folderRecords.some(r => r.key === src.key))) await openRecent({ ...src, scroll: 0 });
    else if (src.handle) await openRecent({ ...src, key: null, scroll: 0 });
    else return toast(`請先開啟這份文件：${src.path}`);
    if (current?.entry.path !== src.path) return;
  }
  const at = locate(docText(), src);
  if (at < 0) {
    if (current.pdf && src.page) goPage(src.page);
    return toast('原文已變更，找不到摘錄的位置');
  }
  const r = textRange(at, at + src.quote.length);
  revealRange(r);
  if (!canHighlight) return;
  CSS.highlights.set('jump', new Highlight(r));
  setTimeout(() => CSS.highlights.delete('jump'), 2500);
}

/* ---------- 匯出／匯入 ---------- */
const safeName = s => s.replace(/[\\/:*?"<>|\n]/g, '_').slice(0, 80);
const asMarkdown = n => `# ${esc(titleOf(n))}\n\n${plainSources(n.text).trim()}\n`;
function exportNotes() {
  // 檔案的存取代碼無法匯出；其餘出處資料保留，匯入後仍可在同名資料夾中找到
  const data = JSON.stringify(notes.map(n => ({ ...n, sources: n.sources.map(({ handle, ...s }) => s) })))
    .replace(/</g, '\\u003c').replace(/>/g, '\\u003e');
  download(notes.map(asMarkdown).join('\n---\n\n') + `\n<!-- mdreader-notebook ${data} -->\n`, '筆記本.md');
}
async function importNotes(text) {
  const mark = '<!-- mdreader-notebook ', at = text.lastIndexOf(mark);
  let list;
  try {
    list = JSON.parse(text.slice(at + mark.length, text.lastIndexOf(' -->')));
    if (at < 0 || !Array.isArray(list)) throw 0;
  } catch { return toast('這個檔案沒有可匯入的筆記'); }
  let count = 0;
  for (const x of list) {
    if (!x || !clean(x.id)) continue;
    const n = {
      id: x.id, title: clean(x.title), text: clean(x.text), time: Number(x.time) || Date.now(),
      sources: (Array.isArray(x.sources) ? x.sources : []).filter(s => s && clean(s.id) && clean(s.path) && clean(s.quote)).map(s => ({
        id: s.id, key: clean(s.key) || null, path: s.path, handle: null, noteKey: clean(s.noteKey), page: Number(s.page) || 0,
        quote: s.quote, start: Number(s.start) || 0, prefix: clean(s.prefix), suffix: clean(s.suffix),
      })),
    };
    const old = notes.find(o => o.id === n.id);
    if (isBlank(n) || (old && old.time >= n.time)) continue;   // 已有相同或較新的版本
    // 保留本機原有的檔案存取代碼
    for (const s of n.sources) s.handle = old?.sources.find(o => o.id === s.id)?.handle ?? null;
    if (!await dbWrite('notebook', s => s.put(n))) return toast('筆記無法儲存');
    notes = [n, ...notes.filter(o => o !== old)];
    count++;
  }
  notes.sort(byTime);
  paintNotes();
  pingNotes();
  toast(count ? `已匯入 ${count} 則筆記` : '沒有新的筆記');
}

/* ---------- 事件 ---------- */
$('btn-notebook').onclick = () => openNotebook($('notebook').hidden);
$('btn-note-new').onclick = () => { showNote(newNote()); $('note-title').focus(); };
$('note-list').onclick = e => {
  const n = notes.find(x => x.id === e.target.closest('.note-item')?.dataset.id);
  if (n) showNote(n);
};
$('note-filter').oninput = paintNotes;
$('btn-note-back').onclick = leaveNote;
$('note-title').oninput = $('note-text').oninput = touchNote;
$('btn-note-view').onclick = () => setPreview($('note-view').hidden);
$('btn-note-export').onclick = () => {
  if (isBlank(openNote)) return toast('這則筆記沒有內容');
  download(asMarkdown(openNote), safeName(titleOf(openNote)) + '.md');
};
$('btn-note-delete').onclick = async () => {
  const n = openNote;
  if (!isBlank(n) && !confirm(`刪除「${titleOf(n)}」？刪除後無法復原。`)) return;
  clearTimeout(noteTimer);
  noteTimer = 0;
  if (!await dbWrite('notebook', s => s.delete(n.id))) return toast('無法刪除筆記');
  notes = notes.filter(x => x !== n);
  showNote(null);
  pingNotes();
};
$('note-view').onclick = e => {
  const btn = e.target.closest('[data-copy]');
  if (btn) return copyCode(btn);
  const a = e.target.closest('a[href]');
  if (!a) return;
  const href = a.getAttribute('href');
  if (isExternal(href)) { a.target = '_blank'; a.rel = 'noopener noreferrer'; return; }
  e.preventDefault();
  const src = openNote.sources.find(s => '#src-' + s.id === href);
  if (src) goSource(src);
};
$('btn-notes-export').onclick = exportNotes;
$('btn-notes-import').onclick = () => $('pick-notes').click();
$('pick-notes').onchange = async e => {
  const f = e.target.files[0];
  e.target.value = '';
  if (f) importNotes(decode(await f.arrayBuffer()));
};

const notesReady = loadNotes().then(paintNotes);
if (prefs.get('notebook') && innerWidth > 760) openNotebook();
