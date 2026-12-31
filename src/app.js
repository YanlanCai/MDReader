'use strict';
const DOCS = /\.(md|markdown|mdown|mkd|pdf|do[ct][xm]?|pp[ts][xm]?|pot[xm]?|xls[xm]?|xlt[xm]?|png|jpe?g|jfif|gif|webp|avif|bmp|ico|svg|mp4|m4v|webm|ogv|mov|mkv)$/i;     // 可開啟的檔案
const PDF = /\.pdf$/i;
const SKIP_DIRS = new Set(['node_modules', '.git', '.svn', '.vs', '.idea']);
const MAX_FILES = 20000;

// entry = { path, handle?, file?, root? }；有 handle 才能偵測檔案變更，root 為所屬資料夾（見 library.js）
let current = null;     // { entry, modified, pdf?, media? }；pdf 見 pdf.js，Office 檔也用它（見 office.js）；media 見 media.js
let headings = [];
let blobUrls = [];
let renderId = 0;

/* ---------- 偏好設定 ---------- */
const prefs = {
  get(k) { try { return localStorage.getItem('mdreader.' + k); } catch { return null; } },
  set(k, v) { try { localStorage.setItem('mdreader.' + k, v); } catch { /* 無法儲存時忽略 */ } },
};
function setTheme(t) {
  document.documentElement.dataset.theme = t;
  $('btn-theme').textContent = t === 'dark' ? '淺色' : '深色';
}
function setSize(n) {
  const size = Math.min(28, Math.max(12, n));
  document.documentElement.style.setProperty('--size', size + 'px');
  return size;
}
let fontSize = setSize(Number(prefs.get('size')) || 16);
setTheme(prefs.get('theme') || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'));

let toastTimer;
function toast(msg) {
  $('toast').textContent = msg;
  $('toast').hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { $('toast').hidden = true; }, 3500);
}

/* ---------- Markdown ---------- */
// CommonMark 不會把「**重點：**後文」視為粗體（標點緊鄰中文字），這裡補上
const PUNCT = /^[\p{P}\p{S}]|[\p{P}\p{S}]$/u;
marked.use({
  gfm: true,
  extensions: [{
    name: 'cjkStrong',
    level: 'inline',
    start: src => { const i = src.indexOf('**'); return i < 0 ? undefined : i; },
    tokenizer(src) {
      // 內容可含行內程式碼（其中的 ** 不算結尾）與單個 *
      const m = /^\*\*(?=[^\s*])((?:`[^`\n]*`|[^*`\n]|(?<!\*)\*(?!\*))+)(?<![\s\\])\*\*(?!\*)/.exec(src);
      if (!m || !PUNCT.test(m[1])) return;
      return { type: 'cjkStrong', raw: m[0], tokens: this.lexer.inlineTokens(m[1]) };
    },
    renderer(token) { return `<strong>${this.parser.parseInline(token.tokens)}</strong>`; },
  }],
});

function decode(buf) {
  const b = new Uint8Array(buf);
  if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(buf);
  if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(buf);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch { return new TextDecoder('big5').decode(buf); }
}

function toDom(text) {
  // YAML front matter 以程式碼區塊呈現，避免被誤解析成標題
  text = text.replace(/^---\r?\n([\s\S]*?)\r?\n---[ \t]*(?:\r?\n|$)/, (all, yaml) =>
    /^[\w-]+\s*:/m.test(yaml) ? '```yaml\n' + yaml + '\n```\n\n' : all);
  const clean = DOMPurify.sanitize(marked.parse(text), {
    SANITIZE_NAMED_PROPS: true,           // 文件內的 id 加前綴，不與介面衝突
    FORBID_TAGS: ['style', 'form', 'button', 'textarea', 'select'],
    FORBID_ATTR: ['style', 'srcset'],
  });
  // DOMParser 產生的文件不會載入圖片，可先改寫路徑再插入頁面
  return new DOMParser().parseFromString(clean, 'text/html').body;
}

function slugify(s) {
  return s.trim().toLowerCase().replace(/[^\p{L}\p{M}\p{N}\s_-]/gu, '').replace(/\s/g, '-');
}
function safeDecode(s) { try { return decodeURIComponent(s); } catch { return s; } }
const isExternal = u => /^([a-z][a-z\d+.-]*:|\/\/)/i.test(u);

// 以目前文件為基準解析相對路徑；開頭為 / 時以資料夾根目錄為基準
function resolvePath(base, rel) {
  rel = safeDecode(rel.split(/[?#]/)[0]).replace(/\\/g, '/');
  const out = rel.startsWith('/') ? [] : base.split('/').slice(0, -1);
  for (const p of rel.split('/')) {
    if (p === '..') out.pop();
    else if (p && p !== '.') out.push(p);
  }
  return out.join('/');
}
const getFile = e => (e.handle ? e.handle.getFile() : Promise.resolve(e.file));

async function fixImages(body, entry, urls) {
  await Promise.all([...body.querySelectorAll('img')].map(async img => {
    const src = img.getAttribute('src') || '';
    if (isExternal(src)) return;
    const hit = entry.root?.map.get(resolvePath(entry.path, src));
    try {
      if (!hit) throw 0;
      const url = URL.createObjectURL(await getFile(hit));
      urls.push(url);
      img.src = url;
    } catch {
      const s = document.createElement('span');
      s.className = 'missing';
      s.textContent = `圖片未載入：${img.alt || src}` + (entry.root ? '' : '（請改用「開啟資料夾」）');
      img.replaceWith(s);
    }
  }));
}

function decorate(body) {
  for (const code of body.querySelectorAll('pre > code')) {
    const lang = /language-(\S+)/.exec(code.className)?.[1];
    if (lang && hljs.getLanguage(lang)) {
      code.innerHTML = hljs.highlight(code.textContent, { language: lang, ignoreIllegals: true }).value;
    }
    const wrap = document.createElement('div');
    wrap.className = 'code';
    code.parentElement.replaceWith(wrap);
    const btn = document.createElement('button');
    btn.textContent = '複製';
    btn.dataset.copy = '';
    const pre = document.createElement('pre');
    pre.append(code);
    wrap.append(pre, btn);
  }
  for (const t of body.querySelectorAll('table')) {
    const wrap = document.createElement('div');
    wrap.className = 'table';
    t.replaceWith(wrap);
    wrap.append(t);
  }
  const seen = new Map();
  for (const h of body.querySelectorAll('h1,h2,h3,h4,h5,h6')) {
    const base = slugify(h.textContent);
    const n = seen.get(base) || 0;
    seen.set(base, n + 1);
    h.dataset.slug = n ? `${base}-${n}` : base;
  }
}

// 標題可能是 Markdown 的 h1–h6，或 PDF 書籤的定位點
const headingText = h => h.dataset.title ?? h.textContent;

// 依標題層級建立樹狀大綱；收合狀態記在 entry 上，自動更新或切回文件時保留
let tocLinks = [];
let tocOn = null;
const tocClosed = () => current.entry.tocClosed;
function paintToc() {
  tocOn = null;
  tocLinks = [];
  $('toc').replaceChildren();
  const stack = [{ level: 0, kids: $('toc') }];
  headings.forEach((h, i) => {
    const level = +(h.dataset.level ?? h.tagName[1]);
    while (stack.at(-1).level >= level) stack.pop();
    const node = document.createElement('div');
    node.className = 'toc-node';
    const row = document.createElement('div');
    row.className = 'toc-row';
    const toggle = document.createElement('button');
    toggle.dataset.slug = h.dataset.slug;
    const a = document.createElement('a');
    a.href = '#';
    a.dataset.i = i;
    a.textContent = a.title = headingText(h);
    row.append(toggle, a);
    const kids = document.createElement('div');
    kids.className = 'toc-kids';
    node.append(row, kids);
    stack.at(-1).kids.append(node);
    stack.push({ level, kids });
    tocLinks.push(a);
  });
  $('toc-box').hidden = !headings.length;
  if (current && !current.entry.tocClosed) {   // 第一次開啟：預設收合
    current.entry.tocClosed = new Set();
    closeToc(true);
  }
  syncToc();
}
function syncToc() {
  let nested = false, closed = false;
  for (const node of $('toc').querySelectorAll('.toc-node')) {
    const [row, kids] = node.children;
    const toggle = row.firstChild;
    const has = kids.childElementCount > 0;
    const shut = has && tocClosed().has(toggle.dataset.slug);
    toggle.disabled = !has;
    toggle.setAttribute('aria-expanded', !shut);
    toggle.setAttribute('aria-label', `${shut ? '展開' : '收合'} ${row.lastChild.textContent}`);
    kids.hidden = shut;
    nested ||= has;
    closed ||= shut;
  }
  $('btn-toc').hidden = !nested;
  $('btn-toc').textContent = closed ? '全部展開' : '全部收合';
  spy();
}
function closeToc(initial) {
  const all = [...$('toc').querySelectorAll('.toc-row button')].filter(b => b.closest('.toc-node').lastChild.childElementCount);
  // 只有一個最上層標題（書名）時保留它展開，才看得到各章
  const keep = $('toc').childElementCount === 1 && (initial || all.length > 1) ? 1 : 0;
  for (const b of all.slice(keep)) tocClosed().add(b.dataset.slug);
}
function toggleTocAll() {
  if (tocClosed().size) tocClosed().clear();
  else closeToc();
  syncToc();
}

// 標示目前讀到的段落；該項被收合時改標示看得到的上層
function spy() {
  paintPageNo();
  const limit = $('main').getBoundingClientRect().top + 80;
  let on = 0;
  headings.forEach((h, i) => { if (headingTop(h) <= limit) on = i; });
  let a = tocLinks[on];
  for (let k = a?.closest('.toc-kids'); k; k = k.parentElement.closest('.toc-kids')) {
    if (k.hidden) a = k.previousElementSibling.lastChild;
  }
  if (a === tocOn) return;
  tocOn?.classList.remove('on');
  a?.classList.add('on');
  a?.scrollIntoView({ block: 'nearest' });
  tocOn = a;
}

function goAnchor(hash) {
  const id = safeDecode(hash.replace(/^#/, ''));
  if (!id) { $('main').scrollTop = 0; return; }
  if (current.media) return;
  if (current.pdf) {
    const page = /(?:^|&)page=(\d+)/i.exec(id);
    return page ? goPage(+page[1]) : goDest(id);
  }
  const target = headings.find(h => h.dataset.slug === id || h.dataset.slug === id.toLowerCase())
    || $('doc').querySelector(`[id="${CSS.escape('user-content-' + id)}"],[name="${CSS.escape('user-content-' + id)}"]`);
  if (target) target.scrollIntoView();
  else toast(`找不到段落：${id}`);
}

/* ---------- 開啟 ---------- */
async function show(entry, { hash, keepScroll, scroll: savedScroll = 0, reveal, pane = active } = {}) {
  const id = ++renderId;
  const urls = [];
  pane.render = id;
  let file, body, pdf, media;
  try {
    file = await getFile(entry);
    if (PDF.test(entry.path)) {
      pdf = await openPdf(file, { alive: () => id === pane.render, quiet: keepScroll });
      body = pdf.body;
    } else if (OFFICE.test(entry.path)) {
      pdf = await openOffice(file, entry.path, { alive: () => id === pane.render, quiet: keepScroll });
      body = pdf.body;
    } else if (isMedia(entry.path)) {
      media = await openMedia(file, entry.path, urls);
      body = media.body;
    } else {
      body = toDom(decode(await file.arrayBuffer()));
      decorate(body);
      await fixImages(body, entry, urls);
      await renderDiagrams(body);
    }
    entry.noteKey ??= await noteKeyFor(entry, body.textContent);
  } catch (e) {
    console.error(e);
    urls.forEach(u => URL.revokeObjectURL(u));
    closePdf(pdf);
    if (id === pane.render) toast(e.friendly ?? `無法讀取 ${entry.path}`);
    return;
  }
  if (id !== pane.render) { urls.forEach(u => URL.revokeObjectURL(u)); closePdf(pdf); return; }
  withPane(pane, () => {
    beforeShow(entry);
    blobUrls.forEach(u => URL.revokeObjectURL(u));
    blobUrls = urls;
    closePdf(current?.pdf);
    const scroll = $('main').scrollTop;
    const old = keepScroll && current?.media?.video ? current.media.el : null;
    const play = old ? { at: old.currentTime, playing: !old.paused } : { at: savedScroll };
    // 還原位置時關閉瀏覽器的捲動補償，否則上方圖片載入會把位置往下推
    $('main').style.overflowAnchor = savedScroll ? 'none' : '';
    $('doc').replaceChildren(...body.childNodes);
    $('doc').hidden = false;
    $('doc').classList.toggle('pdf', !!pdf);
    $('doc').classList.toggle('office', !!pdf?.office);
    $('doc').classList.toggle('media', !!media);
    $('doc').classList.toggle('video', !!media?.video);
    $('empty').hidden = true;
    current = { entry, modified: file.lastModified, pdf, media };
    if (pdf) mountPdf(pane, pdf);
    if (media) mountMedia(pane, media, play);
    sheetHead(pane);
    $('main').scrollTop = keepScroll ? scroll : savedScroll * (pdf?.scale ?? 1);
    headings = pdf?.headings ?? [...$('doc').querySelectorAll('[data-slug]')];
    afterShow(entry);
    refreshChrome();
    if (hash) goAnchor(hash);
    if (reveal && !background) markCurrentFile(entry, true);
    if (!keepScroll) remember(entry, scrollPos());
  });
  if (keepScroll) return;
  // 圖片載入後高度才確定，期間使用者沒有捲動的話再定位一次
  if (savedScroll && !pdf && !media) {
    const at = pane.main.scrollTop;
    await Promise.allSettled([...pane.doc.querySelectorAll('img[src^="blob:"]')].map(i => i.decode()));
    if (id !== pane.render) return;
    if (pane.main.scrollTop === at) pane.main.scrollTop = savedScroll;
    pane.main.style.overflowAnchor = '';
  }
}

async function pick(picker, fallbackInput) {
  if (!window[picker]) return $(fallbackInput).click();
  try {
    const r = await window[picker](picker === 'showOpenFilePicker' ? {
      types: [{ description: 'Markdown、PDF、Office、圖片、影片', accept: { 'text/markdown': ['.md', '.markdown', '.mdown', '.mkd'], 'text/plain': ['.txt'], 'application/pdf': ['.pdf'],
        'application/msword': ['.doc', '.dot'], 'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx', '.docm', '.dotx', '.dotm'],
        'application/vnd.ms-powerpoint': ['.ppt', '.pps', '.pot'], 'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx', '.pptm', '.ppsx', '.ppsm', '.potx'],
        'application/vnd.ms-excel': ['.xls', '.xlt'], 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx', '.xlsm', '.xltx', '.xltm'],
        'image/*': ['.png', '.jpg', '.jpeg', '.jfif', '.gif', '.webp', '.avif', '.bmp', '.ico', '.svg'], 'video/*': ['.mp4', '.m4v', '.webm', '.ogv', '.mov', '.mkv'] } }],
    } : {});
    await openHandle(Array.isArray(r) ? r[0] : r);
  } catch (e) {
    if (e.name === 'AbortError') return;
    console.error(e);
    toast('無法開啟：' + e.message);
  }
}
const pickFile = () => pick('showOpenFilePicker', 'pick-file');

/* ---------- 事件 ---------- */
$('btn-file').onclick = pickFile;
$('btn-folder').onclick = () => pick('showDirectoryPicker', 'pick-folder');
$('pick-file').onchange = e => {
  const f = e.target.files[0];
  if (f) openSingle({ path: f.name, file: f });
  e.target.value = '';
};
$('pick-folder').onchange = e => {
  const list = [];
  for (const f of e.target.files) {
    const parts = f.webkitRelativePath.split('/').slice(1);
    if (parts.some(p => SKIP_DIRS.has(p))) continue;
    list.push([parts.join('/'), f]);
  }
  if (list.length) addFolderFiles(e.target.files[0].webkitRelativePath.split('/')[0], list);
  e.target.value = '';
};
// 左右面板調整寬度：拖曳、方向鍵、按兩下還原；上限 60% 由 CSS 處理，視窗縮小時不改掉設定值
function resizable(id, normal, min, onRight) {
  const panel = $(id), bar = $(id + '-resize');
  const apply = w => document.documentElement.style.setProperty('--' + id, w + 'px');
  const set = n => {
    const w = Math.round(Math.max(min, Math.min(n, innerWidth * .6)));
    apply(w);
    return w;
  };
  const save = n => prefs.set(id + '-width', set(n));
  const saved = Number(prefs.get(id + '-width') ?? 0);
  if (saved >= min) apply(saved);
  const stop = () => {
    if (!bar.classList.contains('dragging')) return;
    bar.classList.remove('dragging');
    save(panel.offsetWidth);
  };
  bar.onpointerdown = e => {
    if (e.button) return;
    e.preventDefault();
    bar.setPointerCapture(e.pointerId);
    bar.classList.add('dragging');
  };
  bar.onpointermove = e => {
    if (!bar.classList.contains('dragging')) return;
    const r = panel.getBoundingClientRect();
    set(onRight ? r.right - e.clientX : e.clientX - r.left);
  };
  bar.onpointerup = bar.onpointercancel = stop;
  bar.ondblclick = () => save(normal);
  bar.onkeydown = e => {
    const d = { ArrowLeft: -20, ArrowRight: 20 }[e.key];
    if (d) { e.preventDefault(); save(panel.offsetWidth + (onRight ? -d : d)); }
  };
}
// 「review」這個設定名稱已用來記錄面板是否開啟，寬度另存為 *-width；沿用先前存在 side 的寬度
if (!prefs.get('side-width') && prefs.get('side')) prefs.set('side-width', prefs.get('side'));
resizable('side', 280, 160, false);
resizable('review', 300, 220, true);
resizable('notebook', 360, 260, true);

// 左側檔案區與大綱區的高度比例（檔案區所佔百分比）
{
  const bar = $('side-split');
  const set = n => {
    const p = Math.round(Math.max(15, Math.min(85, n)) * 10) / 10;
    document.documentElement.style.setProperty('--files', p);
    return p;
  };
  let now = set(Number(prefs.get('side-split')) || 50);
  const save = n => { now = set(n); prefs.set('side-split', now); };
  bar.onpointerdown = e => {
    if (e.button) return;
    e.preventDefault();
    bar.setPointerCapture(e.pointerId);
    bar.classList.add('dragging');
  };
  bar.onpointermove = e => {
    if (!bar.classList.contains('dragging')) return;
    const r = $('side').getBoundingClientRect();
    now = set((e.clientY - r.top) / r.height * 100);
  };
  bar.onpointerup = bar.onpointercancel = () => {
    if (!bar.classList.contains('dragging')) return;
    bar.classList.remove('dragging');
    save(now);
  };
  bar.ondblclick = () => save(50);
  bar.onkeydown = e => {
    const d = { ArrowUp: -5, ArrowDown: 5 }[e.key];
    if (d) { e.preventDefault(); save(now + d); }
  };
}
$('btn-side').onclick = () => { $('side').hidden = !$('side').hidden; };
$('btn-theme').onclick = () => {
  const t = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark';
  setTheme(t);
  prefs.set('theme', t);
  redrawDiagrams();
};
const resize = d => {
  if (current?.pdf) return zoomPdf(d);
  if (current?.media) return zoomMedia(d);
  fontSize = setSize(fontSize + d); prefs.set('size', fontSize);
};
$('btn-smaller').onclick = () => resize(-1);
$('btn-larger').onclick = () => resize(1);

$('btn-toc').onclick = toggleTocAll;
$('toc').onclick = e => {
  const toggle = e.target.closest('button');
  if (toggle) {
    const set = tocClosed(), slug = toggle.dataset.slug;
    if (!set.delete(slug)) set.add(slug);
    return syncToc();
  }
  const a = e.target.closest('a');
  if (!a) return;
  e.preventDefault();
  const h = headings[a.dataset.i];
  if (h.at) goPage(h.at.page + 1, h.at.y);
  else h.scrollIntoView();
};
async function copyCode(btn) {
  try {
    await navigator.clipboard.writeText(btn.closest('.diagram')?.dataset.code ?? btn.previousElementSibling.textContent);
    btn.textContent = '已複製';
  } catch { btn.textContent = '複製失敗'; }
  setTimeout(() => { btn.textContent = '複製'; }, 1500);
}
const onDocClick = async e => {
  const btn = e.target.closest('[data-copy]');
  if (btn) return copyCode(btn);
  const a = e.target.closest('a[href]');
  if (!a) {
    const mark = e.target.closest('mark[data-an]');
    if (mark && getSelection().isCollapsed) focusCard(mark.dataset.an);
    return;
  }
  if (a.dest) { e.preventDefault(); return goDest(a.dest); }
  const href = a.getAttribute('href');
  if (href.startsWith('#')) { e.preventDefault(); return goAnchor(href); }
  if (isExternal(href)) { a.setAttribute('target', '_blank'); a.setAttribute('rel', 'noopener noreferrer'); return; }
  e.preventDefault();
  const path = resolvePath(current.entry.path, href);
  const hit = current.entry.root?.map.get(path);
  if (!hit) return toast(current.entry.root ? `資料夾內找不到：${path}` : '要開啟相對連結，請先用「開啟資料夾」');
  if (!DOCS.test(path)) return toast(`不支援這種檔案：${path}`);
  (e.ctrlKey || e.metaKey ? showInOther : show)(hit, { hash: href.includes('#') ? href.slice(href.indexOf('#')) : '', reveal: true });
};
for (const p of panes) p.doc.onclick = onDocClick;
let ticking = false;
for (const p of panes) p.main.onscroll = () => {
  if (ticking || p !== active) return;
  ticking = true;
  requestAnimationFrame(() => { ticking = false; spy(); });
};
addEventListener('keydown', e => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'o') { e.preventDefault(); pickFile(); }
});

let depth = 0;
addEventListener('dragenter', () => { depth++; document.body.classList.add('drag'); });
addEventListener('dragleave', () => { if (--depth <= 0) { depth = 0; document.body.classList.remove('drag'); } });
addEventListener('dragover', e => e.preventDefault());
addEventListener('drop', async e => {
  e.preventDefault();
  depth = 0;
  document.body.classList.remove('drag');
  const items = [...e.dataTransfer.items].filter(i => i.kind === 'file');
  // 必須在第一個 await 之前全部取得，之後 dataTransfer 就失效
  const drops = items.map(i => ({
    file: i.getAsFile(),
    isDir: i.webkitGetAsEntry?.()?.isDirectory,
    handle: Promise.resolve(i.getAsFileSystemHandle?.()).catch(err => { console.warn(err); }),
  }));
  for (const d of drops) {
    const h = await d.handle;
    if (h) await openHandle(h);
    else if (d.isDir) toast('此瀏覽器不支援拖入資料夾，請用「開啟資料夾」');
    else if (d.file) await openSingle({ path: d.file.name, file: d.file });
  }
});

// 檔案在外部編輯器存檔後自動更新
setInterval(() => { if (!document.hidden) panes.forEach(checkChanged); }, 1500);
async function checkChanged(p) {
  const c = currentOf(p);
  if (!c?.entry.handle) return;
  try {
    const f = await c.entry.handle.getFile();
    if (c === currentOf(p) && f.lastModified !== c.modified) {
      c.modified = f.lastModified;
      await show(c.entry, { keepScroll: true, pane: p });
    }
  } catch { /* 編輯器存檔途中可能短暫讀不到，下次再試 */ }
}
