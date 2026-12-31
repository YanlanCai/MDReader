'use strict';
// PDF：以內嵌的 PDF.js 顯示。每頁為 .pdf-page，文字層一次建好，
// 因此搜尋、批改、畫筆與 Markdown 共用同一套程式；畫面 (canvas) 只畫看得到的頁。
const PRINT_SCALE = 200 / 72;              // 列印解析度約 200 dpi
const MAX_PIXELS = 16e6;                   // 單頁 canvas 上限，避免放大時耗盡記憶體
let pdfjs = null;                          // 載入中或已載入的 Promise
let pdfZoom = Math.min(4, Math.max(.4, Number(prefs.get('pdf-zoom')) || 1));   // 相對於符合欄寬

/* ---------- 函式庫 ---------- */
function loadPdfLib() {
  return pdfjs ??= (async () => {
    const holder = $('pdf-lib');
    const zipped = Uint8Array.from(atob(holder.textContent.trim()), c => c.charCodeAt(0));
    const data = await new Response(new Blob([zipped]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
    const index = JSON.parse(holder.dataset.index);      // 檔名 -> [位置, 長度]
    const part = name => new Uint8Array(data, ...index[name]);
    const url = name => URL.createObjectURL(new Blob([part(name)], { type: 'text/javascript' }));
    const lib = { ...await import(url('pdf.mjs')) };
    lib.workerUrl = url('pdf.worker.mjs');
    // 字型、中日韓編碼表與影像解碼器也取自內嵌資料，不連網
    lib.PackFactory = class {
      async fetch({ filename }) {
        if (!index[filename]) throw new Error(`缺少 ${filename}`);
        return part(filename).slice();
      }
    };
    return lib;
  })().catch(e => { pdfjs = null; throw e; });
}

function askPassword(wrong) {
  return new Promise(ok => {
    const box = $('pdf-password'), input = box.querySelector('input');
    box.querySelector('p').textContent = wrong ? '密碼不正確，請再試一次' : '這份 PDF 需要密碼才能開啟';
    input.value = '';
    box.returnValue = '';
    box.onclose = () => { ok(box.returnValue === 'ok' ? input.value : null); input.value = ''; };
    box.showModal();
  });
}

/* ---------- 載入 ---------- */
// alive()：使用者已改開其他文件時回傳 false，提早結束
async function openPdf(file, { alive, quiet }) {
  if (!quiet) toast('讀取 PDF 中…');
  const lib = await loadPdfLib();
  const worker = new Worker(lib.workerUrl);
  const port = new lib.PDFWorker({ port: worker });
  const task = lib.getDocument({
    worker: port,
    data: new Uint8Array(await file.arrayBuffer()),
    BinaryDataFactory: lib.PackFactory, useWorkerFetch: false,
    cMapUrl: 'pack/', cMapPacked: true, standardFontDataUrl: 'pack/', wasmUrl: 'pack/',
  });
  let refused = false;
  task.onPassword = async (reply, reason) => {
    const pw = await askPassword(reason === lib.PasswordResponses.INCORRECT_PASSWORD);
    if (pw === null) { refused = true; destroy(); } else reply(pw);
  };
  const destroy = () => task.destroy().catch(e => console.warn(e)).finally(() => { port.destroy(); worker.terminate(); });
  const pdf = { destroy, pages: [], headings: [], scale: 1, body: document.createElement('div') };
  try {
    const doc = pdf.doc = await task.promise;
    let next = 0, done = 0;
    const load = async () => {
      while (next < doc.numPages && alive()) {
        const i = next++;
        pdf.pages[i] = await buildPage(lib, doc, i);
        done++;
        if (!quiet && doc.numPages > 30 && done % 10 === 0) toast(`讀取 PDF 中… ${done} / ${doc.numPages} 頁`);
      }
    };
    await Promise.all(Array.from({ length: 6 }, load));
    if (alive()) {
      pdf.body.append(...pdf.pages.map(p => p.el));
      await buildOutline(pdf);
    }
    if (!quiet) $('toast').hidden = true;
    return pdf;
  } catch (e) {
    destroy();
    if (refused) throw Object.assign(new Error('未輸入密碼'), { friendly: '未輸入密碼，沒有開啟這份 PDF' });
    throw e;
  }
}

// 有些程式（含 Chrome 的「另存 PDF」）會把「一、行、用」等字記成部首專用碼，外觀相同卻搜尋不到，換回一般的字
const RADICALS = Object.fromEntries(['⺠民', '⻁虎', '⻄西', '⻅见', '⻆角', '⻉贝', '⻋车', '⻑長', '⻓长', '⻔门', '⻘青', '⻚页', '⻛风', '⻜飞', '⻝食', '⻢马', '⻣骨', '⻤鬼', '⻥鱼', '⻦鸟', '⻩黄', '⻬齐', '⻰龙'].map(p => [...p]));
const fixRadicals = s => s.replace(/[\u2e80-\u2fd5]/g, c => RADICALS[c] ?? c.normalize('NFKC'));

const percent = n => (n * 100).toFixed(3) + '%';
async function buildPage(lib, doc, i) {
  const page = await doc.getPage(i + 1);
  const view = page.getViewport({ scale: 1 });
  const box = document.createElement('div');
  box.className = 'pdf-page';
  box.dataset.page = i + 1;
  box.style.width = `calc(var(--total-scale-factor) * ${view.width}px)`;
  box.style.height = `calc(var(--total-scale-factor) * ${view.height}px)`;
  const text = document.createElement('div');
  text.className = 'textLayer';
  box.append(text);
  const [content, notes] = await Promise.all([page.getTextContent(), page.getAnnotations().catch(() => [])]);
  for (const it of content.items) if (it.str) it.str = fixRadicals(it.str);
  await new lib.TextLayer({ textContentSource: content, container: text, viewport: view }).render();
  // 換行補上空白字元，跨行的文字在搜尋與摘錄時才分得開
  for (const br of text.querySelectorAll('br')) br.before('\n');
  text.append('\n');
  const end = document.createElement('div');
  end.className = 'endOfContent';
  text.append(end);
  for (const n of notes) {
    if (n.subtype !== 'Link' || !(n.url || n.dest)) continue;
    const [x1, y1] = view.convertToViewportPoint(n.rect[0], n.rect[1]);
    const [x2, y2] = view.convertToViewportPoint(n.rect[2], n.rect[3]);
    const a = document.createElement('a');
    a.className = 'pdf-link';
    a.href = n.url || '#';
    if (n.url) a.title = n.url;
    else a.dest = n.dest;
    Object.assign(a.style, {
      left: percent(Math.min(x1, x2) / view.width), top: percent(Math.min(y1, y2) / view.height),
      width: percent(Math.abs(x2 - x1) / view.width), height: percent(Math.abs(y2 - y1) / view.height),
    });
    box.append(a);
  }
  return { el: box, page, width: view.width, height: view.height, view, canvas: null, task: null, want: 0 };
}

// 目的地 -> { page: 索引, y: 頁內比例 }
async function resolveDest(pdf, dest) {
  if (pdf.office) return officeDest(pdf, dest);
  try {
    if (typeof dest === 'string') dest = await pdf.doc.getDestination(dest);
    if (!Array.isArray(dest)) return null;
    const page = typeof dest[0] === 'object' ? await pdf.doc.getPageIndex(dest[0]) : dest[0];
    const p = pdf.pages[page];
    if (!p) return null;
    const kind = dest[1]?.name;
    const top = kind === 'XYZ' ? dest[3] : /^FitB?H$/.test(kind) ? dest[2] : null;
    const y = Number.isFinite(top) ? p.view.convertToViewportPoint(0, top)[1] / p.height : 0;
    return { page, y: Math.min(1, Math.max(0, y)) };
  } catch { return null; }
}
// 大綱取自 PDF 書籤；沒有書籤時列出頁碼
async function buildOutline(pdf) {
  const list = [];
  const walkItems = async (items, level) => {
    let first = null;
    for (const it of items) {
      const row = { title: fixRadicals(it.title).trim() || '（未命名）', level, at: it.dest && await resolveDest(pdf, it.dest) };
      list.push(row);
      const child = await walkItems(it.items || [], level + 1);
      row.at ||= child;
      first ||= row.at;
    }
    return first;
  };
  await walkItems(await pdf.doc.getOutline().catch(() => null) || [], 1);
  makeHeadings(pdf, list.some(r => r.at) ? list.filter(r => r.at) : pageRows(pdf));
}
const pageRows = pdf => pdf.pages.map((p, page) => ({ title: `第 ${page + 1} 頁`, level: 1, at: { page, y: 0 } }));
// rows：{ title, level, at }，在各頁放上定位點
function makeHeadings(pdf, rows) {
  pdf.headings = rows.map((r, i) => {
    const a = document.createElement('div');
    a.className = 'pdf-anchor';
    a.dataset.slug = 'pdf-' + i;
    a.dataset.level = r.level;
    a.dataset.title = r.title;
    a.style.top = percent(r.at.y);
    a.at = r.at;
    pdf.pages[r.at.page].el.append(a);
    return a;
  });
}

// 由頁面位置換算，不直接量測定位點，否則畫面外的頁也會被迫排版
function headingTop(h) {
  if (!h.at) return h.getBoundingClientRect().top;
  const r = h.parentElement.getBoundingClientRect();
  return r.top + r.height * h.at.y;
}

function closePdf(pdf) {
  if (!pdf) return;
  pdf.closed = true;
  pdf.watch?.disconnect();
  clearTimeout(pdf.timer);
  for (const p of pdf.pages) if (p) dropPage(p);
  pdf.destroy();
}

/* ---------- 顯示 ---------- */
function dropPage(p) {
  p.want = 0;
  p.task?.cancel();
  p.task = null;
  if (p.canvas) { p.canvas.width = p.canvas.height = 0; p.canvas.remove(); }
  p.canvas = null;
}
async function paintPage(pdf, p) {
  const want = Math.min(pdf.scale * Math.min(3, devicePixelRatio || 1), Math.sqrt(MAX_PIXELS / (p.width * p.height)));
  if (p.want === want) return;
  p.want = want;
  p.task?.cancel();
  const view = p.page.getViewport({ scale: want });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.floor(view.width));
  canvas.height = Math.max(1, Math.floor(view.height));
  const task = p.task = p.page.render({ canvas, viewport: view });
  try { await task.promise; } catch (e) {
    if (e.name !== 'RenderingCancelledException') console.warn('頁面無法繪製', e);
    return;
  } finally { if (p.task === task) p.task = null; }
  if (p.want !== want) return;
  if (p.canvas) { p.canvas.width = 0; p.canvas.remove(); }
  p.canvas = canvas;                       // 畫好才換上，縮放時不閃爍
  p.el.prepend(canvas);
}

// 內容放進 pane 後呼叫
function mountPdf(pane, pdf) {
  fitPdf(pane, pdf);
  centerPage(pane.main, pdf.pages[0].el);
  if (pdf.office) return;                  // 內容已是 HTML，不需逐頁繪製
  const byEl = new Map(pdf.pages.map(p => [p.el, p]));
  pdf.watch = new IntersectionObserver(list => {
    for (const { target, isIntersecting } of list) {
      const p = byEl.get(target);
      p.near = isIntersecting;
      if (isIntersecting) paintPage(pdf, p); else dropPage(p);
    }
  }, { root: pane.main, rootMargin: '75% 0px' });
  for (const p of pdf.pages) pdf.watch.observe(p.el);
}
// 頁面大小不一時，讓指定的頁水平置中；比欄寬的頁則對齊左緣
function centerPage(main, page) {
  const a = page.getBoundingClientRect(), b = main.getBoundingClientRect();
  main.scrollLeft += a.left - b.left - Math.max(0, (main.clientWidth - a.width) / 2);
}
// 縮放：版面全部以同一比例縮放，所以捲動位置可直接換算
function fitPdf(pane, pdf = currentOf(pane)?.pdf) {
  if (!pdf || !pane.main.clientWidth) return;
  // 工作表寬度不一，以原尺寸為準，太寬時左右捲動
  const fit = pdf.sheet ? 1 / PT : Math.min(1000, pane.main.clientWidth - 24) / pdf.pages[0].width;
  const scale = Math.max(.1, fit * pdfZoom);
  const ratio = scale / pdf.scale;
  const { main } = pane, top = main.scrollTop, left = main.scrollLeft, middle = main.scrollLeft + (pdf.paneWidth ?? main.clientWidth) / 2;
  pdf.paneWidth = main.clientWidth;
  if (pdf.placed && Math.abs(ratio - 1) < .001) {
    if (!pdf.sheet) main.scrollLeft = middle - main.clientWidth / 2;
    if (pdf.sheet) sheetHead(pane);
    return;
  }
  pdf.scale = scale;
  pane.doc.style.setProperty('--total-scale-factor', scale);
  if (pdf.placed) {
    main.scrollTop = top * ratio;
    main.scrollLeft = pdf.sheet ? left * ratio : middle * ratio - main.clientWidth / 2;
    clearTimeout(pdf.timer);
    if (!pdf.office) pdf.timer = setTimeout(() => { for (const p of pdf.pages) if (p.near) paintPage(pdf, p); }, 150);
  }
  pdf.placed = true;
  if (pdf.sheet) sheetHead(pane);
  queueInk(pane);
}
for (const p of panes) new ResizeObserver(() => fitPdf(p)).observe(p.main);

function zoomPdf(d) {
  pdfZoom = Math.min(4, Math.max(.4, Math.round((pdfZoom + d * .1) * 10) / 10));
  prefs.set('pdf-zoom', pdfZoom);
  panes.forEach(p => fitPdf(p));
}

// 捲動位置以 100% 大小記錄，視窗寬度不同時仍回到同一處
// 影片則記錄播放到第幾秒
const scrollPos = () => (current?.media ? mediaPos(current.media) : Math.round($('main').scrollTop / (current?.pdf?.scale ?? 1)));

/* ---------- 頁碼 ---------- */
function pageNow() {
  const line = $('main').getBoundingClientRect().top + $('main').clientHeight / 3;
  const i = current.pdf.pages.findLastIndex(p => p.el.getBoundingClientRect().top <= line);
  return Math.max(0, i) + 1;
}
function paintPageNo() {
  $('page-box').hidden = !current?.pdf;
  if (!current?.pdf) return;
  $('page-total').textContent = '/ ' + current.pdf.pages.length;
  if (document.activeElement !== $('page-no')) $('page-no').value = pageNow();
}
function goPage(n, y = 0, x = 0) {
  const { pages } = current.pdf;
  const p = pages[Math.min(pages.length, Math.max(1, Math.round(n) || 1)) - 1];
  const top = () => p.el.getBoundingClientRect().top + p.el.offsetHeight * y - $('main').getBoundingClientRect().top;
  $('main').scrollTop += top() - 8;
  if (current.pdf.sheet) {
    sheetHead(active);
    const cover = sheetCover();
    if (cover) $('main').scrollTop += top() - cover - 8;
  }
  centerPage($('main'), p.el);
  if (x) $('main').scrollLeft += Math.max(0, x * current.pdf.scale * PT - $('main').clientWidth / 2);
}
$('page-no').onkeydown = e => {
  if (e.key !== 'Enter') return;
  goPage(Number(e.target.value));
  e.target.blur();
};
$('page-no').onfocus = e => e.target.select();
$('page-no').onblur = paintPageNo;
async function goDest(dest) {
  const pdf = current.pdf, at = await resolveDest(pdf, dest);
  if (current?.pdf !== pdf) return;
  if (at) goPage(at.page + 1, at.y, at.x);
  else toast('找不到連結的位置');
}

// 選取時讓空白處不會一路選到頁首
for (const p of panes) p.doc.addEventListener('pointerdown', e => {
  e.target.closest('.textLayer')?.classList.add('selecting');
});
for (const type of ['pointerup', 'pointercancel', 'blur']) addEventListener(type, () => {
  for (const t of document.querySelectorAll('.textLayer.selecting')) t.classList.remove('selecting');
});

/* ---------- 列印 ---------- */
// 畫面只畫看得到的頁，列印前先把每頁轉成圖片，並讓紙張大小跟著 PDF
let printingPdf = false;
async function printPdf() {
  if (printingPdf) return;
  printingPdf = true;
  const pdf = current.pdf, urls = [], images = [], rules = new Map();
  const theme = document.documentElement.dataset.theme;
  const style = document.createElement('style');
  const nameSheet = p => {
    // 工作表以固定大小的紙列印，四周留白
    const edge = p.paper ? 28 : 0, { width, height } = p.paper ?? p;
    const size = `${(width + edge * 2).toFixed(2)}pt ${(height + edge * 2 + (edge && 1)).toFixed(2)}pt; margin: ${edge}pt`;
    if (!rules.has(size)) rules.set(size, 'pdf' + rules.size);
    p.el.style.page = rules.get(size);
  };
  try {
    for (const [i, p] of pdf.pages.entries()) {
      if (pdf.office) { nameSheet(p); continue; }
      if (i % 5 === 0) toast(`準備列印… ${i + 1} / ${pdf.pages.length} 頁`);
      const view = p.page.getViewport({ scale: Math.min(PRINT_SCALE, Math.sqrt(MAX_PIXELS / (p.width * p.height))) });
      const canvas = document.createElement('canvas');
      canvas.width = Math.floor(view.width);
      canvas.height = Math.floor(view.height);
      await p.page.render({ canvas, viewport: view, intent: 'print' }).promise;
      const blob = await new Promise(ok => canvas.toBlob(ok));
      canvas.width = 0;
      if (current?.pdf !== pdf) return toast('已改開其他文件，取消列印');
      const img = document.createElement('img');
      img.className = 'pdf-print';
      img.alt = '';
      urls.push(img.src = URL.createObjectURL(blob));
      images.push(img);
      p.el.prepend(img);
      await img.decode();
      nameSheet(p);
    }
    style.textContent = [...rules].map(([size, name]) => `@page ${name} { size: ${size}; }`).join('\n');
    document.head.append(style);
    $('toast').hidden = true;
    if (theme === 'dark') setTheme('light');
    print();
  } catch (e) {
    console.error(e);
    if (!pdf.closed) toast('無法列印：' + e.message);
  } finally {
    setTheme(theme);
    style.remove();
    images.forEach(i => i.remove());
    urls.forEach(u => URL.revokeObjectURL(u));
    for (const p of pdf.pages) p.el.style.page = '';
    printingPdf = false;
  }
}
addEventListener('keydown', e => {
  if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'p' && current?.pdf) { e.preventDefault(); printPdf(); }
});
