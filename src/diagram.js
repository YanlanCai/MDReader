'use strict';
// Mermaid 圖表：函式庫以 gzip+base64 內嵌，文件含圖表時才解壓載入
let mermaidReady = null;
let diagramSeq = 0;

function loadMermaid() {
  return mermaidReady ??= (async () => {
    const bytes = Uint8Array.from(atob($('mermaid-lib').textContent.trim()), c => c.charCodeAt(0));
    const code = await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'))).text();
    const s = document.createElement('script');
    s.textContent = code;
    document.head.append(s);
    s.remove();
    if (!window.mermaid) throw new Error('Mermaid 載入失敗');
  })();
}

async function drawDiagram(code) {
  mermaid.initialize({
    startOnLoad: false,
    securityLevel: 'strict',
    suppressErrorRendering: true,
    theme: document.documentElement.dataset.theme === 'dark' ? 'dark' : 'default',
    fontFamily: getComputedStyle(document.body).fontFamily,
  });
  const id = 'mermaid-' + ++diagramSeq;
  try { return (await mermaid.render(id, code)).svg; }
  finally { for (const x of [id, 'd' + id]) document.getElementById(x)?.remove(); }   // 出錯時的暫存節點
}

function putSvg(box, svg) {
  const view = box.querySelector('.view');
  view.innerHTML = svg;
  const el = view.querySelector('svg');
  const natural = parseFloat(el.style.maxWidth) || el.viewBox.baseVal?.width || 0;
  box.dataset.width = natural;
  if (natural) box.style.setProperty('--w', natural + 'px');
}

// 把 body 內的 mermaid 程式碼區塊換成圖；語法錯誤時保留原始碼並顯示原因
async function renderDiagrams(body) {
  const blocks = [...body.querySelectorAll('.code code')].filter(c => /(^|\s)language-mermaid(\s|$)/i.test(c.className));
  if (!blocks.length) return;
  for (const code of blocks) {
    const wrap = code.closest('.code');
    try {
      await loadMermaid();
      const svg = await drawDiagram(code.textContent);
      const box = document.createElement('div');
      box.className = 'diagram';
      box.dataset.code = code.textContent;
      box.innerHTML = '<div class="view"></div><div class="tools"><button data-zoom hidden>原尺寸</button><button data-copy>複製</button></div>';
      putSvg(box, svg);
      wrap.replaceWith(box);
    } catch (e) {
      console.warn(e);
      const p = document.createElement('p');
      p.className = 'missing diagram-error';
      p.textContent = '圖表無法繪製：' + (e?.message || e);
      wrap.before(p);
    }
  }
}

// 切換深淺色後重繪
let redrawId = 0;
async function redrawDiagrams() {
  const id = ++redrawId;
  for (const box of document.querySelectorAll('.doc .diagram')) {
    try {
      const svg = await drawDiagram(box.dataset.code);
      if (id !== redrawId) return;
      putSvg(box, svg);
    } catch (e) { console.warn(e); }
  }
}

// 圖比版面寬、被縮小時才提供「原尺寸」
const fitWatch = new ResizeObserver(() => {
  for (const box of document.querySelectorAll('.doc .diagram')) {
    const zoom = box.querySelector('[data-zoom]');
    zoom.hidden = !box.classList.contains('full') && box.dataset.width <= box.clientWidth + 1;
  }
});
for (const p of panes) fitWatch.observe(p.doc);

for (const p of panes) p.doc.addEventListener('click', e => {
  const zoom = e.target.closest('[data-zoom]');
  if (zoom) {
    const full = zoom.closest('.diagram').classList.toggle('full');
    zoom.textContent = full ? '符合寬度' : '原尺寸';
    return;
  }
  // 圖中的連結一律另開分頁，不離開閱讀器
  const a = e.target.closest('.diagram a');
  if (!a) return;
  e.preventDefault();
  e.stopImmediatePropagation();
  const href = a.getAttribute('href') || a.getAttribute('xlink:href') || '';
  if (/^https?:/i.test(href)) open(href, '_blank', 'noopener,noreferrer');
}, true);

$('btn-print').onclick = async () => {
  if (current?.pdf) return printPdf();
  const theme = document.documentElement.dataset.theme;
  if (theme !== 'dark') return print();
  setTheme('light');                       // 紙本一律用淺色
  await redrawDiagrams();
  print();
  setTheme(theme);
  redrawDiagrams();
};
