// 將樣式、程式與第三方函式庫內嵌成單一 MDReader.html
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const read = p => fs.readFileSync(path.join(__dirname, p), 'utf8');
const hl = 'node_modules/@highlightjs/cdn-assets/';

const libs = [
  'node_modules/marked/lib/marked.umd.js',
  'node_modules/dompurify/dist/purify.min.js',
  hl + 'highlight.min.js',
  hl + 'languages/powershell.min.js',
  hl + 'languages/dockerfile.min.js',
].map(read);

const script = s =>
  '<script>\n' + s.replace(/<\/script/gi, '<\\/script').replace(/^\/\/# sourceMappingURL.*$/gm, '') + '\n</script>';

// Mermaid 體積大，壓縮後以純資料內嵌，需要時才由 diagram.js 載入
const mermaid = '<script type="text/plain" id="mermaid-lib">'
  + zlib.gzipSync(fs.readFileSync(path.join(__dirname, 'node_modules/mermaid/dist/mermaid.min.js')), { level: 9 }).toString('base64')
  + '</script>';

// PDF.js 與它需要的編碼表、字型、解碼器：接成一塊再壓縮，由 pdf.js 依索引取用
const pdfRoot = path.join(__dirname, 'node_modules/pdfjs-dist');
const pdfFiles = [
  ['pdf.mjs', 'legacy/build/pdf.min.mjs'],
  ['pdf.worker.mjs', 'legacy/build/pdf.worker.min.mjs'],
  ...['cmaps', 'standard_fonts'].flatMap(d => fs.readdirSync(path.join(pdfRoot, d)).filter(f => !f.startsWith('LICENSE')).map(f => [f, `${d}/${f}`])),
  ...['openjpeg.wasm', 'jbig2.wasm'].map(f => [f, 'wasm/' + f]),
];
// 以 file:// 開啟時瀏覽器只允許傳統（非模組）Worker，因此去掉模組語法
function classicWorker(code) {
  const tail = /export\s*\{\s*WorkerMessageHandler\s*\};?\s*(\/\/# sourceMappingURL.*)?\s*$/;
  if (!tail.test(code)) throw new Error('pdf.worker 的格式已改變，請檢查 classicWorker()');
  return '(() => {' + code.replace(tail, '').replaceAll('import.meta.url', 'self.location.href') + '\n})();';
}
const pdfIndex = {};
let pdfSize = 0;
const pdfPack = Buffer.concat(pdfFiles.map(([name, file]) => {
  let data = fs.readFileSync(path.join(pdfRoot, file));
  if (name === 'pdf.worker.mjs') data = Buffer.from(classicWorker(data.toString('utf8')));
  pdfIndex[name] = [pdfSize, data.length];
  pdfSize += data.length;
  return data;
}));
const pdfLib = `<script type="text/plain" id="pdf-lib" data-index='${JSON.stringify(pdfIndex)}'>`
  + zlib.gzipSync(pdfPack, { level: 9 }).toString('base64') + '</script>';

// Office 檔的函式庫
const office = require('esbuild').buildSync({
  entryPoints: [path.join(__dirname, 'src/office-lib.js')], bundle: true, minify: true, format: 'esm', target: 'chrome120', write: false,
}).outputFiles[0].contents;
const officeLib = '<script type="text/plain" id="office-lib">' + zlib.gzipSync(office, { level: 9 }).toString('base64') + '</script>';

const html = read('src/index.html')
  .replace('<!-- STYLE -->', () => '<style>\n' + read('src/style.css') + '</style>')
  .replace('<!-- SCRIPTS -->', () => mermaid + '\n' + pdfLib + '\n' + officeLib + '\n' + [...libs, read('src/panes.js'), read('src/app.js'), read('src/annotate.js'), read('src/draw.js'), read('src/diagram.js'), read('src/pdf.js'), read('src/office.js'), read('src/sheet.js'), read('src/media.js'), read('src/library.js'), read('src/search.js'), read('src/notebook.js')].map(script).join('\n'));

fs.writeFileSync(path.join(__dirname, 'MDReader.html'), html);
console.log(`MDReader.html ${(Buffer.byteLength(html) / 1024).toFixed(0)} KB`);
