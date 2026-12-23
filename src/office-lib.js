// Office 檔的第三方函式庫，由 build.js 以 esbuild 打包後壓縮內嵌，供 office.js 載入
export { parseAsync as parseDocx, renderDocument as renderDocx } from 'docx-preview';
export { parseMsDoc as parseDoc, renderMsDoc as renderDoc } from '@file-viewer/doc';
export { parsePpt, renderSlide as renderPptSlide } from '@file-viewer/ppt';
export { parseZip, buildPresentation, renderSlide as renderPptxSlide, RECOMMENDED_ZIP_LIMITS as ZIP_LIMITS } from '@aiden0z/pptx-renderer';
// 套件沒有公開、但這裡需要的內部功能（版本已固定，升級時請一併檢查）
export { convertMetafileToSvg } from '../node_modules/@file-viewer/ppt/dist/core/vector.js';
export { parseCFB } from '../node_modules/@file-viewer/doc/dist/core/cfb.js';
export { parseFib } from '../node_modules/@file-viewer/doc/dist/msdoc/fib.js';
// Excel：解壓縮與數字格式
export { default as JSZip } from 'jszip';
export { format, formatColor, isDateFormat, dateFromSerial } from 'numfmt';
