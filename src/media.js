'use strict';
// 圖片與影片：以瀏覽器內建的解碼器顯示，不讀進記憶體，大型影片也能直接播放。
// 內容只有一個 <img> 或 <video>，圖片的畫筆與批改報告沿用 Markdown 圖片的做法。
const IMAGE = /\.(png|jpe?g|jfif|gif|webp|avif|bmp|ico|svg)$/i;
const VIDEO = /\.(mp4|m4v|webm|ogv|mov|mkv)$/i;
const isMedia = path => IMAGE.test(path) || VIDEO.test(path);
const MEDIA_STEP = 1.25, MEDIA_MIN = .05, MEDIA_MAX = 16;
const SAVE_EVERY = 5;                      // 播放中每隔幾秒記下位置

// 回傳 { el, video, width, height, scale, body }；scale 為 null 表示配合視窗大小
async function openMedia(file, path, urls) {
  const video = VIDEO.test(path), name = path.split('/').pop();
  const el = document.createElement(video ? 'video' : 'img');
  const url = URL.createObjectURL(file);
  urls.push(url);
  if (video) {
    Object.assign(el, { controls: true, preload: 'metadata', playsInline: true });
    el.setAttribute('aria-label', name);
  } else el.alt = name;
  try {
    await new Promise((ok, fail) => {
      el[video ? 'onloadedmetadata' : 'onload'] = ok;
      el.onerror = () => fail(el.error ?? new Error('無法解碼'));
      el.src = url;
    });
  } catch (e) {
    throw Object.assign(new Error(`${name}：${e.message || '無法解碼'}`), {
      friendly: video ? `瀏覽器無法播放 ${name}，可能是不支援的編碼，請轉成 MP4（H.264）` : `無法顯示 ${name}，檔案可能已損壞或格式不支援`,
    });
  }
  const body = document.createElement('div');
  body.append(el);
  return {
    el, video, body, scale: null,
    // 沒有畫面的影片（只有聲音，或影像編碼不支援）仍需要空間放播放列
    width: (video ? el.videoWidth : el.naturalWidth) || 480, height: (video ? el.videoHeight : el.naturalHeight) || 270,
    noPicture: video && !el.videoWidth,
  };
}

// 內容放進 pane 後呼叫；at 為影片的起始秒數
function mountMedia(pane, media, { at = 0, playing } = {}) {
  const { el } = media;
  fitMedia(pane, media);
  if (!media.video) {
    el.ondblclick = e => scaleMedia(pane, media, media.scale === null ? 1 : null, e);
    return;
  }
  if (at && at < el.duration) el.currentTime = at;
  let saved = at;
  const save = () => {
    if (currentOf(pane)?.media !== media) return;   // 已改開其他檔案
    saved = el.currentTime;
    withPane(pane, saveScroll);
  };
  el.ontimeupdate = () => { if (Math.abs(el.currentTime - saved) >= SAVE_EVERY) save(); };
  el.onpause = save;
  if (media.noPicture) toast('這部影片沒有畫面，或瀏覽器不支援它的影像編碼');
  if (playing) el.play().catch(e => console.warn(e));
}
// 看完的影片下次從頭開始
const mediaPos = m => (m.video && !m.el.ended ? Math.floor(m.el.currentTime) : 0);

/* ---------- 縮放 ---------- */
// 配合視窗：完整顯示，但不放大超過原尺寸
function mediaFit(pane, m) {
  const css = getComputedStyle(pane.doc);
  const w = pane.main.clientWidth - parseFloat(css.paddingLeft) * 2, h = pane.main.clientHeight - parseFloat(css.paddingTop) * 2;
  return Math.max(.01, Math.min(1, w / m.width, h / m.height));
}
function fitMedia(pane, m = currentOf(pane)?.media) {
  if (!m || !pane.main.clientWidth) return;
  if (m.scale === null) m.el.style.width = m.el.style.height = 0;   // 先收起捲軸，才量得到完整的欄寬
  const scale = m.scale ?? mediaFit(pane, m);
  m.el.style.width = m.width * scale + 'px';
  m.el.style.height = m.height * scale + 'px';
  queueInk(pane);
}
// point：縮放後保持在原處的畫面座標，預設為欄的中央
function scaleMedia(pane, m, scale, point) {
  const { main } = pane, box = main.getBoundingClientRect();
  const x = point?.clientX ?? box.left + main.clientWidth / 2, y = point?.clientY ?? box.top + main.clientHeight / 2;
  const a = m.el.getBoundingClientRect(), fx = (x - a.left) / a.width, fy = (y - a.top) / a.height;
  m.scale = scale;
  fitMedia(pane, m);
  const b = m.el.getBoundingClientRect();
  main.scrollLeft += b.left + b.width * fx - x;
  main.scrollTop += b.top + b.height * fy - y;
}
function zoomMedia(d) {
  const m = current.media, now = m.scale ?? mediaFit(active, m);
  scaleMedia(active, m, Math.min(MEDIA_MAX, Math.max(MEDIA_MIN, now * MEDIA_STEP ** d)));
}
for (const p of panes) new ResizeObserver(() => fitMedia(p)).observe(p.main);
