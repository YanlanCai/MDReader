'use strict';
// 書庫：多個資料夾的樹狀目錄，以及最近開啟的記錄
// 資料夾與檔案的存取代碼 (handle) 存在 IndexedDB；瀏覽器重開後需由使用者點一下重新授權
const MAX_RECENT = 30;
const roots = [];            // { key, name, handle?, map }；map 為 null 表示尚未授權或載入
let folderRecords = [];      // { key, name, handle, active, order, location? }，含已移除的資料夾，用來維持 key 不變
let recents = [];            // { id, key, path, handle, time, scroll }，新的在前
let currentRecent = null;
let noteRecords = [];        // { key, handle }：哪個檔案的批改存在哪個 key

/* ---------- IndexedDB ---------- */
const STORES = { mdreader: { folders: 'key', recent: 'id' }, 'mdreader-notes': { notes: 'key' }, 'mdreader-notebook': { notebook: 'id' } };
const dbs = {};
function openDb(store) {
  const name = Object.keys(STORES).find(n => store in STORES[n]);
  return dbs[name] ??= new Promise((ok, fail) => {
  const q = indexedDB.open(name, 1);
  q.onupgradeneeded = () => {
    for (const [s, keyPath] of Object.entries(STORES[name])) q.result.createObjectStore(s, { keyPath });
  };
  q.onsuccess = () => ok(q.result);
  q.onerror = () => fail(q.error);
  });
}
async function dbAll(store) {
  const db = await openDb(store);
  return new Promise((ok, fail) => {
    const q = db.transaction(store).objectStore(store).getAll();
    q.onsuccess = () => ok(q.result);
    q.onerror = () => fail(q.error);
  });
}
// 回傳是否成功
async function dbWrite(store, action) {
  try {
    const db = await openDb(store);
    await new Promise((ok, fail) => {
      const tx = db.transaction(store, 'readwrite', { durability: 'strict' });
      action(tx.objectStore(store));
      tx.oncomplete = ok;
      tx.onerror = tx.onabort = () => fail(tx.error);
    });
    return true;
  } catch (e) { console.warn('記錄無法儲存', e); return false; }
}

async function sameEntry(a, b) {
  try { return !!a && !!b && await a.isSameEntry(b); } catch { return false; }
}
async function findSame(list, handle) {
  for (const x of list) if (await sameEntry(x.handle, handle)) return x;
}
async function permitted(handle, ask) {
  try {
    if (await handle.queryPermission({ mode: 'read' }) === 'granted') return true;
    return ask && await handle.requestPermission({ mode: 'read' }) === 'granted';
  } catch (e) { console.warn(e); return false; }
}

/* ---------- 批改的記憶 ---------- */
// 認檔案本身而非檔名：單獨開或從資料夾開都對到同一份批改，同名的不同檔案則分開
async function noteKeyFor(entry, text) {
  const key = defaultKey(entry);
  if (!entry.handle) return key;
  await ready;
  const known = await findSame(noteRecords, entry.handle);
  if (known) return known.key;
  // 這個 key 已屬於別的檔案：內容對得上就當作檔案被搬移過，沿用；否則另給編號
  for (let i = 1; ; i++) {
    const k = i > 1 ? `${key} (${i})` : key;
    if (!noteRecords.some(r => r.key === k)) return k;
    const saved = readAnn(k);
    const quotes = [...saved.items.map(a => a.quote), ...saved.drawings.map(d => d.at.quote)].filter(Boolean);
    if (quotes.length && quotes.filter(q => text.includes(q.split('\n')[0])).length > quotes.length / 2) return k;
  }
}
async function registerNotes(a) {
  if (!a.handle) return;
  const has = noteCount(a) > 0, old = noteRecords.find(r => r.key === a.key);
  if (recents.length) paintRecents();
  if (!has) {
    noteRecords = noteRecords.filter(r => r !== old);
    if (old) await dbWrite('notes', s => s.delete(a.key));
  } else if (old?.handle !== a.handle) {
    const rec = { key: a.key, handle: a.handle };
    noteRecords = [...noteRecords.filter(r => r !== old), rec];
    await dbWrite('notes', s => s.put(rec));
  }
}

/* ---------- 資料夾 ---------- */
const byName = (a, b) => a.localeCompare(b, 'zh-Hant', { numeric: true });
// 略過 Office 開啟文件時產生的 ~$ 暫存檔
const docsOf = root => [...root.map.keys()].filter(p => DOCS.test(p) && !/(^|\/)~\$/.test(p)).sort(byName);

// 同名但不同位置的資料夾以 (2)、(3) 區分
function uniqueKey(name) {
  const used = new Set([...folderRecords, ...roots].map(r => r.key));
  let key = name;
  for (let i = 2; used.has(key); i++) key = `${name} (${i})`;
  return key;
}
function setActive(root, active) {
  if (!root.handle) return;
  let rec = folderRecords.find(r => r.key === root.key);
  if (!rec) folderRecords.push(rec = { key: root.key, name: root.name, order: 0 });
  if (active && !rec.active) rec.order = Date.now();
  Object.assign(rec, { handle: root.handle, active });
  return dbWrite('folders', s => s.put(rec));
}

async function walk(root, dir = root.handle, prefix = '', map = new Map()) {
  for await (const h of dir.values()) {
    if (map.size >= MAX_FILES) break;
    if (h.kind === 'file') map.set(prefix + h.name, { path: prefix + h.name, handle: h, root });
    else if (!SKIP_DIRS.has(h.name)) await walk(root, h, prefix + h.name + '/', map);
  }
  if (!prefix && map.size >= MAX_FILES) toast(`${root.key} 檔案過多，只載入前 ${MAX_FILES} 個`);
  return map;
}
function loadRoot(root) {
  return root.loading ??= (async () => {
    try {
      root.map = await walk(root);
      return true;
    } catch (e) {
      console.warn(e);
      toast(e.name === 'NotFoundError' ? `找不到資料夾：${root.key}` : `無法讀取資料夾：${root.key}`);
      return false;
    } finally {
      root.loading = null;
      paintRoots();
    }
  })();
}
// 授權並載入；一次授權可能涵蓋其他資料夾，順便載入已可讀取的
async function unlock(root) {
  if (!await permitted(root.handle, true)) { toast(`尚未取得「${root.key}」的讀取權限`); return false; }
  const ok = await loadRoot(root);
  for (const r of roots) if (r !== root && !r.map && r.handle && await permitted(r.handle)) loadRoot(r);
  return ok;
}

async function finishAdd(root, isNew) {
  const docs = docsOf(root);
  if (!docs.length) {
    if (isNew) roots.splice(roots.indexOf(root), 1);
    paintRoots();
    return toast(`「${root.name}」裡沒有可開啟的檔案`);
  }
  await setActive(root, true);
  // 已有文件在閱讀時不打斷，只把資料夾加進清單
  if (current) return toast(isNew ? `已加入資料夾：${root.key}` : `已重新整理：${root.key}`);
  return show(root.map.get(docs.find(p => /^readme\.\w+$/i.test(p)) || docs.find(p => !isMedia(p)) || docs[0]));
}
async function addFolder(handle) {
  await ready;
  let root = await findSame(roots, handle);
  const isNew = !root;
  if (isNew) {
    const rec = await findSame(folderRecords, handle);
    root = { key: rec?.key ?? uniqueKey(handle.name), name: handle.name, map: null };
    roots.push(root);
  }
  root.handle = handle;
  if (await loadRoot(root)) return finishAdd(root, isNew);
  if (isNew) { roots.splice(roots.indexOf(root), 1); paintRoots(); }
}
// 不支援 handle 的瀏覽器：檔案由 <input webkitdirectory> 取得，無法記到下次
async function addFolderFiles(name, files) {
  await ready;
  let root = roots.find(r => !r.handle && r.name === name);
  const isNew = !root;
  if (isNew) roots.push(root = { key: uniqueKey(name), name, map: null });
  root.map = new Map(files.map(([path, file]) => [path, { path, file, root }]));
  paintRoots();
  return finishAdd(root, isNew);
}
function removeRoot(root) {
  roots.splice(roots.indexOf(root), 1);
  setActive(root, false);
  paintRoots();
}

async function openSingle(entry) {
  await ready;
  // 檔案若在已開啟的資料夾內，改用資料夾裡的項目，圖片與相對連結才能運作
  for (const root of roots) {
    if (!root.map || !root.handle || !entry.handle) continue;
    const parts = await root.handle.resolve(entry.handle).catch(() => null);
    const hit = parts && root.map.get(parts.join('/'));
    if (hit) return show(hit);
  }
  return show(entry);
}
async function openHandle(h) {
  if (h.kind === 'directory') { toast('讀取資料夾中…'); return addFolder(h); }
  return openSingle({ path: h.name, handle: h });
}

/* ---------- 樹狀目錄 ---------- */
// 依實際資料夾層級建立：每層資料夾在前、檔案在後；除 opened 內的資料夾外一律收合
function buildTree(paths, opened) {
  const top = { dirs: new Map(), files: [] };
  for (const p of paths) {
    const parts = p.split('/');
    const name = parts.pop();
    let node = top;
    for (const d of parts) {
      if (!node.dirs.has(d)) node.dirs.set(d, { dirs: new Map(), files: [] });
      node = node.dirs.get(d);
    }
    node.files.push({ name, path: p });
  }
  const render = (node, prefix) => [
    ...[...node.dirs].sort((a, b) => byName(a[0], b[0])).map(([name, child]) => {
      const box = document.createElement('details');
      box.dataset.dir = prefix + name;
      box.open = opened.has(box.dataset.dir);
      const label = document.createElement('summary');
      label.textContent = name;
      const kids = document.createElement('div');
      kids.append(...render(child, prefix + name + '/'));
      box.append(label, kids);
      return box;
    }),
    ...node.files.sort((a, b) => byName(a.name, b.name)).map(f => {
      const a = document.createElement('a');
      a.href = '#';
      a.dataset.path = f.path;
      a.title = f.path;
      a.textContent = f.name;
      return a;
    }),
  ];
  return render(top, '');
}

function toolButton(act, text, label) {
  const b = document.createElement('button');
  b.dataset.act = act;
  b.textContent = text;
  b.title = label;
  b.setAttribute('aria-label', label);
  return b;
}
const wasOpen = d => (d.dataset.was ? d.dataset.was === '1' : d.open);

function paintRoots() {
  const old = new Map([...$('files').children].map(d => [d.dataset.key, d]));
  $('files').replaceChildren(...roots.map(root => {
    const prev = old.get(root.key);
    // 資料夾內容沒變就沿用原節點，保留收合與篩選狀態
    if (prev && prev.map === root.map) return prev;
    const opened = new Set(prev ? [...prev.querySelectorAll('details')].filter(wasOpen).map(d => d.dataset.dir) : []);
    const box = document.createElement('details');
    box.className = 'root';
    box.dataset.key = root.key;
    box.map = root.map;
    box.open = !!prev && wasOpen(prev);
    const label = document.createElement('summary');
    const name = document.createElement('span');
    name.textContent = root.key;
    label.append(name);
    if (!root.map) {
      const hint = document.createElement('small');
      hint.textContent = '點一下載入';
      label.append(hint);
    } else if (root.handle) label.append(toolButton('reload', '↻', `重新整理 ${root.key}`));
    label.append(toolButton('remove', '×', `從清單移除 ${root.key}`));
    const kids = document.createElement('div');
    if (root.map) kids.append(...buildTree(docsOf(root), opened));
    box.append(label, kids);
    return box;
  }));
  $('files-box').hidden = !roots.length;
  if (!roots.length) $('filter').value = '';
  if ($('filter').value) filterFiles($('filter').value);
  if (current) markCurrentFile(current.entry);
}

// reveal：由文件內連結跳轉時，展開到該檔案；其他情況維持使用者的收合狀態
function markCurrentFile(entry, reveal) {
  for (const a of $('files').querySelectorAll('a')) {
    const on = !!entry && a.dataset.path === entry.path && a.closest('.root').dataset.key === entry.root?.key;
    a.classList.toggle('on', on);
    if (on && reveal) {
      for (let d = a.closest('details'); d; d = d.parentElement.closest('details')) d.open = true;
      a.scrollIntoView({ block: 'nearest' });
    }
  }
}

function filterFiles(text) {
  const q = text.trim().toLowerCase();
  for (const a of $('files').querySelectorAll('a')) a.hidden = !a.dataset.path.toLowerCase().includes(q);
  for (const d of $('files').querySelectorAll('details')) {
    // 篩選時展開符合的資料夾，清除後還原成原本的收合狀態
    if (q) {
      d.dataset.was ??= d.open ? '1' : '0';
      d.hidden = !d.querySelector('a:not([hidden])');
      d.open = true;
    } else {
      d.hidden = false;
      if (d.dataset.was) d.open = wasOpen(d);
      delete d.dataset.was;
    }
  }
}

$('files').onclick = async e => {
  const root = roots.find(r => r.key === e.target.closest('.root')?.dataset.key);
  if (!root) return;
  const act = e.target.closest('[data-act]')?.dataset.act;
  if (act) {
    e.preventDefault();                    // 不觸發展開／收合
    if (act === 'remove') return removeRoot(root);
    if (await permitted(root.handle, true) && await loadRoot(root)) toast(`已重新整理：${root.key}`);
    return;
  }
  const a = e.target.closest('a');
  if (a) {
    e.preventDefault();
    // 從篩選結果開啟的檔案，清除篩選後仍看得到它的位置
    for (let d = a.closest('details[data-was]'); d; d = d.parentElement.closest('details')) d.dataset.was = '1';
    return (e.ctrlKey || e.metaKey ? showInOther : show)(root.map.get(a.dataset.path));
  }
  if (!root.map && e.target.closest('summary')) {
    e.preventDefault();
    if (await unlock(root)) [...$('files').children].find(d => d.dataset.key === root.key).open = true;
  }
};
$('filter').oninput = e => filterFiles(e.target.value);

/* ---------- 右鍵選單：複製路徑 ---------- */
// 瀏覽器只提供資料夾名稱，完整位置由使用者填一次後記住；沒填時複製從資料夾名稱起算的路徑
const recordOf = root => folderRecords.find(r => r.key === root.key);
const locationOf = root => recordOf(root)?.location ?? root.location ?? '';
function setLocation(root, location) {
  root.location = location;
  const rec = recordOf(root);
  if (!rec) return;
  rec.location = location;
  return dbWrite('folders', s => s.put(rec));
}
function fullPath(root, path) {
  const base = locationOf(root) || root.name;
  const sep = /^([a-z]:|\\\\)/i.test(base) ? '\\' : '/';
  return [base, ...path.split('/').filter(Boolean)].join(sep) + (/^[a-z]:$/i.test(base) && !path ? sep : '');
}
async function copyPath(root, path) {
  const text = fullPath(root, path);
  try {
    await navigator.clipboard.writeText(text);
    toast(`已複製：${text}`);
  } catch (e) { console.warn(e); toast('無法複製，請確認瀏覽器允許使用剪貼簿'); }
}

// 接受檔案總管「複製路徑」帶引號的格式，並去掉結尾的斜線
const cleanLocation = s => s.trim().replace(/^"(.*)"$/, '$1').trim().replace(/[\\/]+$/, '');
function locationError(root, location) {
  if (!location) return '';
  if (!/^([a-z]:|\\\\|\/)/i.test(location)) return '請填完整路徑，例如 C:\\文件\\專案';
  if (/^[a-z]:$/i.test(location)) return '';
  return location.split(/[\\/]/).pop().toLowerCase() === root.name.toLowerCase() ? '' : `路徑的最後一層應該是「${root.name}」`;
}
// copy：儲存後要接著複製的項目路徑；只設定位置時不傳
function askLocation(root, copy) {
  const box = $('root-location'), input = box.querySelector('input'), [ok, cancel] = box.querySelectorAll('button');
  box.querySelector('p').textContent = `瀏覽器無法得知「${root.key}」在電腦上的位置。請貼上這個資料夾的完整路徑，只需填一次`
    + (copy === undefined ? '。' : '；留空則只複製資料夾內的路徑。');
  ok.textContent = copy === undefined ? '儲存' : '複製';
  input.value = locationOf(root);
  input.placeholder = `例如 C:\\文件\\${root.name}`;
  input.setCustomValidity('');
  input.oninput = () => input.setCustomValidity('');
  cancel.onclick = () => box.close();
  box.querySelector('form').onsubmit = e => {
    const location = cleanLocation(input.value), error = locationError(root, location);
    if (error) {
      e.preventDefault();
      input.setCustomValidity(error);
      return input.reportValidity();
    }
    setLocation(root, location);
    if (copy !== undefined) copyPath(root, copy);
    else toast(location ? `已記住位置：${location}` : `已清除「${root.key}」的位置`);
  };
  box.showModal();
}

/* ---------- 小助手：在檔案總管中顯示 ---------- */
// 網頁交出資料夾名稱與幾個檔案的大小、修改時間，由小助手（helper/）在電腦上找出相同的資料夾
const MAX_HELPER_URL = 1900;  // Windows 上過長的網址無法交給外部程式
const onWindows = /Windows/.test(navigator.userAgent);
const helperReady = () => onWindows && prefs.get('helper') === '1';
async function callHelper(action, root, path) {
  if (!root.map && !await unlock(root)) return;
  const docs = docsOf(root), target = root.map.get(path);
  const picks = new Set(target ? [path] : docs.filter(p => p.startsWith(path + '/')).slice(0, 2));
  for (const i of [0, .5, 1]) if (docs.length) picks.add(docs[Math.round(i * (docs.length - 1))]);
  const samples = [];
  for (const p of picks) {
    try {
      const f = await getFile(root.map.get(p));
      samples.push(`${f.size}|${f.lastModified}|${p}`);
    } catch (e) {
      console.warn(e);
      if (p === path) return toast(`找不到檔案，可能已移動或刪除：${path}`);
    }
  }
  if (!samples.length) return toast(`無法讀取「${root.key}」，請重新整理後再試`);
  let url;
  do {
    const bytes = new TextEncoder().encode(['1', action, root.key, root.name, locationOf(root), path, ...samples].join('\n'));
    url = 'mdreader:' + btoa(String.fromCharCode(...bytes)).replaceAll('+', '-').replaceAll('/', '_').replace(/=+$/, '');
  } while (url.length > MAX_HELPER_URL && samples.length > 1 && samples.pop());
  if (url.length > MAX_HELPER_URL) return toast('路徑太長，無法交給小助手');
  openHelper(url);
  toast(`${action === 'copy' ? '小助手會把路徑放到剪貼簿' : '已交給小助手'}；沒有反應時，請確認已執行 helper\\install.cmd`);
}
function openHelper(url) { location.href = url; }
function reveal(root, path) {
  if (helperReady()) return callHelper('reveal', root, path);
  const box = $('helper-ask');
  box.querySelector('form').onsubmit = e => {
    if (e.submitter?.value !== 'ok') return;
    prefs.set('helper', '1');
    callHelper('reveal', root, path);
  };
  box.showModal();
}
$('tree-menu').querySelector('[data-act=reveal]').hidden = !onWindows;

let menuTarget = null;       // { root, path }；path 為空字串表示資料夾本身
$('files').oncontextmenu = e => {
  const item = e.target.closest('a, summary');
  const root = item && roots.find(r => r.key === item.closest('.root').dataset.key);
  if (!root) return;
  e.preventDefault();
  menuTarget = { root, path: item.dataset.path ?? item.parentElement.dataset.dir ?? '' };
  const menu = $('tree-menu');
  menu.showPopover();
  menu.style.left = Math.max(0, Math.min(e.clientX, innerWidth - menu.offsetWidth - 4)) + 'px';
  menu.style.top = Math.max(0, Math.min(e.clientY, innerHeight - menu.offsetHeight - 4)) + 'px';
  menu.querySelector('button:not([hidden])').focus({ focusVisible: false });
};
$('tree-menu').onclick = e => {
  const act = e.target.closest('[data-act]')?.dataset.act;
  if (!act) return;
  $('tree-menu').hidePopover();
  const { root, path } = menuTarget;
  if (act === 'reveal') return reveal(root, path);
  if (act === 'locate') return askLocation(root);
  if (locationOf(root)) return copyPath(root, path);
  return helperReady() ? callHelper('copy', root, path) : askLocation(root, path);
};
$('tree-menu').onkeydown = e => {
  if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return;
  e.preventDefault();
  const items = [...$('tree-menu').querySelectorAll('button:not([hidden])')], step = e.key === 'ArrowDown' ? 1 : -1;
  items[(items.indexOf(document.activeElement) + step + items.length) % items.length].focus();
};

/* ---------- 最近開啟 ---------- */
async function remember(entry, scroll) {
  const pane = active;
  currentRecent = null;
  if (!entry.handle) return;
  await ready;
  let id = entry.root ? `${entry.root.key}/${entry.path}` : '';
  if (!id) {
    const singles = recents.filter(r => !r.key);
    id = (await findSame(singles, entry.handle))?.id;
    for (let i = 1; !id; i++) {
      const tryId = `file:${entry.path}` + (i > 1 ? ` (${i})` : '');
      if (!singles.some(r => r.id === tryId)) id = tryId;
    }
  }
  // 沿用同一筆記錄，兩欄開著同一份文件時才都能更新閱讀位置
  const rec = Object.assign(recents.find(r => r.id === id) ?? {}, { id, key: entry.root?.key ?? null, path: entry.path, handle: entry.handle, noteKey: entry.noteKey, time: Date.now(), scroll });
  recents = [rec, ...recents.filter(r => r.id !== id)];
  const dropped = recents.splice(MAX_RECENT);
  withPane(pane, () => { if (current?.entry === entry) currentRecent = rec; });
  paintRecents();
  await dbWrite('recent', s => { s.put(rec); dropped.forEach(r => s.delete(r.id)); });
}

async function openRecent(rec, ask = true) {
  let entry = { path: rec.path, handle: rec.handle };
  if (rec.key) {
    let root = roots.find(r => r.key === rec.key);
    if (!root) {
      const saved = folderRecords.find(r => r.key === rec.key);
      if (!saved) return toast(`找不到資料夾：${rec.key}`);
      root = { key: saved.key, name: saved.name, handle: saved.handle, map: null };
      if (!await permitted(root.handle, ask)) return ask && toast(`尚未取得「${root.key}」的讀取權限`);
      roots.push(root);
      setActive(root, true);
    }
    if (!root.map && !(ask ? await unlock(root) : await loadRoot(root))) return;
    entry = root.map.get(rec.path);
    if (!entry) return toast(`找不到檔案，可能已移動或刪除：${rec.path}`);
  } else if (!await permitted(rec.handle, ask)) return ask && toast(`尚未取得「${rec.path}」的讀取權限`);
  return show(entry, { scroll: rec.scroll });
}

function recentItem(rec) {
  const row = document.createElement('div');
  row.className = 'recent-item';
  row.dataset.id = rec.id;
  const open = document.createElement('button');
  open.dataset.act = 'open';
  open.textContent = rec.path.split('/').pop();
  const info = document.createElement('small');
  const dir = [rec.key, ...rec.path.split('/').slice(0, -1)].filter(Boolean).join('/');
  const when = new Date(rec.time).toLocaleString('zh-TW', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' });
  const notes = rec.noteKey ? noteCount(readAnn(rec.noteKey)) : 0;
  info.textContent = [dir, when, notes && `批改 ${notes}`].filter(Boolean).join('　');
  open.append(info);
  row.append(open, toolButton('forget', '×', `刪除記錄 ${rec.path}`));
  return row;
}
function paintRecents() {
  $('recent-list').replaceChildren(...recents.map(recentItem));
  $('recent-none').hidden = recents.length > 0;
  $('btn-clear').hidden = !recents.length;
  $('continue').hidden = !recents.length;
  if (!recents.length) return;
  $('btn-continue').textContent = `繼續上次閱讀：${recents[0].path.split('/').pop()}`;
  $('empty-recent').replaceChildren(...recents.slice(1, 6).map(recentItem));
}
async function onRecentClick(e) {
  const act = e.target.closest('[data-act]')?.dataset.act;
  const rec = recents.find(r => r.id === e.target.closest('.recent-item')?.dataset.id);
  if (!act || !rec) return;
  if (act === 'open') {
    $('recent').hidePopover();
    return openRecent(rec);
  }
  recents = recents.filter(r => r !== rec);
  if (currentRecent === rec) currentRecent = null;
  paintRecents();
  dbWrite('recent', s => s.delete(rec.id));
}
$('recent-list').onclick = $('empty-recent').onclick = onRecentClick;
$('btn-continue').onclick = () => recents[0] && openRecent(recents[0]);
$('btn-clear').onclick = () => {
  recents = [];
  currentRecent = null;
  paintRecents();
  dbWrite('recent', s => s.clear());
  // 已移除的資料夾一併忘記；有批改或筆記出處的除外，否則重新加入時會對不上
  const hasNotes = key => {
    if (notes.some(n => n.sources.some(s => s.key === key))) return true;
    try { return Object.keys(localStorage).some(k => k.startsWith(`mdreader.ann.${key}/`)); } catch { return false; }
  };
  const gone = folderRecords.filter(r => !r.active && !hasNotes(r.key));
  folderRecords = folderRecords.filter(r => !gone.includes(r));
  dbWrite('folders', s => gone.forEach(r => s.delete(r.key)));
};

function saveScroll() {
  const top = scrollPos();
  if (!recents.includes(currentRecent) || currentRecent.scroll === top) return;
  currentRecent.scroll = top;
  const rec = currentRecent;
  dbWrite('recent', s => s.put(rec));
}
for (const p of panes) {
  let timer;
  p.main.addEventListener('scroll', () => {
    clearTimeout(timer);
    timer = setTimeout(() => withPane(p, saveScroll), 400);
  });
}
addEventListener('pagehide', () => panes.forEach(p => withPane(p, saveScroll)));

/* ---------- 啟動 ---------- */
const ready = (async () => {
  try {
    [folderRecords, recents, noteRecords] = await Promise.all([dbAll('folders'), dbAll('recent'), dbAll('notes')]);
  } catch (e) { console.warn('無法讀取記錄', e); }
  recents.sort((a, b) => b.time - a.time);
  for (const r of folderRecords.filter(r => r.active).sort((a, b) => a.order - b.order)) {
    roots.push({ key: r.key, name: r.name, handle: r.handle, map: null });
  }
  paintRoots();
  paintRecents();
})();
// 瀏覽器仍保有權限時直接還原，否則等使用者點選
ready.then(async () => {
  const last = recents[0];
  await Promise.all(roots.map(async r => { if (await permitted(r.handle)) await loadRoot(r); }));
  if (!last || current || renderId) return;
  if (last.key && !roots.some(r => r.key === last.key)) return;   // 資料夾已被移除，不自動加回
  if (await permitted(last.key ? folderRecords.find(f => f.key === last.key)?.handle : last.handle)) {
    openRecent(last, false);
  }
});
