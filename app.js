const $ = id => document.getElementById(id);
let images = [], workbook = null, font = null, busy = false, worker, requestId = 0;
const pending = new Map();
let downloads = [];
let operation = 0;
const extensions = /\.(jpe?g|png|webp|jfif|bmp|tiff?)$/i;
function status(message, error = false) { $('status').textContent = message; $('status').classList.toggle('error', error); }
function update() {
  $('generate').disabled = busy || !workbook || !font || !images.length;
  for (const id of ['read', 'images', 'sheet-url', 'font', 'local-font']) $(id).disabled = busy;
  $('cancel').hidden = !busy; $('progress').hidden = !busy;
}
function clearResult() { downloads.forEach(URL.revokeObjectURL); downloads = []; $('result').hidden = true; }
function makeWorker() {
  worker = new Worker('worker.js');
  worker.onmessage = ({data}) => {
    if (data.type === 'status') { status(data.message); return; }
    const task = pending.get(data.id); if (!task) return;
    pending.delete(data.id);
    if (data.error) task.reject(new Error(data.error)); else task.resolve(data);
  };
  worker.onerror = event => { for (const task of pending.values()) task.reject(new Error(event.message || '執行環境載入失敗')); pending.clear(); worker.terminate(); worker = null; };
}
function call(type, payload) {
  if (!worker) makeWorker();
  return new Promise((resolve, reject) => { const id = ++requestId; pending.set(id, {resolve, reject}); worker.postMessage({id, type, ...payload}); });
}
function sheetId(value) {
  const url = new URL(value.trim());
  if (url.protocol !== 'https:' || url.hostname !== 'docs.google.com') throw new Error('請貼上 docs.google.com 的 Google Sheet 網址。');
  const id = url.pathname.match(/^\/spreadsheets\/d\/([\w-]+)/)?.[1];
  if (!id) throw new Error('網址中找不到 Google Sheet ID。');
  return id;
}
let controller;
$('images').onchange = () => {
  clearResult();
  images = Array.from($('images').files).filter(file => extensions.test(file.name));
  const names = new Set();
  for (const file of images) {
    const key = file.name.toLowerCase();
    if (names.has(key)) { images = []; status(`不同子資料夾有相同檔名：${file.name}。請先重新命名。`, true); break; }
    names.add(key);
  }
  const size = images.reduce((sum, file) => sum + file.size, 0) / 1048576;
  $('image-status').textContent = `已選擇 ${images.length} 張圖片（${size.toFixed(1)} MB）`; update();
};
$('sheet-url').oninput = () => { workbook = null; $('sheet-status').textContent = '網址已變更，請重新讀取'; clearResult(); update(); };
$('read').onclick = async () => {
  const current = ++operation;
  clearResult(); workbook = null;
  try {
    const id = sheetId($('sheet-url').value);
    busy = true; update(); status('正在直接向 Google 讀取完整表格…');
    const activeController = new AbortController();
    controller = activeController;
    const timer = setTimeout(() => activeController.abort(), 60000);
    let bytes;
    try {
      const response = await fetch(`https://docs.google.com/spreadsheets/d/${id}/export?format=xlsx`, {credentials:'omit', signal:activeController.signal});
      if (!response.ok) throw new Error(`Google 回應 ${response.status}。請確認分享權限及下載權限。`);
      bytes = await response.arrayBuffer();
    } finally { clearTimeout(timer); if (controller === activeController) controller = null; }
    if (current !== operation) return;
    const signature = new Uint8Array(bytes, 0, Math.min(bytes.byteLength, 4));
    if (signature[0] !== 80 || signature[1] !== 75) throw new Error('Google 未回傳 Excel，請確認表格允許知道連結的人查看及下載。');
    const result = await call('inspect', {bytes});
    workbook = bytes;
    $('sheet-status').textContent = result.summary;
    status('Google Sheet 讀取成功，所有工作表已保留。');
  } catch (e) { if (current === operation) { $('sheet-status').textContent = '讀取失敗'; status(`${e.message} 若出現 Failed to fetch，請檢查網路、分享權限或跨來源限制。`, true); } }
  finally { if (current === operation) { busy = false; update(); } }
};
$('font').onchange = () => { font = $('font').files[0] || null; $('font-status').textContent = font ? `已選擇 ${font.name}` : '尚未載入字型'; clearResult(); update(); };
$('local-font').onclick = async () => {
  try {
    if (!window.queryLocalFonts) throw new Error('此瀏覽器不支援讀取本機字型，請選擇 timesbd.ttf 字型檔。');
    const fonts = await window.queryLocalFonts({postscriptNames:['TimesNewRomanPS-BoldMT']});
    const match = fonts.find(f => f.postscriptName === 'TimesNewRomanPS-BoldMT');
    if (!match) throw new Error('未找到 Times New Roman 粗體，請選擇 timesbd.ttf。');
    font = await match.blob(); $('font-status').textContent = '已載入 Times New Roman 粗體'; clearResult(); update();
  } catch(e) { status(e.message, true); }
};
$('form').onsubmit = async event => {
  event.preventDefault(); if (busy || !workbook || !font || !images.length) return;
  const current = ++operation;
  busy = true; clearResult(); update();
  try {
    const result = await call('generate', {bytes:workbook, images, font});
    for (const [id, data, type] of [['ppt-download', result.ppt, 'application/vnd.openxmlformats-officedocument.presentationml.presentation'], ['report-download', result.report, 'text/plain;charset=utf-8']]) {
      const url = URL.createObjectURL(new Blob([data], {type})); downloads.push(url); $(id).href = url;
    }
    $('summary').textContent = `${result.slides} 頁 · ${result.missing} 項圖片問題 · ${result.warnings} 項提醒`;
    $('report').textContent = result.report; $('result').hidden = false; status('PPT 已在此瀏覽器產生，可以下載。');
  } catch(e) { if (current === operation) status(e.message, true); }
  finally { if (current === operation) { busy = false; update(); } }
};
$('cancel').onclick = () => {
  ++operation;
  controller?.abort(); worker?.terminate(); worker = null;
  for (const task of pending.values()) task.reject(new Error('已取消，可重新執行。'));
  pending.clear(); busy = false; update(); status('已取消');
};
