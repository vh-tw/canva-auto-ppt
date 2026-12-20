const $ = id => document.getElementById(id);
let images = [], workbook = null, font = null, busy = false, worker, requestId = 0;
const pending = new Map();
let downloads = [];
let operation = 0;
const extensions = /\.(jpe?g|png|webp|jfif|bmp|tiff?)$/i;
function status(message, error = false) { $('status').textContent = message; $('status').classList.toggle('error', error); }
function update() {
  for (const id of ['image-status', 'sheet-status', 'font-status']) $(id).title = $(id).textContent;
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
  worker.onerror = event => { for (const task of pending.values()) task.reject(new Error(event.message || 'Could not load the browser runtime')); pending.clear(); worker.terminate(); worker = null; };
}
function call(type, payload) {
  if (!worker) makeWorker();
  return new Promise((resolve, reject) => { const id = ++requestId; pending.set(id, {resolve, reject}); worker.postMessage({id, type, ...payload}); });
}
function sheetId(value) {
  const url = new URL(value.trim());
  if (url.protocol !== 'https:' || url.hostname !== 'docs.google.com') throw new Error('Paste a Google Sheet URL from docs.google.com.');
  const id = url.pathname.match(/^\/spreadsheets\/d\/([\w-]+)/)?.[1];
  if (!id) throw new Error('No Google Sheet ID found in the URL.');
  return id;
}
let controller;
$('images').onchange = () => {
  clearResult();
  images = Array.from($('images').files).filter(file => extensions.test(file.name));
  const names = new Set();
  for (const file of images) {
    const key = file.name.toLowerCase();
    if (names.has(key)) { images = []; status(`Duplicate filename in subfolders: ${file.name}. Rename it first.`, true); break; }
    names.add(key);
  }
  const size = images.reduce((sum, file) => sum + file.size, 0) / 1048576;
  $('image-status').textContent = `${images.length} images (${size.toFixed(1)} MB)`; update();
};
$('sheet-url').oninput = () => { workbook = null; $('sheet-status').textContent = 'URL changed. Read the sheet again.'; clearResult(); update(); };
$('read').onclick = async () => {
  const current = ++operation;
  clearResult(); workbook = null;
  try {
    const id = sheetId($('sheet-url').value);
    busy = true; update(); status('Reading the workbook directly from Google...');
    const activeController = new AbortController();
    controller = activeController;
    const timer = setTimeout(() => activeController.abort(), 60000);
    let bytes;
    try {
      const response = await fetch(`https://docs.google.com/spreadsheets/d/${id}/export?format=xlsx`, {credentials:'omit', signal:activeController.signal});
      if (!response.ok) throw new Error(`Google returned ${response.status}. Check sharing and download permissions.`);
      bytes = await response.arrayBuffer();
    } finally { clearTimeout(timer); if (controller === activeController) controller = null; }
    if (current !== operation) return;
    const signature = new Uint8Array(bytes, 0, Math.min(bytes.byteLength, 4));
    if (signature[0] !== 80 || signature[1] !== 75) throw new Error('Google did not return an Excel workbook. Allow anyone with the link to view and download.');
    const result = await call('inspect', {bytes});
    workbook = bytes;
    $('sheet-status').textContent = result.summary;
    status('Google Sheet loaded successfully. All worksheets preserved.');
  } catch (e) { if (current === operation) { $('sheet-status').textContent = 'Read failed'; status(`${e.message} If the fetch failed, check network access, sharing permissions, and cross-origin restrictions.`, true); } }
  finally { if (current === operation) { busy = false; update(); } }
};
$('font').onchange = () => { font = $('font').files[0] || null; $('font-status').textContent = font ? `Selected: ${font.name}` : 'No font loaded'; clearResult(); update(); };
$('local-font').onclick = async () => {
  try {
    if (!window.queryLocalFonts) throw new Error('Local font access is unavailable. Choose C:\\Windows\\Fonts\\timesbd.ttf.');
    const fonts = await window.queryLocalFonts({postscriptNames:['TimesNewRomanPS-BoldMT']});
    const match = fonts.find(f => f.postscriptName === 'TimesNewRomanPS-BoldMT');
    if (!match) throw new Error('Times New Roman Bold was not found. Choose timesbd.ttf.');
    font = await match.blob(); $('font-status').textContent = 'Times New Roman Bold loaded'; clearResult(); update();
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
    $('summary').textContent = `${result.slides} slides · ${result.missing} image issues · ${result.warnings} warnings`;
    $('report').textContent = result.report; $('result').hidden = false; status('PPT generated in your browser. Ready to download.');
  } catch(e) { if (current === operation) status(e.message, true); }
  finally { if (current === operation) { busy = false; update(); } }
};
$('cancel').onclick = () => {
  ++operation;
  controller?.abort(); worker?.terminate(); worker = null;
  for (const task of pending.values()) task.reject(new Error('Cancelled. You can try again.'));
  pending.clear(); busy = false; update(); status('Cancelled');
};
