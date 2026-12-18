'use strict';
const $ = id => document.getElementById(id);

/* ---------- хранилище (IndexedDB) ---------- */
const DB = {
  open() {
    return new Promise((res, rej) => {
      const r = indexedDB.open('scanner', 1);
      r.onupgradeneeded = () => r.result.createObjectStore('kv');
      r.onsuccess = () => res(r.result);
      r.onerror = () => rej(r.error);
    });
  },
  async get(k) {
    const db = await this.open();
    return new Promise((res, rej) => {
      const q = db.transaction('kv').objectStore('kv').get(k);
      q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error);
    });
  },
  async set(k, v) {
    const db = await this.open();
    return new Promise((res, rej) => {
      const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k);
      t.oncomplete = () => res(); t.onerror = () => rej(t.error);
    });
  }
};

/* ---------- данные ---------- */
// table = { name, headers:[...], rows:[[...]] }
let table = null;
let prefs = { col: -1, type: 'AUTO', bc: -1 };   // -1: «любая» / «артикул»
let index = new Map();                              // ключ -> [номер строки]

const norm = v => String(v ?? '').trim();
const digitsOnly = v => norm(v).replace(/\D+/g, '');
const alnum = v => norm(v).toUpperCase().replace(/Ё/g, 'Е').replace(/[^0-9A-ZА-Я]/g, '');
// то же, но слеш, точка и тире сохраняются
const clean = v => norm(v).toUpperCase().replace(/Ё/g, 'Е').replace(/[‐-―−]/g, '-').replace(/\\/g, '/')
  .replace(/[^0-9A-ZА-Я./-]/g, '').replace(/^[./-]+|[./-]+$/g, '');
let exact = new Map();                              // ключ со знаками -> [номер строки]
const stripZeros = s => s.replace(/^0+(?=\d)/, '');

function buildIndex() {
  index = new Map(); exact = new Map(); foldedNames = null;
  if (!table) return;
  const add = (k, i, map = index) => {
    if (!k) return;
    const a = map.get(k); if (a) { if (!a.includes(i)) a.push(i); } else map.set(k, [i]);
  };
  table.rows.forEach((row, i) => {
    const cols = prefs.col >= 0 ? [prefs.col] : [...row.keys()].filter(c => !/наимен|назван/i.test(table.headers[c]));
    for (const raw of cols.flatMap(c => norm(row[c]).split(/[,;]+/).map(norm))) {
      if (!raw) continue;
      add(clean(raw), i, exact);
      const d = alnum(raw);
      if (d.length >= 3) { add(d, i); add(stripZeros(d), i); }
    }
  });
}

function parseWorkbook(buf, name) {
  const wb = XLSX.read(buf, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
  if (!aoa.length) throw new Error('Таблица пустая');
  const width = Math.max(...aoa.map(r => r.length));
  let head = aoa.slice(0, 20).findIndex(r => r.filter(c => /артикул|штрих|наимен|^код$/i.test(norm(c))).length >= 2);
  if (head < 0) head = 0;
  const headers = Array.from({ length: width }, (_, i) => norm(aoa[head][i]) || 'Колонка ' + (i + 1));
  const rows = aoa.slice(head + 1).map(r => Array.from({ length: width }, (_, i) => norm(r[i])));
  return { name, headers, rows: rows.filter(r => r.some(Boolean)) };
}

/* ---------- встроенная база (base.bin) ---------- */
async function decrypt(bytes, pass) {
  const base = await crypto.subtle.importKey('raw', new TextEncoder().encode(pass), 'PBKDF2', false, ['deriveKey']);
  const key = await crypto.subtle.deriveKey({ name: 'PBKDF2', salt: bytes.slice(4, 20), iterations: 310000, hash: 'SHA-256' },
    base, { name: 'AES-GCM', length: 256 }, false, ['decrypt']);
  return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: bytes.slice(20, 32) }, key, bytes.slice(32)));
}
let baseBusy = false;
async function downloadBase() {
  if (baseBusy || locked) return;
  baseBusy = true; $('btnBase').disabled = true;
  try {
    setStatus('Скачиваю базу…');
    const res = await fetch('base.bin', { cache: 'no-store' });
    if (!res.ok) throw new Error('файл базы не найден на сайте');
    let bytes = new Uint8Array(await res.arrayBuffer());
    if (String.fromCharCode(...bytes.slice(0, 4)) === 'ENC1') {
      const pass = prompt('Пароль базы:'); if (!pass) throw new Error('пароль не введён');
      try { bytes = await decrypt(bytes, pass.trim()); } catch (_) { throw new Error('неверный пароль'); }
    }
    setStatus('Распаковываю базу…');
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
    table = await new Response(stream).json();
    prefs.col = -1; prefs.bc = table.headers.findIndex(h => /штрих/i.test(h)); prefs.type = 'AUTO';
    await DB.set('table', table); await savePrefs();
    buildIndex(); fillSelects(); $('btnBase').classList.add('hide');
    setStatus(`База загружена: ${table.rows.length} строк. Включите камеру.`);
  } catch (e) {
    setStatus('Базу скачать не удалось: ' + e.message); $('btnBase').classList.remove('hide');
  } finally { baseBusy = false; $('btnBase').disabled = false; }
}

/* ---------- настройки ---------- */
function fillSelects() {
  const sc = $('selCol'), sb = $('selBc');
  sc.innerHTML = '<option value="-1">Любая (искать по всей таблице)</option>';
  sb.innerHTML = '<option value="-1">Найденный артикул</option>';
  if (table) table.headers.forEach((h, i) => {
    sc.add(new Option(h, i)); sb.add(new Option(h, i));
  });
  sc.value = prefs.col; sb.value = prefs.bc; $('selType').value = prefs.type;
  $('fileInfo').textContent = table ? `${table.name} — строк: ${table.rows.length}` : 'Файл не загружен';
}
async function savePrefs() { await DB.set('prefs', prefs); }

$('btnBase').onclick = downloadBase;
$('btnBaseAgain').onclick = () => { $('dlg').close(); downloadBase(); };
$('btnSettings').onclick = () => { fillSelects(); $('dlg').showModal(); };
$('btnFile').onclick = () => $('file').click();
$('file').onchange = async e => {
  const f = e.target.files[0]; if (!f) return;
  try {
    setStatus('Читаю файл… большая база может грузиться минуту, не закрывайте приложение.');
    $('fileInfo').textContent = 'Читаю файл, подождите…';
    const buf = await f.arrayBuffer(); await new Promise(r => setTimeout(r, 100));
    table = parseWorkbook(buf, f.name);
    prefs.col = -1; prefs.bc = table.headers.findIndex(h => /штрих/i.test(h)); prefs.type = 'AUTO';
    await DB.set('table', table); await savePrefs();
    buildIndex(); fillSelects();
    setStatus(`Таблица загружена: ${table.rows.length} строк.`);
  } catch (err) { alert('Не удалось прочитать файл: ' + err.message); }
  e.target.value = '';
};
$('selCol').onchange = async e => { prefs.col = +e.target.value; await savePrefs(); buildIndex(); };
$('selBc').onchange = async e => { prefs.bc = +e.target.value; await savePrefs(); };
$('selType').onchange = async e => { prefs.type = e.target.value; await savePrefs(); };

/* ---------- размер рамки (хранится на этом телефоне) ---------- */
const clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, +v || lo));
function applyFrame() {
  const w = clamp(prefs.fw ?? 88, 30, 96), h = clamp(prefs.fh ?? 90, 40, 220);
  $('cam').style.setProperty('--fw', w + '%'); $('cam').style.setProperty('--fh', h + 'px');
  $('rngW').value = w; $('rngH').value = h;
  $('outW').textContent = w + '%'; $('outH').textContent = h;
}
for (const [id, key] of [['rngW', 'fw'], ['rngH', 'fh']]) {
  $(id).oninput = e => { prefs[key] = +e.target.value; applyFrame(); $('dlg').classList.add('peek'); };
  $(id).onchange = async () => { $('dlg').classList.remove('peek'); await savePrefs(); };
  for (const ev of ['pointerup', 'pointercancel', 'blur']) $(id).addEventListener(ev, () => $('dlg').classList.remove('peek'));
}
$('btnSizeReset').onclick = async () => { prefs.fw = 88; prefs.fh = 90; applyFrame(); await savePrefs(); };

function setStatus(t) { $('status').textContent = t; }

/* ---------- штрихкод ---------- */
function ean13Value(digits) {
  let d = digits.replace(/\D/g, '');
  if (d.length >= 13) return { v: d.slice(0, 13), note: d.length > 13 ? 'Для EAN-13 взяты первые 13 цифр.' : '' };
  d = d.padStart(12, '0').slice(0, 12);
  return { v: d, note: digits.replace(/\D/g, '').length < 12 ? 'Для EAN-13 номер дополнен нулями слева.' : '' };
}
function eanOk(d) {
  if (!/^(\d{8}|\d{13})$/.test(d)) return false;
  const sum = [...d.slice(0, -1)].reverse().reduce((a, c, i) => a + c * (i % 2 ? 1 : 3), 0);
  return (10 - sum % 10) % 10 === +d.slice(-1);
}
function makeBarcode(value, type) {
  if (type === 'AUTO') type = !eanOk(value) ? 'CODE128' : value.length === 13 ? 'EAN13' : 'EAN8';
  const canvas = document.createElement('canvas');
  let v = value, note = '';
  if (type === 'EAN13') { const r = ean13Value(value); v = r.v; note = r.note; }
  try {
    JsBarcode(canvas, v, { format: type, width: 3, height: 110, margin: 14, displayValue: true, fontSize: 20, background: '#ffffff' });
  } catch (e) {
    // запасной вариант, если значение не подходит под выбранный тип
    JsBarcode(canvas, v, { format: 'CODE128', width: 3, height: 110, margin: 14, displayValue: true, fontSize: 20, background: '#fff' });
    note = 'Значение не подходит для выбранного типа — использован Code 128.';
  }
  return { url: canvas.toDataURL('image/png'), note, v };
}

/* ---------- показ результата ---------- */
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
let sheetOpen = false;

function showResult(rowIdx, matchedKey) {
  const row = table.rows[rowIdx];
  const artCol = prefs.col >= 0 ? prefs.col : table.headers.findIndex(h => /артикул/i.test(h));
  const article = (artCol >= 0 && row[artCol]) || matchedKey;
  const own = prefs.bc >= 0 ? norm(row[prefs.bc]).split(/[,;]+/)[0].trim() : '';
  const bc = makeBarcode(own || article, prefs.type);
  if (prefs.bc >= 0 && !own) bc.note = 'В базе нет штрихкода для этой позиции — сделан из артикула.';
  const details = table.headers.map((h, i) => row[i] ? `<tr><td>${esc(h)}</td><td>${esc(row[i])}</td></tr>` : '').join('');
  $('sheet').innerHTML = `
    <div class="sub">Найдено в таблице</div>
    <h2>${esc(article)}</h2>
    <div id="barcodeBox"><img alt="Штрихкод" src="${bc.url}"></div>
    ${bc.note ? `<div class="warn">${esc(bc.note)}</div>` : ''}
    <table>${details}</table>
    <div class="row"><button id="btnClose" class="primary">Сканировать дальше</button></div>`;
  openSheet();
  $('btnClose').onclick = closeSheet;
}
function showMany(key, rows) {
  $('sheet').innerHTML = `<div class="sub">Артикул «${esc(key)}» встречается в ${rows.length} строках — выберите:</div>
    <div class="sugg">${rows.slice(0, 20).map(i => `<button data-i="${i}">${esc(table.rows[i].filter(Boolean).slice(0, 4).join(' · '))}</button>`).join('')}</div>
    <div class="row" style="margin-top:12px"><button id="btnClose">Отмена</button></div>`;
  openSheet();
  $('sheet').querySelectorAll('button[data-i]').forEach(b => b.onclick = () => showResult(+b.dataset.i, key));
  $('btnClose').onclick = closeSheet;
}
function showNotFound(seen, similar) {
  $('sheet').innerHTML = `<div class="sub">Не найдено в таблице</div><h2>${esc(seen || '—')}</h2>
    ${similar.length ? `<div class="sub">Возможно, это один из них:</div><div class="sugg">${similar.map(k => `<button data-k="${esc(k)}">${esc(k)}</button>`).join('')}</div>` : ''}
    <div class="row" style="margin-top:12px"><button id="btnClose" class="primary">Закрыть</button></div>`;
  openSheet();
  $('sheet').querySelectorAll('button[data-k]').forEach(b => b.onclick = () => lookupExact(b.dataset.k));
  $('btnClose').onclick = closeSheet;
}
let pauseUntil = 0;       // после закрытия камера ждёт, чтобы окно не выскочило снова сразу
function addCloseX() {
  const x = document.createElement('button');
  x.id = 'btnX'; x.type = 'button'; x.textContent = '✕'; x.setAttribute('aria-label', 'Закрыть');
  x.onclick = closeSheet;
  $('sheet').prepend(x);
}
function openSheet() { addCloseX(); sheetOpen = true; $('sheet').classList.add('open'); $('sheet').scrollTop = 0; beep(); if (navigator.vibrate) navigator.vibrate(60); }
function closeSheet() { pauseUntil = Date.now() + 2500; sheetOpen = false; $('sheet').classList.remove('open'); lastKey = ''; }

let actx;
function beep() {
  try {
    actx = actx || new (window.AudioContext || window.webkitAudioContext)();
    const o = actx.createOscillator(), g = actx.createGain();
    o.frequency.value = 880; g.gain.value = 0.15; o.connect(g); g.connect(actx.destination);
    o.start(); o.stop(actx.currentTime + 0.12);
  } catch (_) {}
}

/* ---------- поиск ---------- */
const findRows = q => exact.get(clean(q)) || index.get(alnum(q)) || index.get(stripZeros(alnum(q)));
function lookupExact(q) {
  if (!table) { setStatus('Сначала загрузите базу.'); return false; }
  const rows = findRows(q);                  // сначала со знаками / . -, потом без них
  if (!rows) return false;
  const key = clean(q);
  rows.length === 1 ? showResult(rows[0], key) : showMany(key, rows);
  return true;
}
function similarKeys(cand, max = 5) {
  const out = [];
  for (const k of index.keys()) {
    if (k.length < 4 || Math.abs(k.length - cand.length) > 1 || !/^[0-9A-ZА-Я]+$/.test(k)) continue;
    if (editDist1(k, cand)) { out.push(k); if (out.length >= max) break; }
  }
  return out;
}
function editDist1(a, b) {          // отличаются не более чем одной заменой/вставкой/удалением
  if (a === b) return false;
  if (a.length === b.length) { let d = 0; for (let i = 0; i < a.length; i++) if (a[i] !== b[i] && ++d > 1) return false; return d === 1; }
  if (a.length < b.length) [a, b] = [b, a];
  let i = 0, j = 0, skipped = false;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) { i++; j++; } else { if (skipped) return false; skipped = true; i++; }
  }
  return true;
}
$('btnManual').onclick = manualSearch;
$('manual').addEventListener('keydown', e => { if (e.key === 'Enter') manualSearch(); });
function manualSearch() {
  const q = norm($('manual').value); if (!q) return;
  $('manual').blur();
  if (!table) { setStatus('Сначала загрузите базу.'); return; }
  if (mode === 'art' && lookupExact(q)) return;
  const found = searchByName(q);
  if (found.length === 1) showResult(found[0], table.rows[found[0]][0]);
  else if (found.length) showNames(q, found);
  else showNotFound(q, mode === 'art' && !/\s/.test(q) ? similarKeys(alnum(q)) : []);
}

/* ---------- поиск по наименованию ---------- */
const fold = s => norm(s).toLowerCase().replace(/ё/g, 'е');
function searchByName(q) {
  const col = table.headers.findIndex(h => /наимен|назван/i.test(h));
  const words = fold(q).split(/\s+/).filter(Boolean);
  if (col < 0 || words.join('').length < 2) return [];
  const full = words.join(' '), head = [], rest = [], seen = new Set();
  table.rows.forEach((row, i) => {
    const name = fold(row[col]);
    if (!words.every(w => name.includes(w))) return;
    const same = row.slice(0, 3).join('|'); if (seen.has(same)) return; seen.add(same);
    (name.includes(full) ? head : rest).push(i);     // сначала совпадения всей фразой
  });
  return head.concat(rest);
}
function showNames(q, found) {
  const nameCol = table.headers.findIndex(h => /наимен|назван/i.test(h));
  const artCol = table.headers.findIndex(h => /артикул/i.test(h));
  const max = 100;
  $('sheet').innerHTML = `<div class="sub">По запросу «${esc(q)}» найдено: ${found.length}${found.length > max ? `, показаны первые ${max}. Добавьте слово, чтобы сузить поиск.` : ''}</div>
    <div class="list">${found.slice(0, max).map(i => `<button data-i="${i}">${esc(table.rows[i][nameCol])}<small>${esc(artCol >= 0 ? table.rows[i][artCol] : '')}</small></button>`).join('')}</div>
    <div class="row" style="margin-top:12px"><button id="btnClose">Закрыть</button></div>`;
  openSheet();
  $('sheet').querySelectorAll('button[data-i]').forEach(b => b.onclick = () => {
    const i = +b.dataset.i; showResult(i, table.rows[i][artCol >= 0 ? artCol : 0]);
  });
  $('btnClose').onclick = closeSheet;
}

/* ---------- камера ---------- */
const video = $('video');
let stream = null, track = null, scanning = false;

async function startCamera() {
  if (!navigator.mediaDevices?.getUserMedia) {
    $('camMsg').textContent = 'Камера недоступна: откройте приложение по https:// адресу.'; return;
  }
  try {
    stream = await navigator.mediaDevices.getUserMedia({
      audio: false,
      video: { facingMode: { ideal: 'environment' }, width: { ideal: 1920 }, height: { ideal: 1080 } }
    });
  } catch (e) {
    $('camMsg').textContent = 'Нет доступа к камере: ' + (e.message || e.name) + '. Разрешите камеру в настройках браузера.'; return;
  }
  video.srcObject = stream; await video.play().catch(() => {});
  track = stream.getVideoTracks()[0];
  $('camMsg').classList.add('hide');
  // непрерывная автофокусировка и фонарик, если поддерживаются
  const caps = track.getCapabilities ? track.getCapabilities() : {};
  if (caps.focusMode?.includes?.('continuous')) track.applyConstraints({ advanced: [{ focusMode: 'continuous' }] }).catch(() => {});
  $('btnCam').textContent = 'Остановить камеру';
  scanning = true; loadOcr().then(loop);
}
function stopCamera() {
  scanning = false;
  stream?.getTracks().forEach(t => t.stop()); stream = null; track = null; video.srcObject = null;
  $('camMsg').classList.remove('hide'); $('camMsg').textContent = 'Камера выключена';
  $('btnCam').textContent = 'Включить камеру'; $('seen').textContent = '';
}
$('btnCam').onclick = () => stream ? stopCamera() : startCamera();

/* ---------- распознавание ---------- */
let worker = null, workerP = null;
function loadOcr() {
  if (workerP) return workerP;
  setStatus('Загрузка модуля распознавания…');
  const base = new URL('./', location.href).href;
  workerP = Tesseract.createWorker('eng', 1, {
    workerPath: base + 'worker.min.js', corePath: base, langPath: base, gzip: true, workerBlobURL: false
  }).then(async w => {
    await w.setParameters({ tessedit_char_whitelist: '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz-/.', tessedit_pageseg_mode: '7', user_defined_dpi: '300' });
    worker = w; setStatus('Наведите рамку на артикул (цифры/буквы).'); return w;
  }).catch(e => { workerP = null; setStatus('Ошибка загрузки OCR: ' + e.message); throw e; });
  return workerP;
}

const crop = document.createElement('canvas');
function grabFrame() {
  const vw = video.videoWidth, vh = video.videoHeight; if (!vw) return null;
  const box = $('cam').getBoundingClientRect(), fr = $('frame').getBoundingClientRect();
  const s = Math.max(box.width / vw, box.height / vh);
  const ox = (box.width - vw * s) / 2, oy = (box.height - vh * s) / 2;
  let sx = (fr.left - box.left - ox) / s, sy = (fr.top - box.top - oy) / s, sw = fr.width / s, sh = fr.height / s;
  sx = Math.max(0, sx); sy = Math.max(0, sy); sw = Math.min(sw, vw - sx); sh = Math.min(sh, vh - sy);
  const k = Math.min(1, 1400 / sw);                       // не раздуваем слишком большие кадры
  crop.width = Math.round(sw * k); crop.height = Math.round(sh * k);
  const ctx = crop.getContext('2d', { willReadFrequently: true });
  ctx.drawImage(video, sx, sy, sw, sh, 0, 0, crop.width, crop.height);
  // серый + растяжение контраста
  const img = ctx.getImageData(0, 0, crop.width, crop.height), d = img.data;
  let lo = 255, hi = 0;
  for (let i = 0; i < d.length; i += 4) {
    const g = (d[i] * 299 + d[i + 1] * 587 + d[i + 2] * 114) / 1000; d[i] = g;
    if (g < lo) lo = g; if (g > hi) hi = g;
  }
  const span = Math.max(40, hi - lo);
  for (let i = 0; i < d.length; i += 4) { const g = Math.max(0, Math.min(255, (d[i] - lo) * 255 / span)); d[i] = d[i + 1] = d[i + 2] = g; }
  ctx.putImageData(img, 0, 0);
  return crop;
}

function candidatesFrom(text) {
  const out = new Set();
  const push = x => { const c = clean(x); if (alnum(c).length >= 4) out.add(c); };
  for (const ln of text.split(/\n+/)) { push(ln); ln.split(/\s+/).forEach(push); }
  return [...out];
}

/* ---------- режим «по названию» ---------- */
let mode = 'art', nameWorkerP = null, nameWorker = null, foldedNames = null;
// похожие латинские и русские буквы считаем одинаковыми (распознавание их путает)
const LOOK = { a: 'а', b: 'в', c: 'с', e: 'е', h: 'н', k: 'к', m: 'м', o: 'о', p: 'р', t: 'т', x: 'х', y: 'у' };
const look = s => fold(s).replace(/[abcehkmoptxy]/g, c => LOOK[c]);
const nameCol = () => table.headers.findIndex(h => /наимен|назван/i.test(h));
function matchScanned(text) {
  const words = [...new Set(look(text).split(/[^0-9a-zа-я./-]+/).map(w => w.replace(/^[./-]+|[./-]+$/g, '')).filter(w => w.length >= 3))];
  const col = nameCol(); if (col < 0 || !words.length) return [];
  foldedNames = foldedNames || table.rows.map(r => look(r[col]));
  const need = Math.max(Math.min(2, words.length), Math.ceil(words.length * 0.6));
  if (words.length === 1 && words[0].length < 5) return [];
  const hits = [];
  foldedNames.forEach((name, i) => {
    let n = 0; for (const w of words) if (name.includes(w)) n++;
    if (n >= need) hits.push([n, i]);
  });
  return hits.sort((a, b) => b[0] - a[0] || a[1] - b[1]).slice(0, 100).map(h => h[1]);
}
function loadNameOcr() {
  if (nameWorkerP) return nameWorkerP;
  setStatus('Загрузка распознавания русского текста…');
  const base = new URL('./', location.href).href;
  nameWorkerP = Tesseract.createWorker(['rus', 'eng'], 1, {
    workerPath: base + 'worker.min.js', corePath: base, langPath: base, gzip: true, workerBlobURL: false
  }).then(async w => {
    await w.setParameters({ tessedit_pageseg_mode: '6', user_defined_dpi: '300' });
    nameWorker = w; if (mode === 'name') setStatus('Наведите рамку на название товара.'); return w;
  }).catch(e => { nameWorkerP = null; setStatus('Ошибка загрузки распознавания: ' + e.message); });
  return nameWorkerP;
}
function setMode(m) {
  mode = m; lastKey = ''; lastMiss = '';
  showSeen('', false);
  $('btnMode').textContent = m === 'name' ? '🔢 По артикулу' : '🔤 По названию';
  $('manual').placeholder = m === 'name' ? 'Наименование товара' : 'Артикул, код или название';
  if (m === 'name') { loadNameOcr(); if (nameWorker) setStatus('Наведите рамку на название товара.'); }
  else setStatus('Наведите рамку на артикул (цифры/буквы).');
}
$('btnMode').onclick = () => setMode(mode === 'art' ? 'name' : 'art');

async function scanName(c) {
  const { data } = await nameWorker.recognize(c);
  if (mode !== 'name' || sheetOpen || !scanning) return;
  const text = data.text.replace(/\s+/g, ' ').trim();
  const found = table ? matchScanned(text) : [];
  showSeen(text.slice(0, 40), found.length > 0);
  if (!found.length) { lastMiss = ''; return; }
  const top = 'name:' + found[0];
  if (top === lastKey) return;
  if (top !== lastMiss) { lastMiss = top; return; }     // ждём два одинаковых кадра подряд
  lastKey = top; showNames(text.slice(0, 60), found);
}

function showSeen(text, known) {
  const el = $('seen');
  el.textContent = text || (scanning ? '…' : '');
  el.className = !text || !table ? '' : known ? 'ok' : 'no';
}

let lastKey = '', lastMiss = '', missCount = 0;
async function loop() {
  while (scanning) {
    if (sheetOpen || Date.now() < pauseUntil || !(mode === 'name' ? nameWorker : worker)) { await sleep(300); continue; }
    const c = grabFrame(); if (!c) { await sleep(300); continue; }
    try {
      if (mode === 'name') { await scanName(c); await sleep(150); continue; }
      const { data } = await worker.recognize(c);
      const cands = candidatesFrom(data.text || '');
      if (mode !== 'art') continue;
      const known = cands.find(findRows);
      showSeen(known || cands[0] || clean(data.text), !!known);
      let found = false;
      for (const cand of cands) {
        if (cand === lastKey) { found = true; break; }
        if (findRows(cand)) { lastKey = cand; lookupExact(cand); found = true; break; }
      }
      if (!found && table && cands[0]) {
        // стабильно читается число, которого нет в таблице → покажем похожие
        if (cands[0] === lastMiss) { if (++missCount >= 3) { missCount = 0; lastMiss = ''; showNotFound(cands[0], similarKeys(alnum(cands[0]))); } }
        else { lastMiss = cands[0]; missCount = 1; }
      }
    } catch (e) { console.error(e); }
    await sleep(150);
  }
}
const sleep = ms => new Promise(r => setTimeout(r, ms));

/* ---------- удалённая остановка (status.json на сайте) ---------- */
const OFFLINE_DAYS = 14;          // столько приложение работает без связи с сайтом
let locked = false, checking = null;

async function lock(text, wipe) {
  locked = true;
  stopCamera(); closeSheet(); if ($('dlg').open) $('dlg').close();
  let el = $('lock');
  if (!el) {
    el = document.createElement('div'); el.id = 'lock';
    el.style.cssText = 'position:fixed;inset:0;z-index:100;background:#111827;color:#fff;display:flex;flex-direction:column;gap:16px;align-items:center;justify-content:center;text-align:center;padding:32px;font-size:18px';
    el.innerHTML = '<div></div><button>Проверить снова</button>';
    el.lastChild.onclick = () => checkStatus();
    document.body.appendChild(el);
  }
  el.firstChild.textContent = text;
  $('app').inert = true;
  if (wipe) { table = null; index = new Map(); exact = new Map(); foldedNames = null; $('sheet').innerHTML = ''; await DB.set('table', null); }
}
function unlock() {
  locked = false; $('lock')?.remove(); $('app').inert = false;
  if (!table) downloadBase();
}
function checkStatus() {
  checking = checking || (async () => {
    let lic = (await DB.get('license')) || {};
    try {
      const ctl = new AbortController(); setTimeout(() => ctl.abort(), 8000);
      const res = await fetch('status.json?t=' + Date.now(), { cache: 'no-store', signal: ctl.signal });
      if (!res.ok) throw new Error(res.status);
      const st = await res.json();
      lic = { ok: Date.now(), stopped: st.active !== true, message: st.message };
      await DB.set('license', lic);
    } catch (_) { /* нет связи — решаем по последней проверке */ }
    const age = Date.now() - (lic.ok || 0);
    if (lic.stopped) await lock(lic.message || 'Проект остановлен.', true);
    else if (!lic.ok || age > OFFLINE_DAYS * 864e5 || age < -36e5)     // срок вышел или переведены часы
      await lock('Подключитесь к интернету, чтобы продолжить работу.', false);
    else if (locked) unlock();
  })().finally(() => { checking = null; });
  return checking;
}
setInterval(checkStatus, 5 * 60 * 1000);
window.addEventListener('online', checkStatus);
document.addEventListener('visibilitychange', () => { if (!document.hidden) checkStatus(); });

/* ---------- запуск ---------- */
(async function init() {
  try {
    const [t, p] = await Promise.all([DB.get('table'), DB.get('prefs')]);
    if (p) prefs = Object.assign(prefs, p);
    if (t) { table = t; buildIndex(); setStatus(`Таблица: ${t.name} (${t.rows.length} строк). Включите камеру.`); }
  } catch (e) { console.error(e); }
  applyFrame();
  await checkStatus();
  if (!table) downloadBase();
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(console.error);
})();
