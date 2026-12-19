'use strict';
/* =========================================================
   Gadscanner — app logic
   ========================================================= */

const OUT_DIM = 2400;          // saved page resolution (long side)
const CAPTURE_DIM = 3264;      // max captured photo resolution
const PREVIEW_DIM = 900;
const AUTO_FRAMES = 6;         // ~1.2s of stable frames → auto capture
const TESS_URL = 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js';
const PDFJS_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
const PDFJS_WORKER = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
const PPTX_URL = 'https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js';
const JSQR_URL = 'https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.js';
const LEGACY_KEY = 'gadscanner_docs_v1';

const prefs = {
  get(k, d) { const v = localStorage.getItem('gs_' + k); return v === null ? d : v; },
  set(k, v) { try { localStorage.setItem('gs_' + k, v); } catch (e) {} }
};

/* ================= IndexedDB ================= */
const DB = {
  db: null,
  open() {
    return new Promise((res, rej) => {
      const r = indexedDB.open('gadscanner', 1);
      r.onupgradeneeded = () => {
        const d = r.result;
        if (!d.objectStoreNames.contains('docs')) d.createObjectStore('docs', { keyPath: 'id' });
        if (!d.objectStoreNames.contains('pages')) d.createObjectStore('pages', { keyPath: 'id' });
      };
      r.onsuccess = () => { this.db = r.result; res(); };
      r.onerror = () => rej(r.error);
    });
  },
  run(store, mode, fn) {
    return new Promise((res, rej) => {
      const t = this.db.transaction(store, mode);
      const req = fn(t.objectStore(store));
      t.oncomplete = () => res(req && 'result' in req ? req.result : undefined);
      t.onerror = () => rej(t.error);
      t.onabort = () => rej(t.error || new Error('aborted'));
    });
  },
  getAll(store) { return this.run(store, 'readonly', s => s.getAll()); },
  get(store, id) { return this.run(store, 'readonly', s => s.get(id)); },
  put(store, obj) { return this.run(store, 'readwrite', s => { s.put(obj); }); },
  del(store, id) { return this.run(store, 'readwrite', s => { s.delete(id); }); },
  clear(store) { return this.run(store, 'readwrite', s => { s.clear(); }); }
};

/* ================= State ================= */
let docs = [];
let currentView = 'home', currentTab = 'home';
let curDoc = null, curPages = [];
const pageUrlMap = new Map();
let selectMode = false, selectedIdx = new Set();
let listSelect = new Set();
let folderFilter = '';
let sortMode = prefs.get('sort', 'new');

/* ================= Small UI helpers ================= */
let toastTimer;
function toast(msg, ms = 2400) {
  const t = $('toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.add('hidden'), ms);
}
function busy(msg) { $('busy-text').textContent = msg || 'جاري المعالجة...'; $('busy').classList.remove('hidden'); }
function unbusy() { $('busy').classList.add('hidden'); }
const isBusy = () => !$('busy').classList.contains('hidden');
function fmtSize(b) { return b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(b / 1024)) + ' KB'; }
function pad2(n) { return String(n).padStart(2, '0'); }
function fmtDateTime(ts) { const d = new Date(ts); return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`; }
function titleStamp() { const d = new Date(); return `${pad2(d.getDate())}-${pad2(d.getMonth() + 1)}-${d.getFullYear()} ${pad2(d.getHours())}.${pad2(d.getMinutes())}`; }
/* Wraps Latin/number runs in LTR isolates so mixed Arabic/English titles and dates display in the right order */
function bidiHtml(t) {
  t = String(t || '');
  const re = /[0-9A-Za-z][0-9A-Za-z .:\-\/_()+,]*[0-9A-Za-z)]|[0-9A-Za-z]/g;
  let out = '', last = 0, m;
  while ((m = re.exec(t))) { out += esc(t.slice(last, m.index)) + `<bdi dir="ltr">${esc(m[0])}</bdi>`; last = m.index + m[0].length; }
  return out + esc(t.slice(last));
}
function safeName(s) { return String(s || 'Gadscanner').replace(/[\\/:*?"<>|]+/g, '_').trim().slice(0, 80) || 'Gadscanner'; }

const modalHooks = {};
function openModal(id, onClose) { modalHooks[id] = onClose || null; $(id).classList.remove('hidden'); ensureHistory(); }
function closeModal(id) {
  $(id).classList.add('hidden');
  const h = modalHooks[id]; delete modalHooks[id];
  if (h) h();
}
function closeModalSilently(id) { delete modalHooks[id]; $(id).classList.add('hidden'); }

function showSheet(title, items) {
  $('sheet-title').textContent = title || '';
  const box = $('sheet-items'); box.innerHTML = '';
  items.filter(Boolean).forEach(it => {
    const b = document.createElement('button');
    b.className = 'w-full text-right px-3 py-3 rounded-xl text-sm font-bold hover:bg-slate-50 active:bg-slate-100 ' + (it.danger ? 'text-rose-600' : 'text-slate-800');
    b.textContent = it.label;
    b.onclick = () => { closeModalSilently('modal-sheet'); it.action(); };
    box.appendChild(b);
  });
  openModal('modal-sheet');
}

function showText(title, text, actions) {
  $('text-title').textContent = title;
  $('text-body').value = text;
  const box = $('text-actions'); box.innerHTML = '';
  const all = [
    { label: 'نسخ', primary: true, action: async () => { try { await navigator.clipboard.writeText($('text-body').value); toast('تم النسخ'); } catch (e) { $('text-body').select(); document.execCommand('copy'); toast('تم النسخ'); } } },
    { label: 'مشاركة', action: () => shareText($('text-body').value) },
    ...(actions || []),
    { label: 'إغلاق', action: () => closeModal('modal-text') }
  ];
  all.forEach(a => {
    const b = document.createElement('button');
    b.className = 'flex-1 min-w-[72px] py-2.5 rounded-xl text-xs font-bold ' + (a.primary ? 'bg-teal-600 text-white' : 'bg-slate-100 text-slate-700');
    b.textContent = a.label; b.onclick = a.action; box.appendChild(b);
  });
  openModal('modal-text');
}

/* ================= Navigation & back button ================= */
function ensureHistory() { if (!history.state || history.state.gs !== 1) history.pushState({ gs: 1 }, ''); }
function showView(v) {
  currentView = v;
  $('app-shell').classList.toggle('hidden', v !== 'home');
  ['camera', 'crop', 'batch', 'doc', 'page', 'qr'].forEach(id => $('view-' + id).classList.toggle('hidden', id !== v));
  if (v === 'home') renderLists();
  else ensureHistory();
}
function handleBack() {
  if (isBusy()) return true;
  const open = [...document.querySelectorAll('.gs-modal')].find(m => !m.classList.contains('hidden'));
  if (open) { closeModal(open.id); return true; }
  if (placing) { cancelPlacement(); return true; }
  if (erasing) { cancelErase(); return true; }
  switch (currentView) {
    case 'camera': closeCamera(); return true;
    case 'crop': cropCancel(); return true;
    case 'batch': cancelBatch(); return true;
    case 'page': closePageEditor(); return true;
    case 'qr': closeQR(); return true;
    case 'doc': if (selectMode) exitSelectMode(); else closeDocument(); return true;
    default:
      if (listSelect.size) { clearListSelect(); return true; }
      if (currentTab !== 'home') { switchTab('home'); return true; }
      return false;
  }
}
window.addEventListener('popstate', () => {
  if (handleBack()) history.pushState({ gs: 1 }, '');
  else toast('اضغط رجوع مرة تانية للخروج');
});

/* ================= Tools registry ================= */
const ICONS = {
  scan: 'M4 7V5a1 1 0 011-1h2m10 0h2a1 1 0 011 1v2M4 17v2a1 1 0 001 1h2m10 0h2a1 1 0 001-1v-2M7 12h10',
  pdf: 'M7 21h10a2 2 0 002-2V9.414a1 1 0 00-.293-.707l-5.414-5.414A1 1 0 0012.586 3H7a2 2 0 00-2 2v14a2 2 0 002 2zM9 13h6m-6 4h4',
  image: 'M4 16l4.586-4.586a2 2 0 012.828 0L16 16m-2-2l1.586-1.586a2 2 0 012.828 0L20 14m-6-6h.01M6 20h12a2 2 0 002-2V6a2 2 0 00-2-2H6a2 2 0 00-2 2v12a2 2 0 002 2z',
  folderIn: 'M3 7a2 2 0 012-2h4l2 2h8a2 2 0 012 2v9a2 2 0 01-2 2H5a2 2 0 01-2-2V7zm9 3v6m0 0l-3-3m3 3l3-3',
  id: 'M3 7a2 2 0 012-2h14a2 2 0 012 2v10a2 2 0 01-2 2H5a2 2 0 01-2-2V7zm4 3h4m-4 4h2m5-3h3m-3 3h3',
  text: 'M4 6h16M8 6v12m8-12v12M6 18h4m4 0h4',
  user: 'M16 7a4 4 0 11-8 0 4 4 0 018 0zM12 14a7 7 0 00-7 7h14a7 7 0 00-7-7z',
  grid: 'M4 6a2 2 0 012-2h2a2 2 0 012 2v2a2 2 0 01-2 2H6a2 2 0 01-2-2V6zm10 0a2 2 0 012-2h2a2 2 0 012 2v2a2 2 0 01-2 2h-2a2 2 0 01-2-2V6zM4 16a2 2 0 012-2h2a2 2 0 012 2v2a2 2 0 01-2 2H6a2 2 0 01-2-2v-2zm10 0a2 2 0 012-2h2a2 2 0 012 2v2a2 2 0 01-2 2h-2a2 2 0 01-2-2v-2z',
  book: 'M12 6.253v13m0-13C10.832 5.477 9.246 5 7.5 5S4.168 5.477 3 6.253v13C4.168 18.477 5.754 18 7.5 18s3.332.477 4.5 1.253m0-13C13.168 5.477 14.754 5 16.5 5c1.747 0 3.332.477 4.5 1.253v13C19.832 18.477 18.247 18 16.5 18c-1.746 0-3.332.477-4.5 1.253',
  board: 'M4 5h16v10H4zM8 21l4-6 4 6M7 9c2-2 3 2 5 0s3 2 5 0',
  clock: 'M12 8v4l3 3m6-3a9 9 0 11-18 0 9 9 0 0118 0z',
  word: 'M7 21h10a2 2 0 002-2V9.414a1 1 0 00-.293-.707l-5.414-5.414A1 1 0 0012.586 3H7a2 2 0 00-2 2v14a2 2 0 002 2zM8 12l1.5 5 1.5-4 1.5 4 1.5-5',
  ppt: 'M7 21h10a2 2 0 002-2V9.414a1 1 0 00-.293-.707l-5.414-5.414A1 1 0 0012.586 3H7a2 2 0 00-2 2v14a2 2 0 002 2zM10 18v-6h2.5a2 2 0 010 4H10',
  images: 'M8 7V5a2 2 0 012-2h9a2 2 0 012 2v9a2 2 0 01-2 2h-2M5 8h9a2 2 0 012 2v9a2 2 0 01-2 2H5a2 2 0 01-2-2v-9a2 2 0 012-2zm0 10l3-3 2 2 2-2 3 3',
  long: 'M8 3h8a1 1 0 011 1v16a1 1 0 01-1 1H8a1 1 0 01-1-1V4a1 1 0 011-1zm-1 6h10M7 15h10',
  sign: 'M15.232 5.232l3.536 3.536M9 11l6.232-6.232a2.5 2.5 0 113.536 3.536L12.536 14.536 8 16l1-5zM4 20h16',
  stamp: 'M12 3a3 3 0 00-3 3c0 1.5 1 2.5 1 4v1H6a2 2 0 00-2 2v2h16v-2a2 2 0 00-2-2h-4v-1c0-1.5 1-2.5 1-4a3 3 0 00-3-3zM5 19h14',
  eraser: 'M16.5 3.5l4 4-11 11H5l-2-2 13.5-13zM9.5 18.5l-5-5M14 21h7',
  xmark: 'M4 6h16v12H4zM8 9l8 6m0-6l-8 6',
  merge: 'M8 7h12m0 0l-4-4m4 4l-4 4m0 6H4m0 0l4 4m-4-4l4-4',
  extract: 'M9 13h6m-3-3v6M7 21h10a2 2 0 002-2V9.414a1 1 0 00-.293-.707l-5.414-5.414A1 1 0 0012.586 3H7a2 2 0 00-2 2v14a2 2 0 002 2z',
  reorder: 'M7 16V4m0 0L3 8m4-4l4 4m6 0v12m0 0l4-4m-4 4l-4-4',
  lock: 'M12 15v2m-6 4h12a2 2 0 002-2v-6a2 2 0 00-2-2H6a2 2 0 00-2 2v6a2 2 0 002 2zm10-10V7a4 4 0 00-8 0v4h8z',
  compress: 'M4 14h6m0 0v6m0-6l-7 7m17-11h-6m0 0V4m0 6l7-7',
  qr: 'M4 4h6v6H4zM14 4h6v6h-6zM4 14h6v6H4zM14 14h2v2h-2zM18 14h2v2h-2zM14 18h2v2h-2zM18 18h2v2h-2z',
  print: 'M17 17h2a2 2 0 002-2v-4a2 2 0 00-2-2H5a2 2 0 00-2 2v4a2 2 0 002 2h2m2 4h6a2 2 0 002-2v-4a2 2 0 00-2-2H9a2 2 0 00-2 2v4a2 2 0 002 2zm8-12V5a2 2 0 00-2-2H9a2 2 0 00-2 2v4h10z',
  share: 'M8.684 13.342C8.886 12.938 9 12.482 9 12c0-.482-.114-.938-.316-1.342m0 2.684a3 3 0 110-2.684m0 2.684l6.632 3.316m-6.632-6l6.632-3.316m0 0a3 3 0 105.367-2.684 3 3 0 00-5.367 2.684zm0 9.316a3 3 0 105.368 2.684 3 3 0 00-5.368-2.684z',
  home: 'M3 12l2-2m0 0l7-7 7 7M5 10v10a1 1 0 001 1h3m10-11l2 2m-2-2v10a1 1 0 01-1 1h-3m-6 0a1 1 0 001-1v-4a1 1 0 011-1h2a1 1 0 011 1v4a1 1 0 001 1m-6 0h6',
  files: 'M3 7a2 2 0 012-2h4l2 2h8a2 2 0 012 2v9a2 2 0 01-2 2H5a2 2 0 01-2-2V7z',
  gear: 'M10.325 4.317c.426-1.756 2.924-1.756 3.35 0a1.724 1.724 0 002.573 1.066c1.543-.94 3.31.826 2.37 2.37a1.724 1.724 0 001.065 2.572c1.756.426 1.756 2.924 0 3.35a1.724 1.724 0 00-1.066 2.573c.94 1.543-.826 3.31-2.37 2.37a1.724 1.724 0 00-2.572 1.065c-.426 1.756-2.924 1.756-3.35 0a1.724 1.724 0 00-2.573-1.066c-1.543.94-3.31-.826-2.37-2.37a1.724 1.724 0 00-1.065-2.572c-1.756-.426-1.756-2.924 0-3.35a1.724 1.724 0 001.066-2.573c-.94-1.543.826-3.31 2.37-2.37.996.608 2.296.07 2.572-1.065zM15 12a3 3 0 11-6 0 3 3 0 016 0z',
  crop: 'M6 2v14a2 2 0 002 2h14M2 6h14a2 2 0 012 2v14',
  rotL: 'M3 10h10a6 6 0 016 6v2M3 10l5 5m-5-5l5-5',
  rotR: 'M21 10H11a6 6 0 00-6 6v2m16-8l-5 5m5-5l-5-5',
  trash: 'M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6M9 7h6m-7 0V5a1 1 0 011-1h4a1 1 0 011 1v2',
  select: 'M9 12l2 2 4-4M5 4h14a1 1 0 011 1v14a1 1 0 01-1 1H5a1 1 0 01-1-1V5a1 1 0 011-1z'
};
function icon(name, cls = 'w-6 h-6') {
  return `<svg class="${cls}" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="${ICONS[name] || ''}"/></svg>`;
}

const TOOLS = {
  scan: { label: 'سكان ذكي', icon: 'scan', color: 'teal', run: () => openCamera('batch') },
  pdftools: { label: 'أدوات PDF', icon: 'pdf', color: 'rose', run: () => switchTab('tools', 'tools-edit') },
  importImg: { label: 'استيراد صور', icon: 'image', color: 'sky', input: 'image/*' },
  importFile: { label: 'استيراد ملفات', icon: 'folderIn', color: 'blue', input: 'application/pdf,image/*' },
  id: { label: 'بطاقات', icon: 'id', color: 'emerald', run: () => openCamera('id') },
  ocr: { label: 'استخراج نص', icon: 'text', color: 'teal', run: () => toolOCR() },
  idphoto: { label: 'صورة شخصية', icon: 'user', color: 'indigo', run: () => openCamera('idphoto') },
  all: { label: 'الكل', icon: 'grid', color: 'slate', run: () => switchTab('tools') },
  book: { label: 'كتاب', icon: 'book', color: 'cyan', run: () => openCamera('book') },
  whiteboard: { label: 'سبورة', icon: 'board', color: 'sky', run: () => openCamera('batch', { filter: 'whiteboard' }) },
  timestamp: { label: 'ختم الوقت', icon: 'clock', color: 'blue', run: () => docTool('timestamp') },
  word: { label: 'إلى Word', icon: 'word', color: 'blue', run: () => docTool('word') },
  ppt: { label: 'إلى PowerPoint', icon: 'ppt', color: 'orange', run: () => docTool('ppt') },
  jpg: { label: 'PDF إلى صور', icon: 'images', color: 'teal', run: () => docTool('jpg') },
  long: { label: 'صورة طويلة', icon: 'long', color: 'cyan', run: () => docTool('long') },
  sign: { label: 'توقيع', icon: 'sign', color: 'teal', run: () => docTool('sign') },
  watermark: { label: 'علامة مائية', icon: 'stamp', color: 'indigo', run: () => docTool('watermark') },
  erase: { label: 'ممحاة', icon: 'eraser', color: 'emerald', run: () => docTool('erase') },
  clearmarks: { label: 'إزالة الإضافات', icon: 'xmark', color: 'blue', run: () => docTool('clearmarks') },
  merge: { label: 'دمج ملفات', icon: 'merge', color: 'sky', run: () => toolMerge() },
  extract: { label: 'استخراج صفحات', icon: 'extract', color: 'blue', run: () => docTool('extract') },
  reorder: { label: 'ترتيب الصفحات', icon: 'reorder', color: 'blue', run: () => docTool('reorder') },
  lock: { label: 'قفل بكلمة سر', icon: 'lock', color: 'green', run: () => docTool('lock') },
  compress: { label: 'ضغط', icon: 'compress', color: 'indigo', run: () => docTool('compress') },
  qr: { label: 'مسح كود QR', icon: 'qr', color: 'teal', run: () => openQR() },
  print: { label: 'طباعة', icon: 'print', color: 'teal', run: () => docTool('print') }
};
const HOME_GRID = ['scan', 'pdftools', 'importImg', 'importFile', 'id', 'ocr', 'idphoto', 'all'];
const TOOL_SECTIONS = [
  { id: 'tools-scan', title: 'المسح', items: ['scan', 'id', 'ocr', 'idphoto', 'book', 'whiteboard', 'timestamp'] },
  { id: 'tools-import', title: 'الاستيراد', items: ['importImg', 'importFile'] },
  { id: 'tools-convert', title: 'التحويل', items: ['word', 'ppt', 'jpg', 'long'] },
  { id: 'tools-edit', title: 'التعديل', items: ['sign', 'watermark', 'erase', 'clearmarks', 'merge', 'extract', 'reorder', 'lock', 'compress'] },
  { id: 'tools-util', title: 'أدوات مساعدة', items: ['qr', 'print'] }
];

function toolTile(key) {
  const t = TOOLS[key];
  const inner = `<div class="w-14 h-14 rounded-full bg-${t.color}-50 text-${t.color}-600 flex items-center justify-center shadow-sm border border-${t.color}-100">${icon(t.icon, 'w-7 h-7')}</div>
    <span class="text-[11px] font-bold text-slate-700 leading-tight">${t.label}</span>`;
  if (t.input) {
    return `<label class="tool-btn cursor-pointer flex flex-col items-center gap-1.5 transition">${inner}
      <input type="file" accept="${t.input}" multiple class="hidden" onchange="handleImport(event)" /></label>`;
  }
  return `<button onclick="TOOLS['${key}'].run()" class="tool-btn flex flex-col items-center gap-1.5 transition">${inner}</button>`;
}
function renderStaticUI() {
  $('home-grid').innerHTML = HOME_GRID.map(toolTile).join('');
  $('tools-chips').innerHTML = TOOL_SECTIONS.map(s => `<button onclick="scrollToSection('${s.id}')" class="whitespace-nowrap py-1 hover:text-teal-600">${s.title}</button>`).join('');
  $('tools-sections').innerHTML = TOOL_SECTIONS.map(s => `
    <section id="${s.id}" class="pt-5 scroll-mt-32">
      <h3 class="text-base font-extrabold text-slate-800 mb-4">${s.title}</h3>
      <div class="grid grid-cols-4 gap-y-5 gap-x-2 text-center">${s.items.map(toolTile).join('')}</div>
    </section>`).join('');
  const navItems = [['home', 'الرئيسية', 'home'], ['files', 'الملفات', 'files'], ['tools', 'الأدوات', 'grid'], ['settings', 'الإعدادات', 'gear']];
  $('bottom-nav').innerHTML = navItems.map(([k, l, ic]) => `
    <button id="nav-${k}" onclick="switchTab('${k}')" class="flex flex-col items-center gap-0.5 px-3 text-slate-400">${icon(ic, 'w-6 h-6')}<span class="text-[11px] font-bold">${l}</span></button>`).join('');
  $('doc-tools').innerHTML = [
    ['sign', 'توقيع'], ['watermark', 'علامة مائية'], ['ocr', 'استخراج نص'], ['word', 'Word'], ['jpg', 'حفظ كصور'],
    ['compress', 'ضغط'], ['lock', 'قفل'], ['timestamp', 'ختم الوقت'], ['long', 'صورة طويلة'], ['ppt', 'PowerPoint'], ['print', 'طباعة'], ['select', 'تحديد']
  ].map(([k, l]) => `<button onclick="runDocAction('${k}')" class="px-3 py-1.5 rounded-full bg-slate-100 whitespace-nowrap active:bg-slate-200">${l}</button>`).join('');
  const sf = $('set-filter');
  sf.innerHTML = FILTERS.map(f => `<option value="${f.id}">${f.name}</option>`).join('');
  sf.value = prefs.get('filter', 'magic');
  sf.onchange = () => prefs.set('filter', sf.value);
  $('set-auto').checked = prefs.get('auto', '1') === '1';
  $('set-auto').onchange = e => { autoCapture = e.target.checked; prefs.set('auto', autoCapture ? '1' : '0'); };
  $('set-size').value = prefs.get('exSize', 'a4');
  $('set-size').onchange = e => prefs.set('exSize', e.target.value);
  $('sort-select').value = sortMode;
}
function scrollToSection(id) { const el = $(id); if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' }); }

function switchTab(tab, sectionId) {
  currentTab = tab;
  if (currentView !== 'home') showView('home');
  ['home', 'files', 'tools', 'settings'].forEach(t => {
    $('tab-' + t).classList.toggle('hidden', t !== tab);
    const nav = $('nav-' + t);
    nav.classList.toggle('text-teal-600', t === tab);
    nav.classList.toggle('text-slate-400', t !== tab);
  });
  $('shell-header').classList.toggle('hidden', tab === 'settings' || tab === 'tools');
  $('fab').classList.toggle('hidden', tab === 'settings' || tab === 'tools');
  if (tab !== 'home') ensureHistory();
  if (tab === 'settings') updateStorageInfo();
  renderLists();
  window.scrollTo(0, 0);
  if (sectionId) setTimeout(() => scrollToSection(sectionId), 50);
}

/* ================= Documents (data) ================= */
function cleanPage(p) { const o = {}; for (const k in p) if (k[0] !== '_') o[k] = p[k]; return o; }
async function persistPage(p) { await DB.put('pages', cleanPage(p)); }
async function saveDoc(doc) { doc.updated = Date.now(); await DB.put('docs', doc); }
async function getDocPages(doc) { return (await Promise.all(doc.pageIds.map(id => DB.get('pages', id)))).filter(Boolean); }

async function createDoc(title, pages, extra = {}) {
  const doc = { id: uid('doc'), title, created: Date.now(), updated: Date.now(), pageIds: [], thumb: '', folder: '', ...extra };
  for (const p of pages) { p.docId = doc.id; await persistPage(p); doc.pageIds.push(p.id); }
  doc.thumb = (pages[0] && pages[0].thumb) || '';
  await DB.put('docs', doc);
  docs.unshift(doc);
  return doc;
}
async function addPagesToDoc(doc, pages) {
  for (const p of pages) { p.docId = doc.id; await persistPage(p); doc.pageIds.push(p.id); }
  if (!doc.thumb && pages[0]) doc.thumb = pages[0].thumb;
  await saveDoc(doc);
}
async function deleteDocById(id) {
  const doc = docs.find(d => d.id === id); if (!doc) return;
  for (const pid of doc.pageIds) await DB.del('pages', pid);
  await DB.del('docs', id);
  docs = docs.filter(d => d.id !== id);
}
function copyPage(p) { const c = cleanPage(p); c.id = uid('pg'); delete c.docId; return c; }

/* Renders a page fully (orig → rotate → perspective warp → filter → overlays) */
async function renderPage(page, maxDim = OUT_DIM) {
  const md = page.maxDim || maxDim;
  const img = await loadImg(page.orig);
  const src = getSourceCanvas(img, page.rot || 0, md * 1.4);
  let c = warpPerspective(src, page.quad || FULL_QUAD(), md);
  c = applyFilter(c, page.filter || 'original');
  await drawOverlays(c, page.overlays || []);
  return c;
}
async function finalizePage(p) {
  const c = await renderPage(p);
  p.out = await canvasToBlob(c, 0.9);
  p.thumb = makeThumb(c);
  p.w = c.width; p.h = c.height;
  return p;
}

/* ================= Lists (home / files) ================= */
function filteredDocs() {
  const q = ($('search-input').value || '').trim().toLowerCase();
  let arr = docs.filter(d => !q || d.title.toLowerCase().includes(q) || (d.ocr || '').toLowerCase().includes(q));
  const cmp = sortMode === 'name' ? (a, b) => a.title.localeCompare(b.title, 'ar')
    : sortMode === 'old' ? (a, b) => a.created - b.created : (a, b) => b.updated - a.updated;
  return arr.sort(cmp);
}
function setSort(v) { sortMode = v; prefs.set('sort', v); renderLists(); }

function docRow(d, withQuick) {
  const row = document.createElement('div');
  const sel = listSelect.has(d.id);
  row.className = 'py-3';
  row.innerHTML = `
    <div class="flex items-center gap-3 cursor-pointer" data-open>
      <div class="w-16 h-20 rounded-lg bg-slate-100 overflow-hidden shrink-0 border border-slate-200 shadow-sm">
        ${d.thumb ? `<img src="${d.thumb}" class="w-full h-full object-cover object-top bg-white" loading="lazy" alt="" />` : ''}
      </div>
      <div class="flex-1 min-w-0">
        <h3 class="font-bold text-[15px] text-slate-800 truncate">${bidiHtml(d.title)}</h3>
        <p class="text-[11px] text-slate-400 mt-1 flex items-center gap-2">
          <span dir="ltr">${fmtDateTime(d.updated)}</span><span class="text-slate-300">|</span>
          <span class="flex items-center gap-0.5">${icon('files', 'w-3.5 h-3.5')} ${d.pageIds.length}</span>
          ${d.folder ? `<span class="px-1.5 rounded bg-teal-50 text-teal-700 font-bold truncate max-w-[90px]">${esc(d.folder)}</span>` : ''}
        </p>
      </div>
      <button data-check aria-label="تحديد" class="w-7 h-7 shrink-0 rounded-md border-2 flex items-center justify-center ${sel ? 'bg-teal-600 border-teal-600 text-white' : 'border-slate-300 text-transparent'}">✓</button>
    </div>
    ${withQuick ? `<div class="grid grid-cols-3 gap-2 mt-3 text-xs font-bold text-slate-700">
      <button data-q="share" class="py-2.5 rounded-xl bg-slate-100">مشاركة</button>
      <button data-q="word" class="py-2.5 rounded-xl bg-slate-100">إلى Word</button>
      <button data-q="folder" class="py-2.5 rounded-xl bg-slate-100">نقل لفولدر</button>
    </div>` : ''}`;
  row.onclick = e => {
    if (e.target.closest('[data-check]')) { toggleListSelect(d.id); return; }
    const q = e.target.closest('[data-q]');
    if (q) { quickDocAction(d.id, q.dataset.q); return; }
    if (listSelect.size) { toggleListSelect(d.id); return; }
    openDoc(d.id);
  };
  let lp;
  row.addEventListener('pointerdown', e => { if (e.target.closest('button')) return; lp = setTimeout(() => { lp = null; docMenu(d.id); }, 550); });
  ['pointerup', 'pointerleave', 'pointercancel', 'pointermove'].forEach(ev => row.addEventListener(ev, e => { if (ev === 'pointermove' && Math.abs(e.movementY) < 4) return; clearTimeout(lp); }));
  row.addEventListener('contextmenu', e => e.preventDefault());
  return row;
}

function renderLists() {
  const list = filteredDocs();
  const recents = $('home-recents'); recents.innerHTML = '';
  $('home-empty').classList.toggle('hidden', list.length > 0);
  list.slice(0, 8).forEach((d, i) => recents.appendChild(docRow(d, i === 0 && !listSelect.size)));

  const folders = [...new Set(docs.map(d => d.folder).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'ar'));
  if (folderFilter && !folders.includes(folderFilter)) folderFilter = '';
  $('folder-chips').innerHTML = ['', ...folders].map(f => `
    <button onclick="setFolderFilter(${f ? `'${esc(f).replace(/'/g, '&#39;')}'` : "''"})" class="whitespace-nowrap px-3.5 py-1.5 rounded-full text-xs font-bold ${folderFilter === f ? 'bg-teal-600 text-white' : 'bg-white text-slate-600 border border-slate-200'}">
      ${f ? '📁 ' + esc(f) : 'كل الملفات'}</button>`).join('');
  const files = list.filter(d => !folderFilter || d.folder === folderFilter);
  const fl = $('files-list'); fl.innerHTML = '';
  files.forEach(d => fl.appendChild(docRow(d, false)));
  fl.classList.toggle('hidden', !files.length);
  $('files-empty').classList.toggle('hidden', files.length > 0);
  updateListActions();
}
function setFolderFilter(f) { folderFilter = f; renderLists(); }
$('search-input').addEventListener('input', renderLists);

function toggleListSelect(id) { if (listSelect.has(id)) listSelect.delete(id); else listSelect.add(id); renderLists(); }
function clearListSelect() { listSelect.clear(); renderLists(); }
function selectAllList() { filteredDocs().forEach(d => listSelect.add(d.id)); renderLists(); }
function updateListActions() {
  const on = listSelect.size > 0;
  $('list-actions').classList.toggle('hidden', !on);
  $('bottom-nav').classList.toggle('hidden', on);
  $('fab').classList.toggle('invisible', on);
  $('list-count').textContent = `تم تحديد ${listSelect.size}`;
  if (on) ensureHistory();
}
async function listShare() {
  const ids = [...listSelect]; if (!ids.length) return;
  const opts = exportPrefs();
  busy('تجهيز الملفات...');
  try {
    const files = [];
    for (const id of ids) {
      const d = docs.find(x => x.id === id); if (!d) continue;
      const blob = await buildPdf(await getDocPages(d), opts);
      files.push(new File([blob], safeName(d.title) + '.pdf', { type: 'application/pdf' }));
    }
    unbusy();
    await offerFiles(files, 'share');
  } catch (e) { unbusy(); console.error(e); toast('حصل خطأ أثناء تجهيز الملفات'); }
}
async function listMerge() {
  const ids = [...listSelect];
  if (ids.length < 2) return toast('حدد مستندين أو أكتر للدمج');
  await mergeDocs(ids);
  clearListSelect();
}
function listMove() { chooseFolder([...listSelect], () => clearListSelect()); }
async function listDelete() {
  const ids = [...listSelect]; if (!ids.length) return;
  if (!confirm(`حذف ${ids.length} مستند نهائياً؟`)) return;
  busy('جاري الحذف...');
  for (const id of ids) await deleteDocById(id);
  unbusy(); listSelect.clear(); renderLists(); toast('تم الحذف');
}

function docMenu(id) {
  const d = docs.find(x => x.id === id); if (!d) return;
  showSheet(d.title, [
    { label: 'فتح', action: () => openDoc(id) },
    { label: 'مشاركة PDF', action: () => quickDocAction(id, 'share') },
    { label: 'إعادة تسمية', action: () => renameDoc(id) },
    { label: 'نقل لفولدر', action: () => chooseFolder([id]) },
    { label: 'نسخة مكررة', action: () => duplicateDoc(id) },
    { label: 'تحديد', action: () => toggleListSelect(id) },
    { label: 'حذف', danger: true, action: async () => { if (!confirm('حذف هذا المستند نهائياً؟')) return; await deleteDocById(id); renderLists(); toast('تم الحذف'); } }
  ]);
}
async function quickDocAction(id, act) {
  const d = docs.find(x => x.id === id); if (!d) return;
  if (act === 'folder') return chooseFolder([id]);
  const pages = await getDocPages(d);
  if (act === 'share') return openExport(pages, d.title);
  if (act === 'word') return exportWord(pages, d.title, d);
}
async function renameDoc(id) {
  const d = docs.find(x => x.id === id); if (!d) return;
  const t = prompt('الاسم الجديد:', d.title);
  if (t && t.trim()) { d.title = t.trim(); await saveDoc(d); renderLists(); }
}
async function duplicateDoc(id) {
  const d = docs.find(x => x.id === id); if (!d) return;
  busy('جاري النسخ...');
  const pages = (await getDocPages(d)).map(copyPage);
  await createDoc(d.title + ' (نسخة)', pages, { folder: d.folder || '' });
  unbusy(); renderLists(); toast('تم عمل نسخة');
}
function chooseFolder(ids, done) {
  const folders = [...new Set(docs.map(d => d.folder).filter(Boolean))];
  const apply = async f => {
    for (const id of ids) { const d = docs.find(x => x.id === id); if (d) { d.folder = f; await saveDoc(d); } }
    renderLists(); toast(f ? `تم النقل إلى "${f}"` : 'تمت الإزالة من الفولدر'); if (done) done();
  };
  showSheet('نقل إلى فولدر', [
    ...folders.map(f => ({ label: '📁 ' + f, action: () => apply(f) })),
    { label: '+ فولدر جديد...', action: () => { const n = prompt('اسم الفولدر:'); if (n && n.trim()) apply(n.trim()); } },
    { label: 'بدون فولدر', action: () => apply('') }
  ]);
}
async function mergeDocs(ids) {
  busy('جاري الدمج...');
  const pages = [];
  for (const id of ids) { const d = docs.find(x => x.id === id); if (d) (await getDocPages(d)).forEach(p => pages.push(copyPage(p))); }
  const doc = await createDoc('مدمج ' + titleStamp(), pages);
  unbusy(); toast(`تم دمج ${ids.length} مستندات (${pages.length} صفحة)`);
  await openDoc(doc.id);
}
async function deleteAllData() {
  if (!docs.length) return toast('لا توجد مستندات');
  if (!confirm('هيتم حذف كل المستندات نهائياً. متأكد؟')) return;
  if (!confirm('تأكيد أخير: الحذف مش هيترجع.')) return;
  await DB.clear('pages'); await DB.clear('docs'); docs = []; renderLists(); updateStorageInfo(); toast('تم حذف كل المستندات');
}
async function updateStorageInfo() {
  const el = $('storage-info');
  try {
    const e = await navigator.storage.estimate();
    el.textContent = `${docs.length} مستند · ${fmtSize(e.usage || 0)} مستخدم`;
  } catch (e) { el.textContent = `${docs.length} مستند`; }
}

/* ================= Camera ================= */
let stream = null, facingMode = 'environment';
let scanCtx = { mode: 'batch', targetDocId: null, filter: null, after: null };
let pending = [];
let edgeTimer = null, lastQuad = null, prevQuad = null, stableCount = 0, missCount = 0, autoArmed = true, autoCooldown = 0, capturing = false;
let autoCapture = prefs.get('auto', '1') === '1';
let torchOn = false;

const MODES = [
  { id: 'batch', label: 'مستند' },
  { id: 'id', label: 'بطاقة (وش وضهر)' },
  { id: 'book', label: 'كتاب' },
  { id: 'idphoto', label: 'صورة شخصية' }
];

cvListeners.add(updateCvBadge);
function updateCvBadge() {
  const b = $('cv-status'); if (!b) return;
  const map = { ok: ['المستشعر نشط', 'text-teal-300'], loading: ['جاري تحميل المستشعر...', 'text-amber-300'], fail: ['قص يدوي', 'text-slate-300'], idle: ['...', 'text-slate-300'] };
  const [t, c] = map[cvState] || map.idle;
  b.textContent = t; b.className = 'text-[10px] font-bold px-2.5 py-1 rounded-full bg-black/60 ' + c;
}

function newPending(blob, liveQuad = null) {
  return { id: uid('pg'), orig: blob, rot: 0, quad: null, filter: null, overlays: [], _liveQuad: liveQuad, _thumbUrl: URL.createObjectURL(blob) };
}
function clearPending() {
  pending.forEach(p => { if (p._thumbUrl) URL.revokeObjectURL(p._thumbUrl); });
  pending = [];
}

async function openCamera(mode = 'batch', opts = {}) {
  exitSelectMode(true);
  scanCtx = { mode, targetDocId: opts.addToDoc && curDoc ? curDoc.id : null, filter: opts.filter || null, after: opts.after || null };
  clearPending();
  renderModeChips(); applyModeUI();
  updateAutoBtn(); updateCvBadge();
  showView('camera');
  updateCameraHint();
  ensureOpenCV();
  await startStream();
}
function renderModeChips() {
  $('mode-chips').innerHTML = MODES.map(m => `<button onclick="setCameraMode('${m.id}')" class="px-3.5 py-1 rounded-full text-xs font-bold whitespace-nowrap ${scanCtx.mode === m.id ? 'bg-teal-600 text-white' : 'text-slate-300'}">${m.label}</button>`).join('');
}
function setCameraMode(mode) {
  if (mode === scanCtx.mode) return;
  if (pending.length) return toast('خلّص الصور الحالية الأول أو احذفها');
  scanCtx.mode = mode; renderModeChips(); applyModeUI(); updateCameraHint();
}
function applyModeUI() {
  const f = $('camera-frame');
  if (scanCtx.mode === 'id') {
    f.className = 'absolute pointer-events-none border-2 rounded-2xl transition-all border-amber-400/70 left-6 right-6 top-1/2 -translate-y-1/2 aspect-[1.586/1]';
  } else if (scanCtx.mode === 'idphoto') {
    f.className = 'absolute pointer-events-none border-2 rounded-[45%] transition-all border-white/70 left-1/2 -translate-x-1/2 top-[12%] w-[58%] aspect-[3/4]';
  } else {
    f.className = 'hidden';
  }
  $('btn-auto').classList.toggle('hidden', scanCtx.mode === 'idphoto');
}
function updateCameraHint(sub) {
  const n = pending.length, m = scanCtx.mode;
  $('camera-hint').textContent =
    m === 'id' ? (n === 0 ? 'صوّر وش البطاقة' : 'صوّر ضهر البطاقة')
      : m === 'idphoto' ? 'خلي الوش جوه الإطار والخلفية فاتحة'
        : m === 'book' ? (n === 0 ? 'صوّر صفحتين الكتاب مفتوحين' : `تم التقاط ${n}`)
          : (n === 0 ? 'وجّه الكاميرا على الورقة' : `تم التقاط ${n}`);
  if (sub !== undefined) $('camera-sub').textContent = sub;
  const fb = $('btn-finish-batch');
  fb.textContent = `تم (${n})`;
  fb.classList.toggle('opacity-40', !n); fb.classList.toggle('pointer-events-none', !n);
  const strip = $('batch-strip');
  strip.classList.toggle('hidden', !n);
  strip.innerHTML = pending.map((p, i) => `
    <div class="relative shrink-0 w-12 h-16 rounded-lg overflow-hidden border border-teal-400">
      <img src="${p._thumbUrl}" class="w-full h-full object-cover" alt="" />
      <span class="absolute top-0 right-0 bg-teal-600 text-white text-[9px] font-bold px-1">${i + 1}</span>
      <button onclick="removePendingShot(${i})" class="absolute bottom-0 left-0 right-0 bg-black/70 text-rose-300 text-[9px] font-bold">حذف</button>
    </div>`).join('');
  strip.scrollLeft = -strip.scrollWidth;
}
function removePendingShot(i) { const p = pending.splice(i, 1)[0]; if (p && p._thumbUrl) URL.revokeObjectURL(p._thumbUrl); updateCameraHint(); }

async function startStream() {
  stopStream();
  $('camera-fallback').classList.add('hidden');
  if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) { $('camera-fallback').classList.remove('hidden'); return; }
  try {
    stream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: facingMode }, width: { ideal: 3840 }, height: { ideal: 2160 } } });
  } catch (e) {
    try { stream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode } }); }
    catch (e2) { $('camera-fallback').classList.remove('hidden'); return; }
  }
  if (currentView !== 'camera') { stopStream(); return; }
  const v = $('camera-video');
  v.srcObject = stream;
  v.onloadedmetadata = () => { v.play().catch(() => {}); startEdgeLoop(); };
  const track = stream.getVideoTracks()[0];
  const caps = track && track.getCapabilities ? track.getCapabilities() : {};
  torchOn = false;
  $('btn-torch').classList.toggle('hidden', !caps.torch);
  try { if (caps.focusMode && caps.focusMode.includes('continuous')) await track.applyConstraints({ advanced: [{ focusMode: 'continuous' }] }); } catch (e) {}
}
function stopStream() {
  stopEdgeLoop();
  if (stream) { stream.getTracks().forEach(t => t.stop()); stream = null; }
  const v = $('camera-video'); if (v) v.srcObject = null;
}
async function toggleTorch() {
  const t = stream && stream.getVideoTracks()[0]; if (!t) return;
  torchOn = !torchOn;
  try { await t.applyConstraints({ advanced: [{ torch: torchOn }] }); }
  catch (e) { torchOn = false; toast('الفلاش مش مدعوم'); }
  $('btn-torch').classList.toggle('bg-amber-400', torchOn);
  $('btn-torch').classList.toggle('text-black', torchOn);
}
function switchCamera() { facingMode = facingMode === 'environment' ? 'user' : 'environment'; startStream(); }
function closeCamera() {
  stopStream(); clearPending();
  showView(scanCtx.targetDocId && curDoc ? 'doc' : 'home');
}
function toggleAutoCapture() {
  autoCapture = !autoCapture; prefs.set('auto', autoCapture ? '1' : '0');
  $('set-auto').checked = autoCapture; updateAutoBtn();
  toast(autoCapture ? 'التقاط تلقائي: شغال' : 'التقاط تلقائي: مقفول');
}
function updateAutoBtn() {
  const b = $('btn-auto');
  b.textContent = autoCapture ? 'تلقائي ✓' : 'تلقائي ✗';
  b.className = 'pointer-events-auto text-[10px] font-bold px-2.5 py-1 rounded-full ' + (autoCapture ? 'bg-teal-600 text-white' : 'bg-black/60 text-slate-300');
  b.classList.toggle('hidden', scanCtx.mode === 'idphoto');
}
document.addEventListener('visibilitychange', () => {
  if (currentView !== 'camera') return;
  if (document.hidden) stopStream(); else startStream();
});

function startEdgeLoop() { stopEdgeLoop(); prevQuad = lastQuad = null; stableCount = 0; missCount = 0; autoArmed = true; edgeTimer = setInterval(edgeTick, 200); }
function stopEdgeLoop() { if (edgeTimer) { clearInterval(edgeTimer); edgeTimer = null; } lastQuad = null; const s = $('live-edge-svg'); if (s) s.innerHTML = ''; }
function edgeTick() {
  const v = $('camera-video');
  if (cvState !== 'ok' || !v.videoWidth || document.hidden || scanCtx.mode === 'idphoto') return;
  const q = detectQuadCV(v, v.videoWidth, v.videoHeight, 360);
  if (q) {
    missCount = 0;
    const move = prevQuad ? Math.max(...q.map((p, i) => Math.hypot(p.x - prevQuad[i].x, p.y - prevQuad[i].y))) : 1;
    prevQuad = q;
    stableCount = move < 0.02 ? stableCount + 1 : 0;
    if (move > 0.08) autoArmed = true;
    lastQuad = lastQuad && move < 0.05 ? lastQuad.map((p, i) => ({ x: (p.x + q[i].x) / 2, y: (p.y + q[i].y) / 2 })) : q;
    const stable = stableCount >= AUTO_FRAMES;
    drawLiveQuad(lastQuad, stable);
    const full = scanCtx.mode === 'id' && pending.length >= 2;
    if (autoCapture && autoArmed && !full) {
      $('camera-sub').textContent = stable ? 'جاري التصوير...' : 'ثبّت الموبايل... هيتصور تلقائي';
      if (stable && !capturing && Date.now() > autoCooldown) {
        autoArmed = false; stableCount = 0; autoCooldown = Date.now() + 1500;
        capturePhoto();
      }
    } else if (autoCapture && !autoArmed) {
      $('camera-sub').textContent = 'غيّر الورقة للصورة اللي بعدها';
    } else $('camera-sub').textContent = 'تم كشف الورقة';
  } else {
    missCount++;
    if (missCount >= 3) { prevQuad = null; lastQuad = null; stableCount = 0; autoArmed = true; drawLiveQuad(null); $('camera-sub').textContent = ''; }
  }
}
function drawLiveQuad(q, stable) {
  const svg = $('live-edge-svg');
  if (!q) { svg.innerHTML = ''; return; }
  const v = $('camera-video'), stage = $('camera-stage');
  const cw = stage.clientWidth, ch = stage.clientHeight, vw = v.videoWidth, vh = v.videoHeight;
  const s = Math.max(cw / vw, ch / vh), ox = (cw - vw * s) / 2, oy = (ch - vh * s) / 2;
  const pts = q.map(p => `${(p.x * vw * s + ox).toFixed(1)},${(p.y * vh * s + oy).toFixed(1)}`).join(' ');
  svg.innerHTML = `<polygon points="${pts}" fill="${stable ? 'rgba(34,197,94,0.28)' : 'rgba(20,184,166,0.18)'}" stroke="${stable ? '#22c55e' : '#2dd4bf'}" stroke-width="3" stroke-linejoin="round"/>`;
}

async function capturePhoto() {
  const v = $('camera-video');
  if (!v.videoWidth || capturing) return;
  if (scanCtx.mode === 'id' && pending.length >= 2) return;
  capturing = true;
  try {
    const flash = $('flash-effect'); flash.classList.remove('hidden'); setTimeout(() => flash.classList.add('hidden'), 110);
    if (navigator.vibrate) navigator.vibrate(30);
    const s = Math.min(1, CAPTURE_DIM / Math.max(v.videoWidth, v.videoHeight));
    const c = mkCanvas(v.videoWidth * s, v.videoHeight * s);
    c.getContext('2d').drawImage(v, 0, 0, c.width, c.height);
    const blob = await canvasToBlob(c, 0.92);
    pending.push(newPending(blob, copyQuad(lastQuad)));
    updateCameraHint();
    if (scanCtx.mode === 'id' && pending.length >= 2) finishCapture();
    else if (scanCtx.mode === 'idphoto') finishCapture();
  } finally { capturing = false; }
}
function handleCameraGallery(event) {
  const files = [...(event.target.files || [])].filter(f => f.type.startsWith('image/') || !f.type);
  event.target.value = '';
  files.forEach(f => pending.push(newPending(f)));
  updateCameraHint();
  if ((scanCtx.mode === 'id' && pending.length >= 2) || (scanCtx.mode === 'idphoto' && pending.length)) finishCapture();
}
function finishCapture() {
  if (!pending.length) return;
  stopStream();
  startCropQueue();
}

/* ================= Import (images / PDF) ================= */
async function handleImport(event, opts = {}) {
  const files = [...(event.target.files || [])];
  event.target.value = '';
  if (!files.length) return;
  exitSelectMode(true);
  scanCtx = { mode: 'batch', targetDocId: opts.addToDoc && curDoc ? curDoc.id : null, filter: null, after: opts.after || null };
  const pdfs = files.filter(f => f.type === 'application/pdf' || /\.pdf$/i.test(f.name));
  const imgs = files.filter(f => !pdfs.includes(f) && (f.type.startsWith('image/') || /\.(jpe?g|png|webp|heic|heif|gif|bmp)$/i.test(f.name)));
  if (!pdfs.length && !imgs.length) return toast('نوع الملف غير مدعوم');
  if (pdfs.length) {
    const doc = await importPdfs(pdfs);
    if (doc) scanCtx.targetDocId = doc.id;
  }
  if (imgs.length) {
    clearPending();
    imgs.forEach(f => pending.push(newPending(f)));
    ensureOpenCV();
    startCropQueue();
  }
}
async function importPdfs(files) {
  busy('تحميل قارئ PDF...');
  try {
    await loadScript(PDFJS_URL);
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
    const pages = [];
    for (const f of files) {
      const pdf = await window.pdfjsLib.getDocument({ data: await f.arrayBuffer() }).promise;
      for (let i = 1; i <= pdf.numPages; i++) {
        $('busy-text').textContent = `استيراد صفحة ${i} من ${pdf.numPages}...`;
        const pg = await pdf.getPage(i);
        const vp1 = pg.getViewport({ scale: 1 });
        const sc = Math.min(3, 2200 / Math.max(vp1.width, vp1.height));
        const vp = pg.getViewport({ scale: sc });
        const c = mkCanvas(vp.width, vp.height); const ctx = c.getContext('2d');
        ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
        await pg.render({ canvasContext: ctx, viewport: vp }).promise;
        const blob = await canvasToBlob(c, 0.9);
        pages.push({ id: uid('pg'), orig: blob, out: blob, rot: 0, quad: FULL_QUAD(), filter: 'original', overlays: [], thumb: makeThumb(c), w: c.width, h: c.height });
        await nextFrame();
      }
    }
    let doc = scanCtx.targetDocId && docs.find(d => d.id === scanCtx.targetDocId);
    if (doc) await addPagesToDoc(doc, pages);
    else doc = await createDoc(files[0].name.replace(/\.pdf$/i, ''), pages);
    unbusy(); toast(`تم استيراد ${pages.length} صفحة`);
    await openDoc(doc.id);
    if (scanCtx.after === 'ocr') runOCR(curPages);
    return doc;
  } catch (e) {
    console.error(e); unbusy();
    toast(/password/i.test(e && e.name || '') ? 'الملف محمي بكلمة سر' : 'تعذر فتح ملف الـ PDF');
    return null;
  }
}

/* ================= Crop (4 points + perspective) ================= */
let crop = null, cropIdx = 0, cvWaitedOnce = false;

function defaultQuad(mode) {
  if (mode === 'id') return [{ x: 0.1, y: 0.28 }, { x: 0.9, y: 0.28 }, { x: 0.9, y: 0.72 }, { x: 0.1, y: 0.72 }];
  if (mode === 'idphoto') return [{ x: 0.2, y: 0.12 }, { x: 0.8, y: 0.12 }, { x: 0.8, y: 0.72 }, { x: 0.2, y: 0.72 }];
  return [{ x: 0.04, y: 0.04 }, { x: 0.96, y: 0.04 }, { x: 0.96, y: 0.96 }, { x: 0.04, y: 0.96 }];
}

async function startCropQueue() { cropIdx = 0; await cropQueueStep(); }
async function cropQueueStep() {
  const p = pending[cropIdx], m = scanCtx.mode, n = pending.length;
  const title = m === 'id' ? (cropIdx === 0 ? 'قص وش البطاقة' : 'قص ضهر البطاقة') + ` (${cropIdx + 1}/${n})`
    : m === 'idphoto' ? 'حدد الوش والكتاف' : `قص الصورة (${cropIdx + 1}/${n})`;
  await openCrop(p, {
    title, mode: m, nextLabel: cropIdx === n - 1 ? 'تم' : 'التالي',
    onDone: async () => { cropIdx++; if (cropIdx < pending.length) return cropQueueStep(); await afterCropQueue(); },
    onCancel: () => { if (cropIdx > 0) { cropIdx--; return cropQueueStep(); } clearPending(); showView(scanCtx.targetDocId && curDoc ? 'doc' : 'home'); }
  });
}

async function openCrop(page, opts) {
  busy('تجهيز الصورة...'); await nextFrame();
  try {
    const img = await loadImg(page.orig);
    crop = { page, opts, img, rot: page.rot || 0, quad: copyQuad(page.quad), src: null, drag: null, w: 1, h: 1, ox: 0, oy: 0 };
    crop.src = getSourceCanvas(img, crop.rot, 1600);
    if (!crop.quad) {
      let q = null;
      if (opts.mode !== 'idphoto') {
        if (cvState !== 'ok' && !cvWaitedOnce) {
          $('busy-text').textContent = 'تجهيز مستشعر الحواف...';
          cvWaitedOnce = true;
          await Promise.race([ensureOpenCV(), sleep(9000)]);
        }
        if (cvState === 'ok') q = safeDetect(crop.src);
      }
      crop.quad = q || page._liveQuad || defaultQuad(opts.mode);
    }
    $('crop-title').textContent = opts.title || 'قص وتحديد الحواف';
    $('crop-next').textContent = opts.nextLabel || 'التالي';
    showView('crop');
  } catch (e) {
    console.error(e); toast('تعذر فتح الصورة');
    unbusy(); if (opts.onCancel) opts.onCancel(); return;
  } finally { unbusy(); }
  requestAnimationFrame(drawCrop);
}
function cropHandles() {
  const pts = crop.quad.map(p => ({ x: crop.ox + p.x * crop.w, y: crop.oy + p.y * crop.h }));
  const hs = pts.map((p, i) => ({ x: p.x, y: p.y, type: 'c', i }));
  for (let i = 0; i < 4; i++) { const a = pts[i], b = pts[(i + 1) % 4]; hs.push({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2, type: 'e', i }); }
  return hs;
}
function drawCrop() {
  if (!crop) return;
  const cont = $('crop-container'), canvas = $('crop-canvas'), svg = $('crop-overlay');
  const cw = cont.clientWidth - 40, ch = cont.clientHeight - 40;
  const s = Math.min(cw / crop.src.width, ch / crop.src.height);
  const w = Math.max(1, Math.round(crop.src.width * s)), h = Math.max(1, Math.round(crop.src.height * s));
  const dpr = Math.min(2, window.devicePixelRatio || 1);
  if (canvas._src !== crop.src || canvas._w !== w || canvas._h !== h) {
    canvas.width = w * dpr; canvas.height = h * dpr;
    const x = canvas.getContext('2d'); x.imageSmoothingQuality = 'high';
    x.drawImage(crop.src, 0, 0, canvas.width, canvas.height);
    canvas._src = crop.src; canvas._w = w; canvas._h = h;
  }
  canvas.style.width = w + 'px'; canvas.style.height = h + 'px';
  const r = canvas.getBoundingClientRect(), cr = cont.getBoundingClientRect();
  crop.ox = r.left - cr.left; crop.oy = r.top - cr.top; crop.w = w; crop.h = h;
  const hs = cropHandles();
  const poly = hs.slice(0, 4).map(p => `${p.x},${p.y}`).join(' ');
  svg.innerHTML = `
    <defs><mask id="crop-mask"><rect x="0" y="0" width="100%" height="100%" fill="white"/><polygon points="${poly}" fill="black"/></mask></defs>
    <rect x="${crop.ox}" y="${crop.oy}" width="${w}" height="${h}" fill="rgba(2,6,23,0.55)" mask="url(#crop-mask)"/>
    <polygon points="${poly}" fill="none" stroke="#2dd4bf" stroke-width="2.5" stroke-linejoin="round"/>
    ${hs.slice(4).map(p => `<rect x="${p.x - 11}" y="${p.y - 5}" width="22" height="10" rx="5" fill="#fff" stroke="#14b8a6" stroke-width="2"/>`).join('')}
    ${hs.slice(0, 4).map(p => `<circle cx="${p.x}" cy="${p.y}" r="13" fill="rgba(20,184,166,0.35)" stroke="#fff" stroke-width="3"/>`).join('')}`;
}
function drawLoupe(pn) {
  const L = $('crop-loupe'), size = 120, dpr = Math.min(2, window.devicePixelRatio || 1);
  if (L.width !== size * dpr) { L.width = size * dpr; L.height = size * dpr; }
  const ctx = L.getContext('2d');
  const zoom = 2.2, region = size / zoom * (crop.src.width / crop.w);
  const cx = pn.x * crop.src.width, cy = pn.y * crop.src.height;
  ctx.fillStyle = '#000'; ctx.fillRect(0, 0, L.width, L.height);
  ctx.drawImage(crop.src, cx - region / 2, cy - region / 2, region, region, 0, 0, L.width, L.height);
  ctx.strokeStyle = '#2dd4bf'; ctx.lineWidth = 2 * dpr;
  ctx.beginPath(); ctx.moveTo(L.width / 2, L.height / 2 - 14 * dpr); ctx.lineTo(L.width / 2, L.height / 2 + 14 * dpr);
  ctx.moveTo(L.width / 2 - 14 * dpr, L.height / 2); ctx.lineTo(L.width / 2 + 14 * dpr, L.height / 2); ctx.stroke();
  const screenX = crop.ox + pn.x * crop.w;
  const leftSide = screenX > $('crop-container').clientWidth / 2;
  L.style.left = leftSide ? '12px' : 'auto'; L.style.right = leftSide ? 'auto' : '12px';
  L.classList.remove('hidden');
}
(function bindCropPointer() {
  const cc = $('crop-container');
  cc.addEventListener('pointerdown', e => {
    if (!crop) return;
    const cr = cc.getBoundingClientRect(); const px = e.clientX - cr.left, py = e.clientY - cr.top;
    const hs = cropHandles();
    let best = -1, bd = 46;
    hs.forEach((h, k) => { const d = Math.hypot(h.x - px, h.y - py) - (h.type === 'c' ? 6 : 0); if (d < bd) { bd = d; best = k; } });
    if (best < 0) return;
    crop.drag = { h: hs[best], sx: e.clientX, sy: e.clientY, q0: copyQuad(crop.quad) };
    try { cc.setPointerCapture(e.pointerId); } catch (err) {}
    e.preventDefault();
  });
  cc.addEventListener('pointermove', e => {
    if (!crop || !crop.drag) return;
    const dx = (e.clientX - crop.drag.sx) / crop.w, dy = (e.clientY - crop.drag.sy) / crop.h;
    const { h, q0 } = crop.drag;
    let focus;
    if (h.type === 'c') {
      crop.quad[h.i] = { x: clamp01(q0[h.i].x + dx), y: clamp01(q0[h.i].y + dy) };
      focus = crop.quad[h.i];
    } else {
      const a = h.i, b = (h.i + 1) % 4;
      crop.quad[a] = { x: clamp01(q0[a].x + dx), y: clamp01(q0[a].y + dy) };
      crop.quad[b] = { x: clamp01(q0[b].x + dx), y: clamp01(q0[b].y + dy) };
      focus = { x: (crop.quad[a].x + crop.quad[b].x) / 2, y: (crop.quad[a].y + crop.quad[b].y) / 2 };
    }
    drawCrop(); drawLoupe(focus);
  });
  const end = () => { if (crop) crop.drag = null; $('crop-loupe').classList.add('hidden'); };
  cc.addEventListener('pointerup', end); cc.addEventListener('pointercancel', end);
})();
function cropRotate(dir) {
  if (!crop) return;
  crop.rot = ((crop.rot + dir * 90) % 360 + 360) % 360;
  crop.quad = rotateQuad(crop.quad, dir);
  crop.src = getSourceCanvas(crop.img, crop.rot, 1600);
  drawCrop();
}
async function cropAuto() {
  if (!crop) return;
  if (cvState !== 'ok') {
    busy('تحميل المستشعر...');
    const ok = await Promise.race([ensureOpenCV(), sleep(20000).then(() => false)]);
    unbusy();
    if (!ok) return toast('المستشعر مش متاح — حدد الحواف يدوياً');
  }
  const q = safeDetect(crop.src);
  if (q) { crop.quad = q; drawCrop(); toast('تم كشف الحواف'); }
  else toast('مش لاقي حواف واضحة — حددها يدوياً');
}
function cropFull() { if (!crop) return; crop.quad = FULL_QUAD(); drawCrop(); }
function cropNext() {
  if (!crop) return;
  const { page, opts } = crop;
  page.rot = crop.rot; page.quad = orderQuad(crop.quad);
  delete page._warped;
  crop = null;
  opts.onDone && opts.onDone();
}
function cropCancel() {
  if (!crop) return;
  const { opts } = crop; crop = null;
  opts.onCancel && opts.onCancel();
}

/* ================= After crop: ID card / book / ID photo ================= */
async function afterCropQueue() {
  const m = scanCtx.mode;
  if (m === 'id') {
    busy('تجهيز البطاقة على ورقة A4...'); await nextFrame();
    const merged = await mergeIdCard(pending.slice(0, 2));
    clearPending(); pending = [merged]; unbusy();
  } else if (m === 'book') {
    const out = [];
    pending.forEach(p => out.push(...splitBookPage(p)));
    pending = out;
  } else if (m === 'idphoto') {
    return choosePhotoSize();
  }
  openReview();
}
async function mergeIdCard(parts) {
  const dpmm = 300 / 25.4, W = Math.round(210 * dpmm), H = Math.round(297 * dpmm);
  const cardW = Math.round(85.6 * dpmm), cardH = Math.round(54 * dpmm);
  const c = mkCanvas(W, H), ctx = c.getContext('2d');
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, W, H);
  const tops = [Math.round(40 * dpmm), Math.round(40 * dpmm) + cardH + Math.round(25 * dpmm)];
  for (let k = 0; k < parts.length; k++) {
    const p = parts[k];
    const img = await loadImg(p.orig);
    const src = getSourceCanvas(img, p.rot || 0, 2400);
    let w = warpPerspective(src, p.quad || FULL_QUAD(), 1600);
    if (w.height > w.width * 1.1) w = getSourceCanvas(w, 90);
    w = applyFilter(w, 'lighten');
    const s = Math.min(cardW / w.width, cardH / w.height);
    const dw = w.width * s, dh = w.height * s, dx = (W - dw) / 2, dy = tops[k] + (cardH - dh) / 2;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(w, dx, dy, dw, dh);
    ctx.strokeStyle = '#d1d5db'; ctx.lineWidth = 2; ctx.strokeRect(dx - 1, dy - 1, dw + 2, dh + 2);
  }
  const blob = await canvasToBlob(c, 0.92);
  const pg = newPending(blob);
  pg.quad = FULL_QUAD(); pg.kind = 'a4'; pg.maxDim = 3508; pg._fixedFilter = 'original';
  return pg;
}
function splitBookPage(p) {
  const q = orderQuad(p.quad || FULL_QUAD());
  const mid = (a, b) => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 });
  const mt = mid(q[0], q[1]), mb = mid(q[3], q[2]);
  const base = { orig: p.orig, rot: p.rot, filter: null, overlays: [] };
  // Arabic books: right page comes first
  return [
    { ...base, id: uid('pg'), quad: [mt, q[1], q[2], mb] },
    { ...base, id: uid('pg'), quad: [q[0], mt, mb, q[3]] }
  ];
}
const PHOTO_SIZES = [
  { label: '4×6 سم (بطاقة / جواز مصري)', w: 40, h: 60 },
  { label: '3×4 سم', w: 30, h: 40 },
  { label: '3.5×4.5 سم (شنغن / أوروبا)', w: 35, h: 45 },
  { label: '5×5 سم (2×2 بوصة — أمريكا)', w: 51, h: 51 }
];
function choosePhotoSize() {
  let chosen = false;
  showSheet('اختار مقاس الصورة (هتتكرر على ورقة A4)', PHOTO_SIZES.map(s => ({
    label: s.label, action: async () => {
      chosen = true;
      busy('تجهيز ورقة الصور...'); await nextFrame();
      try { const sheet = await makePhotoSheet(pending[0], s); clearPending(); pending = [sheet]; }
      finally { unbusy(); }
      openReview();
    }
  })));
  modalHooks['modal-sheet'] = () => { if (!chosen) { clearPending(); showView(scanCtx.targetDocId && curDoc ? 'doc' : 'home'); } };
}
async function makePhotoSheet(p, size) {
  const dpmm = 300 / 25.4, W = Math.round(210 * dpmm), H = Math.round(297 * dpmm);
  const img = await loadImg(p.orig);
  const warped = warpPerspective(getSourceCanvas(img, p.rot || 0, 2400), p.quad || FULL_QUAD(), 1600);
  const pw = Math.round(size.w * dpmm), ph = Math.round(size.h * dpmm), ar = pw / ph;
  let cw = warped.width, ch = warped.height;
  if (cw / ch > ar) cw = ch * ar; else ch = cw / ar;
  const sx = (warped.width - cw) / 2, sy = (warped.height - ch) / 2;
  const c = mkCanvas(W, H), ctx = c.getContext('2d');
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, W, H);
  const gap = Math.round(3 * dpmm), margin = Math.round(8 * dpmm);
  const cols = Math.max(1, Math.floor((W - 2 * margin + gap) / (pw + gap)));
  const rows = Math.max(1, Math.floor((H - 2 * margin + gap) / (ph + gap)));
  const ox = (W - (cols * pw + (cols - 1) * gap)) / 2, oy = margin;
  ctx.imageSmoothingQuality = 'high';
  for (let r = 0; r < rows; r++) for (let k = 0; k < cols; k++) {
    const x = ox + k * (pw + gap), y = oy + r * (ph + gap);
    ctx.drawImage(warped, sx, sy, cw, ch, x, y, pw, ph);
    ctx.strokeStyle = '#cbd5e1'; ctx.lineWidth = 2; ctx.strokeRect(x - 1, y - 1, pw + 2, ph + 2);
  }
  const blob = await canvasToBlob(c, 0.93);
  const pg = newPending(blob);
  pg.quad = FULL_QUAD(); pg.kind = 'a4'; pg.maxDim = 3508; pg._fixedFilter = 'original';
  return pg;
}

/* ================= Review (filters before saving) ================= */
let reviewFilter = 'magic', reviewToken = 0;
function openReview() {
  const fixed = pending.length && pending.every(p => p._fixedFilter);
  reviewFilter = fixed ? 'original' : (scanCtx.filter || prefs.get('filter', 'magic'));
  $('btn-save-batch').textContent = scanCtx.targetDocId ? 'إضافة للمستند' : 'حفظ';
  showView('batch');
  buildReviewFilters();
  renderReview();
}
function cancelBatch() {
  if (pending.length && !confirm('إلغاء الصور اللي اتصورت؟')) return;
  clearPending();
  showView(scanCtx.targetDocId && curDoc ? 'doc' : 'home');
}
async function ensureWarpPreview(p) {
  if (p._warped) return p._warped;
  const img = await loadImg(p.orig);
  p._warped = warpPerspective(getSourceCanvas(img, p.rot || 0, 1400), p.quad || FULL_QUAD(), PREVIEW_DIM);
  return p._warped;
}
async function buildReviewFilters() {
  const wrap = $('batch-filter-buttons');
  wrap.innerHTML = FILTERS.map(f => `
    <button onclick="setReviewFilter('${f.id}')" class="shrink-0 flex flex-col items-center gap-1 w-[68px]">
      <div class="w-[60px] h-[76px] rounded-lg overflow-hidden border-2 ${reviewFilter === f.id ? 'border-teal-500' : 'border-transparent'} bg-slate-100">
        <img data-fthumb="${f.id}" class="w-full h-full object-cover" alt="" />
      </div>
      <span class="text-[10px] font-bold ${reviewFilter === f.id ? 'text-teal-600' : 'text-slate-600'}">${f.name}</span>
    </button>`).join('');
  if (!pending.length) return;
  const base = scaleCanvas(await ensureWarpPreview(pending[0]), 180);
  for (const f of FILTERS) {
    const im = wrap.querySelector(`[data-fthumb="${f.id}"]`);
    if (im) im.src = applyFilter(cloneCanvas(base), f.id).toDataURL('image/jpeg', 0.7);
  }
}
function setReviewFilter(id) { reviewFilter = id; buildReviewFilters(); renderReview(); }
async function renderReview() {
  const token = ++reviewToken, grid = $('batch-grid');
  $('batch-title').textContent = `مراجعة (${pending.length})`;
  grid.innerHTML = pending.map((p, i) => `
    <div data-i="${i}" class="bg-white rounded-xl border border-slate-200 overflow-hidden shadow-sm">
      <div class="h-48 bg-slate-50 flex items-center justify-center"><img class="max-w-full max-h-full object-contain" alt="" /><div class="spinner !w-6 !h-6 !border-2 !border-slate-200 !border-t-teal-500"></div></div>
      <div class="p-1.5 grid grid-cols-3 gap-1 text-[11px] font-bold text-slate-600">
        <button onclick="reviewRecrop(${i})" class="py-1.5 rounded-lg bg-slate-50">قص</button>
        <button onclick="reviewRotate(${i})" class="py-1.5 rounded-lg bg-slate-50">تدوير</button>
        <button onclick="reviewDelete(${i})" class="py-1.5 rounded-lg bg-rose-50 text-rose-500">حذف</button>
      </div>
      <div class="text-center text-[10px] text-slate-400 font-bold pb-1">صفحة ${i + 1}</div>
    </div>`).join('');
  for (let i = 0; i < pending.length; i++) {
    const p = pending[i];
    const w = await ensureWarpPreview(p);
    if (token !== reviewToken) return;
    const c = applyFilter(cloneCanvas(w), p._fixedFilter || reviewFilter);
    const tile = grid.querySelector(`[data-i="${i}"]`);
    if (tile) { tile.querySelector('img').src = c.toDataURL('image/jpeg', 0.82); const sp = tile.querySelector('.spinner'); if (sp) sp.remove(); }
    await nextFrame();
  }
}
function reviewRecrop(i) {
  const p = pending[i];
  openCrop(p, {
    title: 'تعديل القص', mode: scanCtx.mode, nextLabel: 'تم',
    onDone: () => { showView('batch'); renderReview(); buildReviewFilters(); },
    onCancel: () => showView('batch')
  });
}
function reviewRotate(i) {
  const p = pending[i];
  p.rot = ((p.rot || 0) + 90) % 360; p.quad = rotateQuad(p.quad || FULL_QUAD(), 1);
  delete p._warped; renderReview();
}
function reviewDelete(i) {
  const p = pending.splice(i, 1)[0]; if (p && p._thumbUrl) URL.revokeObjectURL(p._thumbUrl);
  if (!pending.length) { showView(scanCtx.targetDocId && curDoc ? 'doc' : 'home'); return; }
  renderReview();
}
async function saveReview() {
  if (!pending.length) return;
  const m = scanCtx.mode;
  if (!scanCtx.filter && !pending.every(p => p._fixedFilter)) prefs.set('filter', reviewFilter);
  const pages = [];
  try {
    for (let i = 0; i < pending.length; i++) {
      busy(`حفظ الصفحة ${i + 1} من ${pending.length}...`); await nextFrame();
      const p = pending[i];
      p.filter = p._fixedFilter || reviewFilter;
      await finalizePage(p);
      pages.push(cleanPage(p));
    }
    let doc = scanCtx.targetDocId && docs.find(d => d.id === scanCtx.targetDocId);
    if (doc) await addPagesToDoc(doc, pages);
    else {
      const prefix = { id: 'بطاقة', idphoto: 'صور شخصية', book: 'كتاب' }[m] || 'Gadscanner';
      doc = await createDoc(`${prefix} ${titleStamp()}`, pages, { folder: m === 'id' ? 'البطاقات' : '' });
    }
    clearPending();
    unbusy();
    toast(scanCtx.targetDocId ? `تمت إضافة ${pages.length} صفحة` : `تم حفظ المستند (${pages.length} صفحة)`);
    await openDoc(doc.id);
    if (scanCtx.after === 'ocr') runOCR(curPages);
  } catch (e) {
    console.error(e); unbusy();
    toast(e && e.name === 'QuotaExceededError' ? 'مساحة الجهاز ممتلئة' : 'حصل خطأ أثناء الحفظ');
  }
}

/* ================= Document view ================= */
function pageOutUrl(p) {
  let u = pageUrlMap.get(p.id);
  if (!u) { u = URL.createObjectURL(p.out || p.orig); pageUrlMap.set(p.id, u); }
  return u;
}
function invalidatePageUrl(p) { const u = pageUrlMap.get(p.id); if (u) { URL.revokeObjectURL(u); pageUrlMap.delete(p.id); } }
function revokeAllPageUrls() { pageUrlMap.forEach(u => URL.revokeObjectURL(u)); pageUrlMap.clear(); }

async function openDoc(id) {
  const doc = docs.find(d => d.id === id);
  if (!doc) { showView('home'); return; }
  if (curDoc && curDoc.id !== id) revokeAllPageUrls();
  curDoc = doc;
  curPages = await getDocPages(doc);
  if (curPages.length !== doc.pageIds.length) { doc.pageIds = curPages.map(p => p.id); await saveDoc(doc); }
  selectMode = false; selectedIdx.clear();
  $('doc-title-input').value = doc.title;
  updateSelectUI(); renderDocPages(); showView('doc');
}
function closeDocument() {
  exitSelectMode(true); revokeAllPageUrls();
  curDoc = null; curPages = [];
  showView('home');
}
async function renameCurrentDoc(title) {
  if (curDoc && title.trim()) { curDoc.title = title.trim(); await saveDoc(curDoc); }
}
async function syncDocMeta() {
  if (!curDoc) return;
  curDoc.pageIds = curPages.map(p => p.id);
  curDoc.thumb = curPages[0] ? curPages[0].thumb : '';
  await saveDoc(curDoc);
}
function docMoreMenu() {
  if (!curDoc) return;
  const id = curDoc.id;
  showSheet(curDoc.title, [
    { label: 'إعادة تسمية', action: () => { $('doc-title-input').focus(); $('doc-title-input').select(); } },
    { label: 'نقل لفولدر', action: () => chooseFolder([id]) },
    { label: 'مشاركة كصور JPG', action: () => shareJPGs(curPages, curDoc.title) },
    { label: 'نسخة مكررة', action: () => duplicateDoc(id) },
    { label: 'حذف المستند', danger: true, action: async () => { if (!confirm('حذف هذا المستند نهائياً؟')) return; await deleteDocById(id); closeDocument(); toast('تم الحذف'); } }
  ]);
}

function updateSelectUI() {
  $('doc-normal-header').classList.toggle('hidden', selectMode);
  $('doc-select-header').classList.toggle('hidden', !selectMode);
  $('doc-bottom').classList.toggle('hidden', selectMode);
  $('doc-select-bar').classList.toggle('hidden', !selectMode);
  if (selectMode) {
    $('select-count').textContent = `تم تحديد ${selectedIdx.size}`;
    $('btn-select-all').textContent = selectedIdx.size === curPages.length ? 'إلغاء الكل' : 'الكل';
  }
}
function enterSelectMode() { selectMode = true; updateSelectUI(); renderDocPages(); }
function exitSelectMode(silent) { selectMode = false; selectedIdx.clear(); if (!silent || currentView === 'doc') { updateSelectUI(); if (curDoc) renderDocPages(); } }
function togglePageSelection(i) {
  if (selectedIdx.has(i)) selectedIdx.delete(i); else selectedIdx.add(i);
  updateSelectUI(); renderDocPages();
}
function toggleSelectAllPages() {
  if (selectedIdx.size === curPages.length) selectedIdx.clear();
  else selectedIdx = new Set(curPages.map((_, i) => i));
  updateSelectUI(); renderDocPages();
}
const selectedPages = () => curPages.filter((_, i) => selectedIdx.has(i));
async function deletePagesByIndex(idxs) {
  const set = new Set(idxs);
  const removed = curPages.filter((_, i) => set.has(i));
  for (const p of removed) { await DB.del('pages', p.id); invalidatePageUrl(p); }
  curPages = curPages.filter((_, i) => !set.has(i));
  if (!curPages.length) { await deleteDocById(curDoc.id); closeDocument(); toast('اتمسح المستند لأنه بقى فاضي'); return false; }
  await syncDocMeta();
  return true;
}
async function deleteSelectedPages() {
  if (!selectedIdx.size) return toast('حدد صفحات الأول');
  if (!confirm(`حذف ${selectedIdx.size} صفحة؟`)) return;
  const ok = await deletePagesByIndex([...selectedIdx]);
  if (ok) { exitSelectMode(); toast('تم الحذف'); }
}
function exportSelectedPDF() { if (!selectedIdx.size) return toast('حدد صفحات الأول'); openExport(selectedPages(), curDoc.title + ' (محدد)'); }
function shareSelectedJPG() { if (!selectedIdx.size) return toast('حدد صفحات الأول'); shareJPGs(selectedPages(), curDoc.title); }
async function extractSelected() {
  if (!selectedIdx.size) return toast('حدد صفحات الأول');
  const pages = selectedPages().map(copyPage);
  const doc = await createDoc(curDoc.title + ' - مستخرج', pages, { folder: curDoc.folder || '' });
  exitSelectMode(); toast(`تم إنشاء مستند جديد فيه ${pages.length} صفحة`);
  await openDoc(doc.id);
}
async function copySelectedTo() {
  if (!selectedIdx.size) return toast('حدد صفحات الأول');
  const pages = selectedPages();
  const ids = await pickDocs({ title: 'نسخ الصفحات إلى مستند', exclude: [curDoc.id] });
  if (!ids) return;
  const target = docs.find(d => d.id === ids[0]);
  await addPagesToDoc(target, pages.map(copyPage));
  exitSelectMode(); toast(`تم نسخ ${pages.length} صفحة إلى "${target.title}"`);
}
async function movePage(i, dir) {
  const j = i + dir; if (j < 0 || j >= curPages.length) return;
  [curPages[i], curPages[j]] = [curPages[j], curPages[i]];
  await syncDocMeta(); renderDocPages();
}
function renderDocPages() {
  if (!curDoc) return;
  const wrap = $('doc-pages'); wrap.innerHTML = '';
  curPages.forEach((p, i) => {
    const sel = selectedIdx.has(i);
    const card = document.createElement('div');
    card.className = `relative bg-white rounded-xl overflow-hidden shadow-sm border-2 transition cursor-pointer ${sel ? 'border-teal-500 ring-2 ring-teal-500/30' : 'border-transparent'}`;
    card.innerHTML = `
      ${selectMode ? `<div class="absolute top-2 right-2 z-10 w-6 h-6 rounded-full flex items-center justify-center border-2 text-xs ${sel ? 'bg-teal-600 border-teal-300 text-white' : 'bg-white/90 border-slate-400'}">${sel ? '✓' : ''}</div>` : ''}
      <div class="h-48 bg-slate-50 flex items-center justify-center"><img src="${p.thumb || ''}" class="max-w-full max-h-full object-contain pointer-events-none" alt="" /></div>
      <div class="px-2 py-1.5 flex items-center justify-between text-[11px] font-bold text-slate-600 border-t border-slate-100">
        <span class="bg-slate-100 rounded px-1.5">${i + 1}</span>
        ${selectMode ? '' : `<div class="flex items-center gap-1">
          ${i > 0 ? `<button data-mv="-1" class="w-7 h-6 rounded bg-slate-100 text-slate-500">→</button>` : ''}
          ${i < curPages.length - 1 ? `<button data-mv="1" class="w-7 h-6 rounded bg-slate-100 text-slate-500">←</button>` : ''}
        </div>`}
      </div>`;
    let lp = null, fired = false, sx = 0, sy = 0;
    card.addEventListener('pointerdown', e => {
      if (e.target.closest('button')) return;
      fired = false; sx = e.clientX; sy = e.clientY;
      lp = setTimeout(() => { fired = true; if (navigator.vibrate) navigator.vibrate(35); if (!selectMode) selectMode = true; selectedIdx.add(i); updateSelectUI(); renderDocPages(); }, 450);
    });
    card.addEventListener('pointermove', e => { if (lp && Math.hypot(e.clientX - sx, e.clientY - sy) > 10) { clearTimeout(lp); lp = null; } });
    ['pointerup', 'pointercancel', 'pointerleave'].forEach(ev => card.addEventListener(ev, () => { clearTimeout(lp); lp = null; }));
    card.addEventListener('contextmenu', e => e.preventDefault());
    card.addEventListener('click', e => {
      const mv = e.target.closest('[data-mv]');
      if (mv) { movePage(i, +mv.dataset.mv); return; }
      if (fired) { fired = false; return; }
      if (selectMode) togglePageSelection(i); else openPageEditor(i);
    });
    wrap.appendChild(card);
  });
}

/* Tools that act on a document */
async function docTool(tool) {
  if (!docs.length) return toast('لا توجد مستندات بعد — صوّر مستند الأول');
  const ids = await pickDocs({ title: `${TOOLS[tool] ? TOOLS[tool].label : ''} — اختار مستند` });
  if (!ids) return;
  await openDoc(ids[0]);
  await runDocAction(tool);
}
async function runDocAction(tool) {
  if (!curDoc || !curPages.length) return;
  switch (tool) {
    case 'sign': openPageEditor(curPages.length - 1); return peStartSign();
    case 'watermark': return openWatermark();
    case 'erase': openPageEditor(0); return peStartErase();
    case 'clearmarks': return clearAllMarks();
    case 'timestamp': return addTimestamp();
    case 'word': return exportWord(curPages, curDoc.title, curDoc);
    case 'ppt': return exportPpt(curPages, curDoc.title);
    case 'jpg': return shareJPGs(curPages, curDoc.title);
    case 'long': return exportLongImage(curPages, curDoc.title);
    case 'extract': enterSelectMode(); return toast('حدد الصفحات واضغط "استخراج"');
    case 'select': return enterSelectMode();
    case 'reorder': return toast('استخدم الأسهم تحت كل صفحة لتغيير الترتيب');
    case 'lock': return openExport(curPages, curDoc.title, { lock: true });
    case 'compress': return openExport(curPages, curDoc.title, { quality: 'low' });
    case 'print': return printPages(curPages);
    case 'ocr': return runOCR(curPages);
  }
}
async function rerenderAll(mutator, label) {
  for (let i = 0; i < curPages.length; i++) {
    busy(`${label} ${i + 1}/${curPages.length}...`); await nextFrame();
    const p = curPages[i];
    mutator(p);
    await finalizePage(p); await persistPage(p); invalidatePageUrl(p);
  }
  await syncDocMeta(); unbusy(); renderDocPages();
}
async function clearAllMarks() {
  if (!curPages.some(p => p.overlays && p.overlays.length)) return toast('مفيش توقيع أو علامات على المستند ده');
  if (!confirm('إزالة كل التوقيعات والعلامات المائية والممحاة من كل الصفحات؟')) return;
  await rerenderAll(p => { p.overlays = []; }, 'جاري الإزالة');
  toast('تمت الإزالة');
}
async function addTimestamp() {
  const text = fmtDateTime(Date.now());
  await rerenderAll(p => { p.overlays = (p.overlays || []).filter(o => o.type !== 'stamp'); p.overlays.push({ type: 'stamp', text }); }, 'إضافة ختم الوقت');
  toast('تمت إضافة الوقت والتاريخ');
}

/* ================= Page editor ================= */
let peIdx = 0, placing = null, erasing = null;
function openPageEditor(i) { peIdx = Math.max(0, Math.min(i, curPages.length - 1)); showView('page'); renderPageEditor(); }
function closePageEditor() { cancelPlacement(); cancelErase(); showView('doc'); renderDocPages(); }
function renderPageEditor() {
  const p = curPages[peIdx]; if (!p) return closePageEditor();
  $('pe-title').textContent = `صفحة ${peIdx + 1} من ${curPages.length}`;
  const img = $('pe-img');
  img.onload = fitPageImage;
  img.src = pageOutUrl(p);
  $('pe-prev').disabled = peIdx === 0;
  $('pe-next').disabled = peIdx >= curPages.length - 1;
  const cur = p.filter || 'original';
  $('pe-filters').innerHTML = FILTERS.map(f => `<button onclick="peSetFilter('${f.id}')" class="shrink-0 px-3 py-1.5 rounded-full text-[11px] font-bold ${cur === f.id ? 'bg-teal-600 text-white' : 'bg-white/10 text-slate-300'}">${f.name}</button>`).join('');
  const hasMarks = p.overlays && p.overlays.length;
  const acts = [['crop', 'قص', 'peRecrop()'], ['rotL', 'يسار', 'peRotate(-1)'], ['rotR', 'يمين', 'peRotate(1)'], ['sign', 'توقيع', 'peStartSign()'], ['eraser', 'ممحاة', 'peStartErase()'], ['text', 'نص', 'peOCR()'],
    hasMarks ? ['xmark', 'إزالة', 'peClearMarks()'] : ['trash', 'حذف', 'peDelete()']];
  $('pe-actions').innerHTML = acts.map(([ic, l, fn]) => `<button onclick="${fn}" class="flex flex-col items-center gap-1 py-1 rounded-lg active:bg-white/10">${icon(ic, 'w-5 h-5')}<span>${l}</span></button>`).join('');
}
function fitPageImage() {
  const img = $('pe-img'), st = $('pe-stage'), wrap = $('pe-wrap');
  if (!img.naturalWidth) return;
  const s = Math.min((st.clientWidth - 70) / img.naturalWidth, (st.clientHeight - 24) / img.naturalHeight);
  wrap.style.width = Math.round(img.naturalWidth * s) + 'px';
  wrap.style.height = Math.round(img.naturalHeight * s) + 'px';
}
window.addEventListener('resize', () => { if (currentView === 'page') fitPageImage(); if (crop) drawCrop(); });
function peGo(d) { if (placing || erasing) return; const j = peIdx + d; if (j < 0 || j >= curPages.length) return; peIdx = j; renderPageEditor(); }
(function bindSwipe() {
  let sx = null, sy = 0;
  const st = $('pe-stage');
  st.addEventListener('touchstart', e => { if (placing || erasing) return; sx = e.touches[0].clientX; sy = e.touches[0].clientY; }, { passive: true });
  st.addEventListener('touchend', e => {
    if (sx === null) return;
    const dx = e.changedTouches[0].clientX - sx, dy = e.changedTouches[0].clientY - sy; sx = null;
    if (Math.abs(dx) > 60 && Math.abs(dx) > Math.abs(dy) * 1.5) peGo(dx > 0 ? 1 : -1);
  });
})();
async function reRenderPage(p, msg) {
  busy(msg || 'جاري التطبيق...'); await nextFrame();
  try { await finalizePage(p); await persistPage(p); invalidatePageUrl(p); await syncDocMeta(); }
  catch (e) { console.error(e); toast('حصل خطأ'); }
  finally { unbusy(); }
}
async function peSetFilter(f) {
  const p = curPages[peIdx]; if ((p.filter || 'original') === f) return;
  p.filter = f; await reRenderPage(p, 'تطبيق الفلتر...'); renderPageEditor();
}
async function peRotate(dir) {
  const p = curPages[peIdx];
  p.rot = (((p.rot || 0) + dir * 90) % 360 + 360) % 360;
  p.quad = rotateQuad(p.quad || FULL_QUAD(), dir);
  await reRenderPage(p, 'تدوير...'); renderPageEditor();
}
function peRecrop() {
  const p = curPages[peIdx];
  openCrop(p, {
    title: 'تعديل القص', mode: 'batch', nextLabel: 'تم',
    onDone: async () => { showView('page'); await reRenderPage(p); renderPageEditor(); },
    onCancel: () => { showView('page'); renderPageEditor(); }
  });
}
async function peDelete() {
  if (!confirm('حذف الصفحة دي؟')) return;
  const ok = await deletePagesByIndex([peIdx]);
  if (!ok) return;
  peIdx = Math.min(peIdx, curPages.length - 1);
  renderPageEditor();
}
async function peClearMarks() {
  const p = curPages[peIdx];
  if (!confirm('إزالة التوقيع والعلامات من الصفحة دي؟')) return;
  p.overlays = []; await reRenderPage(p); renderPageEditor();
}
function peShare() { const p = curPages[peIdx]; if (p) shareJPGs([p], `${curDoc.title}_${peIdx + 1}`); }
function peOCR() { const p = curPages[peIdx]; if (p) runOCR([p]); }

/* --- Signature placement --- */
function peStartSign() { openSignModal(src => startPlacement(src)); }
function startPlacement(src) {
  if (currentView !== 'page') return;
  placing = { src, x: 0.55, y: 0.72, w: 0.36, ar: 0.4 };
  const layer = $('pe-layer');
  layer.innerHTML = `<div id="pl-box" class="absolute border-2 border-dashed border-teal-500 bg-teal-500/5" style="touch-action:none">
      <img id="pl-img" src="${src}" class="w-full h-auto block pointer-events-none" alt="" />
      <div id="pl-resize" class="absolute -bottom-4 -right-4 w-8 h-8 rounded-full bg-teal-500 border-[3px] border-white shadow" style="touch-action:none"></div>
    </div>`;
  const im = $('pl-img');
  im.onload = () => { placing.ar = im.naturalHeight / im.naturalWidth; clampPlacing(); layoutPlacing(); };
  $('pe-main-bars').classList.add('hidden'); $('pe-place-bar').classList.remove('hidden');
  layoutPlacing();
  const box = $('pl-box'), rz = $('pl-resize'), wrap = $('pe-wrap');
  box.addEventListener('pointerdown', e => {
    if (e.target === rz) return;
    e.preventDefault(); box.setPointerCapture(e.pointerId);
    const r = wrap.getBoundingClientRect(), s = { x: e.clientX, y: e.clientY, px: placing.x, py: placing.y };
    box.onpointermove = ev => { placing.x = s.px + (ev.clientX - s.x) / r.width; placing.y = s.py + (ev.clientY - s.y) / r.height; clampPlacing(); layoutPlacing(); };
    box.onpointerup = box.onpointercancel = () => { box.onpointermove = null; };
  });
  rz.addEventListener('pointerdown', e => {
    e.preventDefault(); e.stopPropagation(); rz.setPointerCapture(e.pointerId);
    const r = wrap.getBoundingClientRect(), s = { x: e.clientX, w: placing.w };
    rz.onpointermove = ev => { placing.w = Math.max(0.08, Math.min(0.95, s.w + (ev.clientX - s.x) / r.width)); clampPlacing(); layoutPlacing(); };
    rz.onpointerup = rz.onpointercancel = () => { rz.onpointermove = null; };
  });
}
function clampPlacing() {
  const wrap = $('pe-wrap');
  const hN = placing.w * placing.ar * wrap.clientWidth / Math.max(1, wrap.clientHeight);
  placing.x = Math.max(0, Math.min(1 - placing.w, placing.x));
  placing.y = Math.max(0, Math.min(1 - hN, placing.y));
}
function layoutPlacing() {
  const b = $('pl-box'); if (!b || !placing) return;
  b.style.left = placing.x * 100 + '%'; b.style.top = placing.y * 100 + '%'; b.style.width = placing.w * 100 + '%';
}
function cancelPlacement() {
  if (!placing) return;
  placing = null; $('pe-layer').innerHTML = '';
  $('pe-main-bars').classList.remove('hidden'); $('pe-place-bar').classList.add('hidden');
}
async function confirmPlacement() {
  if (!placing) return;
  const p = curPages[peIdx];
  p.overlays = p.overlays || [];
  p.overlays.push({ type: 'img', src: placing.src, x: placing.x, y: placing.y, w: placing.w });
  cancelPlacement();
  await reRenderPage(p, 'إضافة التوقيع...'); renderPageEditor(); toast('تمت إضافة التوقيع');
}

/* --- Eraser --- */
function peStartErase() {
  if (currentView !== 'page') return;
  erasing = { strokes: [], cur: null };
  const layer = $('pe-layer');
  layer.innerHTML = `<canvas id="er-canvas" class="absolute inset-0 w-full h-full" style="touch-action:none;cursor:crosshair"></canvas>`;
  $('pe-main-bars').classList.add('hidden'); $('pe-erase-bar').classList.remove('hidden');
  const c = $('er-canvas'), wrap = $('pe-wrap');
  const dpr = Math.min(2, window.devicePixelRatio || 1);
  c.width = wrap.clientWidth * dpr; c.height = wrap.clientHeight * dpr;
  const pos = e => { const r = c.getBoundingClientRect(); return { x: clamp01((e.clientX - r.left) / r.width), y: clamp01((e.clientY - r.top) / r.height) }; };
  c.addEventListener('pointerdown', e => {
    e.preventDefault(); c.setPointerCapture(e.pointerId);
    erasing.cur = { w: (+$('er-size').value) / wrap.clientWidth, pts: [pos(e)] };
    erasing.strokes.push(erasing.cur); drawErase();
  });
  c.addEventListener('pointermove', e => { if (!erasing || !erasing.cur) return; erasing.cur.pts.push(pos(e)); drawErase(); });
  const end = () => { if (erasing) erasing.cur = null; };
  c.addEventListener('pointerup', end); c.addEventListener('pointercancel', end);
  toast('امسح بصباعك على الجزء اللي عايز تشيله');
}
function drawErase() {
  const c = $('er-canvas'); if (!c || !erasing) return;
  const ctx = c.getContext('2d'); ctx.clearRect(0, 0, c.width, c.height);
  const tmp = mkCanvas(c.width, c.height);
  drawOverlays(tmp, [{ type: 'paint', color: '#ffffff', strokes: erasing.strokes }]).then(() => {
    ctx.clearRect(0, 0, c.width, c.height);
    ctx.drawImage(tmp, 0, 0);
    ctx.globalCompositeOperation = 'source-atop'; ctx.fillStyle = 'rgba(20,184,166,0.15)'; ctx.fillRect(0, 0, c.width, c.height);
    ctx.globalCompositeOperation = 'source-over';
  });
}
function undoErase() { if (erasing) { erasing.strokes.pop(); drawErase(); } }
function cancelErase() {
  if (!erasing) return;
  erasing = null; $('pe-layer').innerHTML = '';
  $('pe-main-bars').classList.remove('hidden'); $('pe-erase-bar').classList.add('hidden');
}
async function confirmErase() {
  if (!erasing) return;
  const strokes = erasing.strokes;
  cancelErase();
  if (!strokes.length) return;
  const p = curPages[peIdx];
  p.overlays = p.overlays || [];
  p.overlays.push({ type: 'paint', color: '#ffffff', strokes });
  await reRenderPage(p, 'جاري المسح...'); renderPageEditor();
}

/* ================= Signature modal ================= */
let signCb = null, sigColor = '#0f172a', signHasInk = false, signDrawing = false, lastPt = null;
function openSignModal(cb) {
  signCb = cb;
  renderSavedSigs();
  openModal('modal-sign');
  requestAnimationFrame(setupSignCanvas);
}
function setupSignCanvas() {
  const c = $('sign-canvas'), r = c.getBoundingClientRect(), dpr = Math.min(3, window.devicePixelRatio || 1);
  c.width = Math.round(r.width * dpr); c.height = Math.round(r.height * dpr);
  const x = c.getContext('2d'); x.setTransform(dpr, 0, 0, dpr, 0, 0);
  signHasInk = false;
}
function setSigColor(col) {
  sigColor = col;
  document.querySelectorAll('.sig-color').forEach(b => { const on = b.dataset.c === col; b.classList.toggle('ring-2', on); b.classList.toggle('ring-offset-2', on); b.classList.toggle('ring-teal-500', on); });
}
function clearSignCanvas() { const c = $('sign-canvas'); c.getContext('2d').clearRect(0, 0, c.width, c.height); signHasInk = false; }
(function bindSignCanvas() {
  const c = $('sign-canvas');
  const pt = e => { const r = c.getBoundingClientRect(); return { x: e.clientX - r.left, y: e.clientY - r.top }; };
  c.addEventListener('pointerdown', e => { e.preventDefault(); c.setPointerCapture(e.pointerId); signDrawing = true; lastPt = pt(e); });
  c.addEventListener('pointermove', e => {
    if (!signDrawing) return;
    const p = pt(e), x = c.getContext('2d');
    x.strokeStyle = sigColor; x.lineWidth = 3.2; x.lineCap = 'round'; x.lineJoin = 'round';
    x.beginPath(); x.moveTo(lastPt.x, lastPt.y);
    const mx = (lastPt.x + p.x) / 2, my = (lastPt.y + p.y) / 2;
    x.quadraticCurveTo(lastPt.x, lastPt.y, mx, my); x.lineTo(p.x, p.y); x.stroke();
    lastPt = p; signHasInk = true;
  });
  const end = () => { signDrawing = false; };
  c.addEventListener('pointerup', end); c.addEventListener('pointercancel', end);
})();
function trimCanvas(c) {
  const ctx = c.getContext('2d'), d = ctx.getImageData(0, 0, c.width, c.height).data;
  let x0 = c.width, y0 = c.height, x1 = -1, y1 = -1;
  for (let y = 0; y < c.height; y++) for (let x = 0; x < c.width; x++) if (d[(y * c.width + x) * 4 + 3] > 10) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
  if (x1 < 0) return null;
  const pad = 8; x0 = Math.max(0, x0 - pad); y0 = Math.max(0, y0 - pad); x1 = Math.min(c.width - 1, x1 + pad); y1 = Math.min(c.height - 1, y1 + pad);
  const o = mkCanvas(x1 - x0 + 1, y1 - y0 + 1); o.getContext('2d').drawImage(c, x0, y0, o.width, o.height, 0, 0, o.width, o.height);
  return o.toDataURL('image/png');
}
function getSavedSigs() { try { return JSON.parse(prefs.get('sigs', '[]')); } catch (e) { return []; } }
function renderSavedSigs() {
  const sigs = getSavedSigs(), box = $('saved-sigs');
  box.innerHTML = sigs.length ? sigs.map((s, i) => `
    <div class="relative shrink-0">
      <button onclick="useSavedSig(${i})" class="h-14 w-24 rounded-xl border border-slate-200 bg-white p-1 flex items-center justify-center"><img src="${s}" class="max-h-full max-w-full" alt="" /></button>
      <button onclick="deleteSavedSig(${i})" class="absolute -top-1.5 -left-1.5 w-5 h-5 rounded-full bg-rose-500 text-white text-[10px] font-bold">×</button>
    </div>`).join('') : '';
  box.classList.toggle('hidden', !sigs.length);
}
function useSavedSig(i) { const s = getSavedSigs()[i]; if (!s) return; closeModalSilently('modal-sign'); signCb && signCb(s); }
function deleteSavedSig(i) { const s = getSavedSigs(); s.splice(i, 1); prefs.set('sigs', JSON.stringify(s)); renderSavedSigs(); }
function useDrawnSignature() {
  if (!signHasInk) return toast('ارسم توقيعك الأول');
  const url = trimCanvas($('sign-canvas'));
  if (!url) return toast('ارسم توقيعك الأول');
  const sigs = getSavedSigs(); sigs.unshift(url); prefs.set('sigs', JSON.stringify(sigs.slice(0, 6)));
  closeModalSilently('modal-sign');
  signCb && signCb(url);
}

/* ================= Watermark ================= */
function openWatermark() { if (!curDoc) return; openModal('modal-watermark'); }
async function applyWatermark() {
  const text = $('wm-text').value.trim(); if (!text) return toast('اكتب نص العلامة');
  closeModalSilently('modal-watermark');
  const o = { type: 'text', wm: true, text, color: $('wm-color').value, opacity: +$('wm-opacity').value, size: +$('wm-size').value, tile: $('wm-tile').value === '1' };
  await rerenderAll(p => { p.overlays = (p.overlays || []).filter(x => !x.wm); p.overlays.push(o); }, 'إضافة العلامة المائية');
  toast('تمت إضافة العلامة المائية');
}
async function removeWatermark() {
  closeModalSilently('modal-watermark');
  if (!curPages.some(p => (p.overlays || []).some(x => x.wm))) return toast('مفيش علامة مائية');
  await rerenderAll(p => { p.overlays = (p.overlays || []).filter(x => !x.wm); }, 'إزالة العلامة المائية');
  toast('تمت إزالة العلامة المائية');
}

/* ================= Export: PDF / JPG / Word / PPT / Long image ================= */
let exportPages = null;
function exportPrefs() {
  return { size: prefs.get('exSize', 'a4'), margin: prefs.get('exMargin', 'none'), quality: prefs.get('exQuality', 'high'), password: '' };
}
function openExport(pages, title, preset = {}) {
  if (!pages || !pages.length) return toast('مفيش صفحات');
  exportPages = pages;
  const pr = exportPrefs();
  $('ex-name').value = title || 'Gadscanner';
  $('ex-size').value = pr.size; $('ex-margin').value = pr.margin;
  $('ex-quality').value = preset.quality || pr.quality;
  $('ex-pass').value = '';
  $('ex-count').textContent = `(${pages.length} صفحة)`;
  openModal('modal-export');
  if (preset.lock) setTimeout(() => $('ex-pass').focus(), 150);
}
async function doExport(mode) {
  const opts = { size: $('ex-size').value, margin: $('ex-margin').value, quality: $('ex-quality').value, password: $('ex-pass').value };
  prefs.set('exSize', opts.size); prefs.set('exMargin', opts.margin); if (opts.quality !== 'low') prefs.set('exQuality', opts.quality);
  const name = safeName($('ex-name').value) + '.pdf';
  closeModalSilently('modal-export');
  busy('إنشاء PDF...');
  try {
    const blob = await buildPdf(exportPages, opts);
    unbusy();
    await offerFiles([new File([blob], name, { type: 'application/pdf' })], mode, `الحجم: ${fmtSize(blob.size)}${opts.password ? ' · محمي بكلمة سر' : ''}`);
  } catch (e) { console.error(e); unbusy(); toast('حصل خطأ أثناء إنشاء الـ PDF'); }
}
async function buildPdf(pages, opts) {
  const { jsPDF } = window.jspdf;
  const Q = { high: { dim: 2400, q: 0.9 }, medium: { dim: 1700, q: 0.72 }, low: { dim: 1200, q: 0.5 } }[opts.quality] || { dim: 2400, q: 0.9 };
  const margin = { none: 0, small: 5, normal: 12 }[opts.margin] || 0;
  let pdf = null;
  for (let i = 0; i < pages.length; i++) {
    $('busy-text').textContent = `تجهيز صفحة ${i + 1} من ${pages.length}...`;
    await nextFrame();
    const p = pages[i];
    const img = await loadImg(p.out || p.orig);
    const c = scaleCanvas(getSourceCanvas(img, 0), p.kind === 'a4' ? Math.max(Q.dim, 2480) : Q.dim);
    const data = c.toDataURL('image/jpeg', Q.q);
    let pw, ph, fmt, orient;
    if (opts.size === 'image') {
      if (c.width >= c.height) { ph = 210; pw = 210 * c.width / c.height; } else { pw = 210; ph = 210 * c.height / c.width; }
      fmt = [pw, ph]; orient = pw > ph ? 'l' : 'p';
    } else {
      const base = opts.size === 'letter' ? [215.9, 279.4] : [210, 297];
      const land = c.width > c.height * 1.05 && p.kind !== 'a4';
      orient = land ? 'l' : 'p'; fmt = base;
      [pw, ph] = land ? [base[1], base[0]] : base;
    }
    if (!pdf) {
      const o = { orientation: orient, unit: 'mm', format: fmt, compress: true };
      if (opts.password) o.encryption = { userPassword: opts.password, ownerPassword: opts.password, userPermissions: ['print', 'copy'] };
      pdf = new jsPDF(o);
    } else pdf.addPage(fmt, orient);
    const m = (p.kind === 'a4' || opts.size === 'image') ? 0 : margin;
    const aw = pw - 2 * m, ah = ph - 2 * m, sc = Math.min(aw / c.width, ah / c.height);
    const dw = c.width * sc, dh = c.height * sc;
    pdf.addImage(data, 'JPEG', (pw - dw) / 2, (ph - dh) / 2, dw, dh, undefined, 'FAST');
  }
  return pdf.output('blob');
}
function downloadBlob(blob, name) {
  const a = document.createElement('a'); const u = URL.createObjectURL(blob);
  a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(u), 60000);
}
async function tryShare(files, title) {
  if (navigator.canShare && navigator.canShare({ files })) {
    try { await navigator.share({ files, title }); return 'ok'; }
    catch (e) { return e.name === 'AbortError' ? 'ok' : (e.name === 'NotAllowedError' ? 'retry' : 'fail'); }
  }
  return 'unsupported';
}
/* mode: 'share' | 'download' | 'ask' */
async function offerFiles(files, mode = 'ask', info = '') {
  if (!files.length) return;
  const title = files.length === 1 ? files[0].name : `${files.length} ملفات`;
  if (mode === 'download') { files.forEach(f => downloadBlob(f, f.name)); toast('تم التحميل' + (info ? ' · ' + info : '')); return; }
  if (mode === 'share') {
    const r = await tryShare(files, title);
    if (r === 'ok') { if (info) toast(info); return; }
    if (r === 'unsupported') { files.forEach(f => downloadBlob(f, f.name)); toast('المشاركة مش مدعومة هنا — تم التحميل'); return; }
  }
  showSheet(`الملف جاهز${info ? ' — ' + info : ''}`, [
    { label: 'مشاركة (واتساب، إيميل...)', action: async () => { const r = await tryShare(files, title); if (r === 'unsupported' || r === 'fail') { files.forEach(f => downloadBlob(f, f.name)); toast('تم التحميل'); } } },
    { label: 'تحميل على الجهاز', action: () => { files.forEach(f => downloadBlob(f, f.name)); toast('تم التحميل'); } }
  ]);
}
async function shareText(text) {
  if (navigator.share) { try { await navigator.share({ text }); return; } catch (e) { if (e.name === 'AbortError') return; } }
  downloadBlob(new Blob([text], { type: 'text/plain;charset=utf-8' }), 'text.txt');
}
async function shareJPGs(pages, title) {
  if (!pages.length) return;
  const base = safeName(title);
  const files = pages.map((p, i) => new File([p.out || p.orig], pages.length === 1 ? `${base}.jpg` : `${base}_${i + 1}.jpg`, { type: 'image/jpeg' }));
  await offerFiles(files, 'ask');
}
async function exportLongImage(pages, title) {
  busy('تجهيز الصورة الطويلة...'); await nextFrame();
  try {
    const imgs = []; for (const p of pages) imgs.push(await loadImg(p.out || p.orig));
    let W = 1240;
    const heights = () => imgs.map(im => Math.round(im.naturalHeight * W / im.naturalWidth));
    let total = heights().reduce((a, b) => a + b, 0);
    const maxArea = 16e6;
    if (W * total > maxArea || total > 30000) { const f = Math.min(Math.sqrt(maxArea / (W * total)), 30000 / total); W = Math.floor(W * f); }
    const hs = heights(); total = hs.reduce((a, b) => a + b, 0);
    const c = mkCanvas(W, total), ctx = c.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, W, total);
    let y = 0; imgs.forEach((im, i) => { ctx.drawImage(im, 0, y, W, hs[i]); y += hs[i]; });
    const blob = await canvasToBlob(c, 0.88);
    unbusy();
    await offerFiles([new File([blob], safeName(title) + '_long.jpg', { type: 'image/jpeg' })], 'ask', fmtSize(blob.size));
  } catch (e) { console.error(e); unbusy(); toast('المستند كبير أوي على صورة واحدة'); }
}
async function exportPpt(pages, title) {
  busy('تحميل محرك PowerPoint...');
  try {
    await loadScript(PPTX_URL);
    const pptx = new window.PptxGenJS();
    const first = await loadImg(pages[0].out || pages[0].orig);
    const portrait = first.naturalHeight > first.naturalWidth;
    const SW = portrait ? 7.5 : 10, SH = portrait ? 10 : 5.625;
    pptx.defineLayout({ name: 'GS', width: SW, height: SH }); pptx.layout = 'GS';
    for (let i = 0; i < pages.length; i++) {
      $('busy-text').textContent = `إضافة شريحة ${i + 1} من ${pages.length}...`;
      const p = pages[i], img = await loadImg(p.out || p.orig);
      const data = scaleCanvas(getSourceCanvas(img, 0), 1800).toDataURL('image/jpeg', 0.85);
      const s = Math.min(SW / img.naturalWidth, SH / img.naturalHeight);
      const w = img.naturalWidth * s, h = img.naturalHeight * s;
      pptx.addSlide().addImage({ data, x: (SW - w) / 2, y: (SH - h) / 2, w, h });
    }
    const blob = await pptx.write({ outputType: 'blob' });
    unbusy();
    await offerFiles([new File([blob], safeName(title) + '.pptx', { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' })], 'ask');
  } catch (e) { console.error(e); unbusy(); toast('تعذر إنشاء ملف PowerPoint — اتأكد من الإنترنت أول مرة'); }
}
async function exportWord(pages, title, doc) {
  const texts = await ocrPages(pages);
  if (!texts) return;
  if (doc) { doc.ocr = texts.join('\n').slice(0, 20000); await saveDoc(doc); }
  const body = texts.map((t, i) => (i ? '<br clear=all style="page-break-before:always">' : '') +
    t.split('\n').map(l => `<p>${esc(l) || '&nbsp;'}</p>`).join('')).join('');
  const html = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40"><head><meta charset="utf-8"><title>${esc(title)}</title>
    <style>body{font-family:Arial,sans-serif;font-size:13pt;direction:rtl;text-align:right}p{margin:0 0 6pt}</style></head><body dir="rtl">${body}</body></html>`;
  const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
  await offerFiles([new File([blob], safeName(title) + '.doc', { type: 'application/msword' })], 'ask', 'النص المستخرج');
}

/* ================= OCR ================= */
function toolOCR() {
  showSheet('استخراج نص', [
    { label: '📷 تصوير مستند جديد', action: () => openCamera('batch', { after: 'ocr' }) },
    { label: '🖼️ من صورة على الجهاز', action: () => $('hidden-ocr-input').click() },
    { label: '📄 من مستند محفوظ', action: () => docTool('ocr') }
  ]);
}
async function ocrPages(pages) {
  if (!pages.length) return null;
  let worker = null, cur = 0;
  busy('تحميل محرك قراءة النص (أول مرة بس)...');
  try {
    await loadScript(TESS_URL);
    worker = await window.Tesseract.createWorker('ara+eng', 1, {
      logger: m => {
        if (m.status === 'recognizing text') $('busy-text').textContent = `قراءة النص... ${Math.round(m.progress * 100)}% (صفحة ${cur}/${pages.length})`;
        else if (/load/i.test(m.status || '') && m.progress != null) $('busy-text').textContent = `تحميل بيانات اللغة العربية... ${Math.round(m.progress * 100)}%`;
      }
    });
    const out = [];
    for (let i = 0; i < pages.length; i++) {
      cur = i + 1;
      const { data } = await worker.recognize(pages[i].out || pages[i].orig);
      const t = (data.text || '').trim();
      out.push(t);
      if (t !== pages[i].text && pages[i].docId) { pages[i].text = t; await persistPage(pages[i]); }
    }
    return out;
  } catch (e) {
    console.error(e); toast('تعذر قراءة النص — محتاج إنترنت أول مرة لتحميل بيانات اللغة');
    return null;
  } finally {
    if (worker) worker.terminate().catch(() => {});
    unbusy();
  }
}
async function runOCR(pages) {
  const texts = await ocrPages(pages);
  if (!texts) return;
  const text = texts.length > 1 ? texts.map((t, i) => `— صفحة ${i + 1} —\n${t}`).join('\n\n') : texts[0];
  if (curDoc && pages.length === curPages.length) { curDoc.ocr = texts.join('\n').slice(0, 20000); await saveDoc(curDoc); }
  showText('النص المستخرج', text || '(مفيش نص واضح في الصورة)', [
    { label: 'حفظ Word', action: () => exportWordFromText($('text-body').value, curDoc ? curDoc.title : 'Gadscanner') },
    { label: 'حفظ TXT', action: () => offerFiles([new File([$('text-body').value], safeName(curDoc ? curDoc.title : 'text') + '.txt', { type: 'text/plain;charset=utf-8' })], 'ask') }
  ]);
}
function exportWordFromText(text, title) {
  const html = `<html><head><meta charset="utf-8"><style>body{font-family:Arial;font-size:13pt;direction:rtl;text-align:right}p{margin:0 0 6pt}</style></head><body dir="rtl">${text.split('\n').map(l => `<p>${esc(l) || '&nbsp;'}</p>`).join('')}</body></html>`;
  offerFiles([new File(['\ufeff', html], safeName(title) + '.doc', { type: 'application/msword' })], 'ask');
}

/* ================= Print ================= */
async function printPages(pages) {
  busy('تجهيز الطباعة...');
  const area = $('print-area'); area.innerHTML = '';
  const urls = [];
  for (const p of pages) {
    const u = URL.createObjectURL(p.out || p.orig); urls.push(u);
    const im = new Image(); im.src = u; area.appendChild(im);
    try { await im.decode(); } catch (e) {}
  }
  unbusy();
  setTimeout(() => {
    window.print();
    setTimeout(() => { area.innerHTML = ''; urls.forEach(u => URL.revokeObjectURL(u)); }, 1500);
  }, 150);
}

/* ================= Merge tool ================= */
async function toolMerge() {
  if (docs.length < 2) return toast('محتاج مستندين على الأقل للدمج');
  const ids = await pickDocs({ title: 'اختار المستندات بالترتيب اللي عايزه', multi: true, min: 2 });
  if (ids) await mergeDocs(ids);
}

/* ================= Document picker ================= */
function pickDocs({ title, multi = false, min = 1, exclude = [] }) {
  return new Promise(resolve => {
    const list = docs.slice().sort((a, b) => b.updated - a.updated).filter(d => !exclude.includes(d.id));
    if (!list.length) { toast('لا توجد مستندات'); return resolve(null); }
    const chosen = [];
    $('picker-title').textContent = title;
    const box = $('picker-list'); box.innerHTML = '';
    const ok = $('picker-ok');
    const upd = () => {
      box.querySelectorAll('[data-id]').forEach(r => {
        const k = chosen.indexOf(r.dataset.id), b = r.querySelector('.pk');
        b.textContent = k >= 0 ? k + 1 : '';
        b.className = 'pk w-6 h-6 shrink-0 rounded-full border-2 text-[11px] font-bold flex items-center justify-center ' + (k >= 0 ? 'bg-teal-600 border-teal-600 text-white' : 'border-slate-300');
      });
      ok.textContent = `تأكيد (${chosen.length})`;
      ok.disabled = chosen.length < min; ok.classList.toggle('opacity-40', chosen.length < min);
    };
    list.forEach(d => {
      const row = document.createElement('button');
      row.dataset.id = d.id;
      row.className = 'w-full flex items-center gap-3 py-2.5 px-1 text-right';
      row.innerHTML = `${d.thumb ? `<img src="${d.thumb}" class="w-10 h-12 object-cover object-top rounded-lg bg-slate-100 border border-slate-200" alt="" />` : '<div class="w-10 h-12 rounded-lg bg-slate-100"></div>'}
        <div class="flex-1 min-w-0"><div class="text-sm font-bold truncate">${bidiHtml(d.title)}</div><div class="text-[11px] text-slate-400">${d.pageIds.length} صفحة · <span dir="ltr">${fmtDateTime(d.updated)}</span></div></div>
        ${multi ? '<span class="pk"></span>' : '<span class="text-slate-300 text-lg">‹</span>'}`;
      row.onclick = () => {
        if (!multi) { closeModalSilently('modal-picker'); resolve([d.id]); return; }
        const k = chosen.indexOf(d.id); if (k >= 0) chosen.splice(k, 1); else chosen.push(d.id);
        upd();
      };
      box.appendChild(row);
    });
    $('picker-footer').classList.toggle('hidden', !multi);
    ok.onclick = () => { if (chosen.length < min) return; closeModalSilently('modal-picker'); resolve(chosen.slice()); };
    if (multi) upd();
    openModal('modal-picker', () => resolve(null));
  });
}

/* ================= QR scanner ================= */
let qrStream = null, qrTimer = null, qrDetector = null, qrBusy = false;
async function openQR() {
  showView('qr');
  try {
    qrStream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: 'environment' } } });
  } catch (e) { toast('تعذر فتح الكاميرا'); closeQR(); return; }
  if (currentView !== 'qr') { closeQR(); return; }
  const v = $('qr-video'); v.srcObject = qrStream; v.play().catch(() => {});
  qrDetector = null;
  if ('BarcodeDetector' in window) {
    try { qrDetector = new window.BarcodeDetector({ formats: ['qr_code', 'ean_13', 'ean_8', 'code_128', 'code_39', 'upc_a', 'data_matrix'] }); } catch (e) { qrDetector = null; }
  }
  if (!qrDetector) { try { await loadScript(JSQR_URL); } catch (e) { toast('تعذر تحميل قارئ الكود'); } }
  qrTimer = setInterval(qrTick, 250);
}
async function qrTick() {
  const v = $('qr-video'); if (!v.videoWidth || qrBusy) return;
  qrBusy = true;
  let val = null;
  try {
    if (qrDetector) { const r = await qrDetector.detect(v); if (r.length) val = r[0].rawValue; }
    else if (window.jsQR) {
      const s = Math.min(1, 640 / Math.max(v.videoWidth, v.videoHeight));
      const c = mkCanvas(v.videoWidth * s, v.videoHeight * s), x = ctx2d(c); x.drawImage(v, 0, 0, c.width, c.height);
      const d = x.getImageData(0, 0, c.width, c.height); const r = window.jsQR(d.data, c.width, c.height);
      if (r) val = r.data;
    }
  } catch (e) {}
  qrBusy = false;
  if (val) {
    if (navigator.vibrate) navigator.vibrate(60);
    closeQR();
    const isUrl = /^https?:\/\//i.test(val);
    showText('نتيجة الكود', val, isUrl ? [{ label: 'فتح الرابط', action: () => window.open(val, '_blank', 'noopener') }] : []);
  }
}
function closeQR() {
  if (qrTimer) { clearInterval(qrTimer); qrTimer = null; }
  if (qrStream) { qrStream.getTracks().forEach(t => t.stop()); qrStream = null; }
  $('qr-video').srcObject = null;
  if (currentView === 'qr') showView('home');
}

/* ================= Migration from old version (localStorage) ================= */
async function migrateLegacy() {
  const raw = localStorage.getItem(LEGACY_KEY);
  if (!raw) return;
  let old;
  try { old = JSON.parse(raw); } catch (e) { return; }
  if (!Array.isArray(old) || !old.length) { localStorage.removeItem(LEGACY_KEY); return; }
  busy('نقل مستنداتك القديمة للتخزين الجديد...');
  try {
    const list = old.slice().reverse();
    for (let k = 0; k < list.length; k++) {
      const od = list[k], pages = [];
      for (const url of od.pages || []) {
        const blob = await (await fetch(url)).blob();
        const c = getSourceCanvas(await loadImg(blob), 0);
        pages.push({ id: uid('pg'), orig: blob, out: blob, rot: 0, quad: FULL_QUAD(), filter: 'original', overlays: [], thumb: makeThumb(c), w: c.width, h: c.height });
      }
      if (pages.length) await createDoc(od.title || 'مستند', pages, { created: Date.now() - (list.length - k) * 1000 });
    }
    localStorage.removeItem(LEGACY_KEY);
    toast(`تم نقل ${old.length} مستند`);
  } catch (e) { console.error('migration failed', e); }
  finally { unbusy(); }
}

/* ================= Init ================= */
(async function init() {
  renderStaticUI();
  switchTab('home');
  history.replaceState({ gs: 0 }, '');
  history.pushState({ gs: 1 }, '');
  try { await DB.open(); }
  catch (e) { alert('المتصفح ده مش بيدعم التخزين المحلي. جرّب Chrome أو Safari.'); return; }
  await migrateLegacy();
  docs = (await DB.getAll('docs')) || [];
  renderLists();
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('./sw.js').catch(() => {});
})();
