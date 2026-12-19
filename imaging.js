'use strict';
/* =========================================================
   Gadscanner — image processing core
   (perspective warp, filters, edge detection, overlays)
   ========================================================= */

const $ = id => document.getElementById(id);
const uid = p => `${p}_${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const clamp01 = v => Math.max(0, Math.min(1, v));
const FULL_QUAD = () => [{ x: 0, y: 0 }, { x: 1, y: 0 }, { x: 1, y: 1 }, { x: 0, y: 1 }];
const sleep = ms => new Promise(r => setTimeout(r, ms));
const nextFrame = () => new Promise(r => requestAnimationFrame(() => setTimeout(r, 16)));
const copyQuad = q => q ? q.map(p => ({ x: p.x, y: p.y })) : null;

function mkCanvas(w, h) {
  const c = document.createElement('canvas');
  c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(h));
  return c;
}
function ctx2d(c) { return c.getContext('2d', { willReadFrequently: true }); }

function canvasToBlob(c, q = 0.9, type = 'image/jpeg') {
  return new Promise((res, rej) => c.toBlob(b => b ? res(b) : rej(new Error('toBlob failed')), type, q));
}
function blobToDataURL(b) {
  return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(b); });
}
async function loadImg(src) {
  const isBlob = src instanceof Blob;
  const url = isBlob ? URL.createObjectURL(src) : src;
  try {
    const img = new Image();
    await new Promise((res, rej) => { img.onload = res; img.onerror = () => rej(new Error('image load failed')); img.src = url; });
    return img;
  } finally {
    if (isBlob) setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}

/* Draw an image/canvas rotated (clockwise degrees) and limited to `limit` px on the long side. Always returns a new canvas. */
function getSourceCanvas(img, rot = 0, limit = 1e9) {
  const iw = img.naturalWidth || img.width, ih = img.naturalHeight || img.height;
  const s = Math.min(1, limit / Math.max(iw, ih));
  const w = Math.max(1, Math.round(iw * s)), h = Math.max(1, Math.round(ih * s));
  rot = ((rot % 360) + 360) % 360;
  const swap = rot === 90 || rot === 270;
  const c = mkCanvas(swap ? h : w, swap ? w : h);
  const ctx = ctx2d(c);
  ctx.imageSmoothingEnabled = true; ctx.imageSmoothingQuality = 'high';
  ctx.translate(c.width / 2, c.height / 2);
  ctx.rotate(rot * Math.PI / 180);
  ctx.drawImage(img, -w / 2, -h / 2, w, h);
  return c;
}
function cloneCanvas(c) { const o = mkCanvas(c.width, c.height); ctx2d(o).drawImage(c, 0, 0); return o; }
function scaleCanvas(c, maxDim) {
  const s = Math.min(1, maxDim / Math.max(c.width, c.height));
  if (s >= 1) return c;
  const o = mkCanvas(c.width * s, c.height * s); const x = ctx2d(o);
  x.imageSmoothingQuality = 'high'; x.drawImage(c, 0, 0, o.width, o.height); return o;
}
function makeThumb(c, size = 480) {
  return scaleCanvas(c, size).toDataURL('image/jpeg', 0.78);
}

/* ---------- Quad geometry ---------- */
function orderQuad(pts) {
  const cx = pts.reduce((s, p) => s + p.x, 0) / 4, cy = pts.reduce((s, p) => s + p.y, 0) / 4;
  const sorted = pts.slice().sort((a, b) => Math.atan2(a.y - cy, a.x - cx) - Math.atan2(b.y - cy, b.x - cx));
  let k = 0;
  for (let i = 1; i < 4; i++) if (sorted[i].x + sorted[i].y < sorted[k].x + sorted[k].y) k = i;
  return [0, 1, 2, 3].map(i => ({ x: sorted[(k + i) % 4].x, y: sorted[(k + i) % 4].y }));
}
/* dir = 1 → clockwise 90°, dir = -1 → counter-clockwise */
function rotateQuad(q, dir) {
  q = q || FULL_QUAD();
  const m = dir > 0 ? (p => ({ x: 1 - p.y, y: p.x })) : (p => ({ x: p.y, y: 1 - p.x }));
  return orderQuad(q.map(m));
}

function solveHomography(src, dst) {
  const A = [], B = [];
  for (let i = 0; i < 4; i++) {
    const u = src[i].x, v = src[i].y, x = dst[i].x, y = dst[i].y;
    A.push([u, v, 1, 0, 0, 0, -u * x, -v * x]); B.push(x);
    A.push([0, 0, 0, u, v, 1, -u * y, -v * y]); B.push(y);
  }
  const n = 8;
  for (let i = 0; i < n; i++) {
    let p = i;
    for (let r = i + 1; r < n; r++) if (Math.abs(A[r][i]) > Math.abs(A[p][i])) p = r;
    [A[i], A[p]] = [A[p], A[i]]; [B[i], B[p]] = [B[p], B[i]];
    const piv = A[i][i];
    if (Math.abs(piv) < 1e-12) return null;
    for (let r = i + 1; r < n; r++) {
      const f = A[r][i] / piv;
      if (!f) continue;
      for (let c = i; c < n; c++) A[r][c] -= f * A[i][c];
      B[r] -= f * B[i];
    }
  }
  const X = new Array(n);
  for (let i = n - 1; i >= 0; i--) {
    let s = B[i];
    for (let c = i + 1; c < n; c++) s -= A[i][c] * X[c];
    X[i] = s / A[i][i];
  }
  return X;
}

/* True perspective correction: maps the 4-point quad (normalized) of srcCanvas onto a flat rectangle. */
function warpPerspective(srcCanvas, quadN, maxDim = 2400) {
  let sw = srcCanvas.width, sh = srcCanvas.height;
  let q = orderQuad(quadN || FULL_QUAD()).map(p => ({ x: clamp01(p.x) * sw, y: clamp01(p.y) * sh }));
  const d = (a, b) => Math.hypot(a.x - b.x, a.y - b.y);
  let W = Math.max(d(q[0], q[1]), d(q[3], q[2])), H = Math.max(d(q[0], q[3]), d(q[1], q[2]));
  if (W < 4 || H < 4) { q = FULL_QUAD().map(p => ({ x: p.x * sw, y: p.y * sh })); W = sw; H = sh; }
  const s = Math.min(1, maxDim / Math.max(W, H));
  const OW = Math.max(2, Math.round(W * s)), OH = Math.max(2, Math.round(H * s));
  const out = mkCanvas(OW, OH); const octx = ctx2d(out);

  const aligned = Math.abs(q[0].y - q[1].y) < 1 && Math.abs(q[3].y - q[2].y) < 1 && Math.abs(q[0].x - q[3].x) < 1 && Math.abs(q[1].x - q[2].x) < 1;
  if (aligned) {
    octx.imageSmoothingQuality = 'high';
    octx.drawImage(srcCanvas, q[0].x, q[0].y, Math.max(1, q[1].x - q[0].x), Math.max(1, q[3].y - q[0].y), 0, 0, OW, OH);
    return out;
  }
  // Pre-shrink the source when strongly downscaling (less aliasing, faster)
  let src = srcCanvas;
  if (s < 0.7) {
    const f = Math.min(1, s * 1.25);
    src = mkCanvas(sw * f, sh * f);
    const sx = ctx2d(src); sx.imageSmoothingQuality = 'high'; sx.drawImage(srcCanvas, 0, 0, src.width, src.height);
    const fx = src.width / sw, fy = src.height / sh;
    q = q.map(p => ({ x: p.x * fx, y: p.y * fy }));
    sw = src.width; sh = src.height;
  }
  const Hm = solveHomography([{ x: 0, y: 0 }, { x: OW, y: 0 }, { x: OW, y: OH }, { x: 0, y: OH }], q);
  if (!Hm) { octx.drawImage(src, 0, 0, OW, OH); return out; }
  const sd = ctx2d(src).getImageData(0, 0, sw, sh).data;
  const od = octx.createImageData(OW, OH); const o = od.data;
  const [a, b, c, dd, e, f, g, h] = Hm;
  const maxX = sw - 1.001, maxY = sh - 1.001, row = sw * 4;
  let k = 0;
  for (let v = 0; v < OH; v++) {
    const vy = v + 0.5;
    for (let u = 0; u < OW; u++) {
      const ux = u + 0.5;
      const den = g * ux + h * vy + 1;
      let x = (a * ux + b * vy + c) / den - 0.5, y = (dd * ux + e * vy + f) / den - 0.5;
      if (x < 0) x = 0; else if (x > maxX) x = maxX;
      if (y < 0) y = 0; else if (y > maxY) y = maxY;
      const x0 = x | 0, y0 = y | 0, fx = x - x0, fy = y - y0;
      const i00 = y0 * row + x0 * 4, i10 = i00 + 4, i01 = i00 + row, i11 = i01 + 4;
      const w00 = (1 - fx) * (1 - fy), w10 = fx * (1 - fy), w01 = (1 - fx) * fy, w11 = fx * fy;
      o[k] = sd[i00] * w00 + sd[i10] * w10 + sd[i01] * w01 + sd[i11] * w11;
      o[k + 1] = sd[i00 + 1] * w00 + sd[i10 + 1] * w10 + sd[i01 + 1] * w01 + sd[i11 + 1] * w11;
      o[k + 2] = sd[i00 + 2] * w00 + sd[i10 + 2] * w10 + sd[i01 + 2] * w01 + sd[i11 + 2] * w11;
      o[k + 3] = 255;
      k += 4;
    }
  }
  octx.putImageData(od, 0, 0);
  return out;
}

/* ---------- Filters ---------- */
const FILTERS = [
  { id: 'original', name: 'أصلي' },
  { id: 'magic', name: 'سحر الألوان' },
  { id: 'lighten', name: 'تفتيح' },
  { id: 'docgray', name: 'مستند رمادي' },
  { id: 'bw', name: 'أبيض وأسود' },
  { id: 'whiteboard', name: 'سبورة' },
  { id: 'grayscale', name: 'رمادي' },
  { id: 'contrast', name: 'تباين عالي' }
];

/* Estimate the paper/background illumination (removes shadows & uneven light). Returns RGBA array same size. */
function estimateBackground(d, W, H) {
  const f = Math.max(6, Math.round(Math.max(W, H) / 60));
  const bw = Math.ceil(W / f), bh = Math.ceil(H / f), nb = bw * bh;
  const acc = new Float32Array(nb * 3), cnt = new Float32Array(nb);
  const colIdx = new Int32Array(W);
  for (let x = 0; x < W; x++) colIdx[x] = (x / f) | 0;
  for (let y = 0; y < H; y++) {
    const rowB = ((y / f) | 0) * bw;
    let i = y * W * 4;
    for (let x = 0; x < W; x++, i += 4) {
      const b = rowB + colIdx[x], b3 = b * 3;
      acc[b3] += d[i]; acc[b3 + 1] += d[i + 1]; acc[b3 + 2] += d[i + 2]; cnt[b]++;
    }
  }
  let small = new Float32Array(nb * 3);
  for (let b = 0; b < nb; b++) { const n = cnt[b] || 1; small[b * 3] = acc[b * 3] / n; small[b * 3 + 1] = acc[b * 3 + 1] / n; small[b * 3 + 2] = acc[b * 3 + 2] / n; }
  const pass = (arr, op) => {
    const out = new Float32Array(arr.length);
    for (let y = 0; y < bh; y++) for (let x = 0; x < bw; x++) {
      for (let ch = 0; ch < 3; ch++) {
        let m = op === 'max' ? 0 : 0, n = 0;
        for (let dy = -1; dy <= 1; dy++) {
          const yy = y + dy; if (yy < 0 || yy >= bh) continue;
          for (let dx = -1; dx <= 1; dx++) {
            const xx = x + dx; if (xx < 0 || xx >= bw) continue;
            const v = arr[(yy * bw + xx) * 3 + ch];
            if (op === 'max') { if (v > m) m = v; } else { m += v; n++; }
          }
        }
        out[(y * bw + x) * 3 + ch] = op === 'max' ? m : m / n;
      }
    }
    return out;
  };
  for (let i = 0; i < 3; i++) small = pass(small, 'max');
  for (let i = 0; i < 2; i++) small = pass(small, 'blur');
  const sc = mkCanvas(bw, bh), sx = ctx2d(sc), id = sx.createImageData(bw, bh);
  for (let b = 0; b < nb; b++) { id.data[b * 4] = small[b * 3]; id.data[b * 4 + 1] = small[b * 3 + 1]; id.data[b * 4 + 2] = small[b * 3 + 2]; id.data[b * 4 + 3] = 255; }
  sx.putImageData(id, 0, 0);
  const big = mkCanvas(W, H), bx = ctx2d(big);
  bx.imageSmoothingEnabled = true; bx.imageSmoothingQuality = 'high';
  bx.drawImage(sc, 0, 0, W, H);
  return bx.getImageData(0, 0, W, H).data;
}

function adaptiveThreshold(gray, W, H, out) {
  const block = Math.max(15, Math.round(Math.max(W, H) / 28)) | 1, r = block >> 1, C = 14;
  const iw = W + 1, integ = new Uint32Array(iw * (H + 1));
  for (let y = 0; y < H; y++) {
    let rowSum = 0;
    for (let x = 0; x < W; x++) { rowSum += gray[y * W + x]; integ[(y + 1) * iw + x + 1] = integ[y * iw + x + 1] + rowSum; }
  }
  for (let y = 0; y < H; y++) {
    const y0 = Math.max(0, y - r), y1 = Math.min(H, y + r + 1);
    for (let x = 0; x < W; x++) {
      const x0 = Math.max(0, x - r), x1 = Math.min(W, x + r + 1);
      const sum = integ[y1 * iw + x1] - integ[y0 * iw + x1] - integ[y1 * iw + x0] + integ[y0 * iw + x0];
      const mean = sum / ((x1 - x0) * (y1 - y0));
      const g = gray[y * W + x];
      const v = (g < mean - C || g < 85) ? 0 : 255;
      const i = (y * W + x) * 4;
      out[i] = out[i + 1] = out[i + 2] = v;
    }
  }
}

/* Applies a filter in place and returns the canvas. */
function applyFilter(canvas, filter) {
  if (!filter || filter === 'original') return canvas;
  const W = canvas.width, H = canvas.height, ctx = ctx2d(canvas);
  const img = ctx.getImageData(0, 0, W, H), d = img.data, n = d.length;
  if (filter === 'lighten') {
    for (let i = 0; i < n; i += 4) { d[i] = d[i] * 1.1 + 16; d[i + 1] = d[i + 1] * 1.1 + 16; d[i + 2] = d[i + 2] * 1.1 + 16; }
  } else if (filter === 'grayscale') {
    for (let i = 0; i < n; i += 4) { const v = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]; d[i] = d[i + 1] = d[i + 2] = v; }
  } else if (filter === 'contrast') {
    for (let i = 0; i < n; i += 4) { d[i] = (d[i] - 128) * 1.6 + 128; d[i + 1] = (d[i + 1] - 128) * 1.6 + 128; d[i + 2] = (d[i + 2] - 128) * 1.6 + 128; }
  } else {
    const bg = estimateBackground(d, W, H);
    const lut = new Uint8ClampedArray(256);
    const black = filter === 'whiteboard' ? 25 : 40, white = filter === 'whiteboard' ? 225 : 238;
    for (let v = 0; v < 256; v++) { const t = Math.max(0, Math.min(1, (v - black) / (white - black))); lut[v] = 255 * Math.pow(t, 1.35); }
    const sat = filter === 'whiteboard' ? 1.6 : 1.3;
    if (filter === 'magic' || filter === 'whiteboard') {
      for (let i = 0; i < n; i += 4) {
        let r = lut[Math.min(255, (d[i] * 255 / Math.max(bg[i], 50)) | 0)];
        let g = lut[Math.min(255, (d[i + 1] * 255 / Math.max(bg[i + 1], 50)) | 0)];
        let b = lut[Math.min(255, (d[i + 2] * 255 / Math.max(bg[i + 2], 50)) | 0)];
        const l = 0.299 * r + 0.587 * g + 0.114 * b;
        d[i] = l + (r - l) * sat; d[i + 1] = l + (g - l) * sat; d[i + 2] = l + (b - l) * sat;
      }
    } else {
      const gray = new Uint8ClampedArray(W * H);
      for (let i = 0, p = 0; i < n; i += 4, p++) {
        const r = Math.min(255, d[i] * 255 / Math.max(bg[i], 50));
        const g = Math.min(255, d[i + 1] * 255 / Math.max(bg[i + 1], 50));
        const b = Math.min(255, d[i + 2] * 255 / Math.max(bg[i + 2], 50));
        gray[p] = 0.299 * r + 0.587 * g + 0.114 * b;
      }
      if (filter === 'docgray') {
        for (let i = 0, p = 0; i < n; i += 4, p++) { d[i] = d[i + 1] = d[i + 2] = lut[gray[p]]; }
      } else { // bw
        adaptiveThreshold(gray, W, H, d);
      }
    }
  }
  ctx.putImageData(img, 0, 0);
  return canvas;
}

/* ---------- Overlays (signature, watermark, timestamp, eraser) ---------- */
let fontReady = null;
function ensureFont() {
  if (!fontReady) fontReady = (document.fonts && document.fonts.load ? document.fonts.load('800 40px Cairo').catch(() => {}) : Promise.resolve());
  return fontReady;
}
async function drawOverlays(c, overlays) {
  if (!overlays || !overlays.length) return c;
  const ctx = c.getContext('2d');
  const W = c.width, H = c.height;
  for (const o of overlays) {
    if (o.type === 'paint') {
      ctx.save(); ctx.strokeStyle = o.color || '#fff'; ctx.lineCap = 'round'; ctx.lineJoin = 'round';
      for (const s of o.strokes || []) {
        if (!s.pts || !s.pts.length) continue;
        ctx.lineWidth = s.w * W; ctx.beginPath();
        ctx.moveTo(s.pts[0].x * W, s.pts[0].y * H);
        if (s.pts.length === 1) ctx.lineTo(s.pts[0].x * W + 0.5, s.pts[0].y * H + 0.5);
        for (let i = 1; i < s.pts.length; i++) ctx.lineTo(s.pts[i].x * W, s.pts[i].y * H);
        ctx.stroke();
      }
      ctx.restore();
    } else if (o.type === 'img') {
      try {
        const im = await loadImg(o.src);
        const w = o.w * W, h = w * (im.naturalHeight / im.naturalWidth);
        ctx.drawImage(im, o.x * W, o.y * H, w, h);
      } catch (e) { /* ignore broken overlay */ }
    } else if (o.type === 'text') {
      await ensureFont();
      ctx.save();
      ctx.globalAlpha = o.opacity == null ? 0.2 : o.opacity;
      ctx.fillStyle = o.color || '#0d9488';
      let fs = Math.round(W * (o.size || 0.08));
      ctx.font = `800 ${fs}px Cairo, sans-serif`;
      ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
      ctx.translate(W / 2, H / 2); ctx.rotate(-Math.PI / 6);
      if (o.tile) {
        const tw = ctx.measureText(o.text).width + fs * 2.2, th = fs * 3.2, R = Math.hypot(W, H);
        let row = 0;
        for (let y = -R; y < R; y += th, row++) for (let x = -R; x < R; x += tw) ctx.fillText(o.text, x + (row % 2 ? tw / 2 : 0), y);
      } else {
        const mw = ctx.measureText(o.text).width;
        if (mw > W * 1.05) { fs = Math.floor(fs * W * 1.05 / mw); ctx.font = `800 ${fs}px Cairo, sans-serif`; }
        ctx.fillText(o.text, 0, 0);
      }
      ctx.restore();
    } else if (o.type === 'stamp') {
      await ensureFont();
      ctx.save();
      const fs = Math.max(14, Math.round(W * 0.026));
      ctx.font = `700 ${fs}px Cairo, sans-serif`;
      ctx.textAlign = 'right'; ctx.textBaseline = 'bottom'; ctx.direction = 'ltr';
      ctx.lineWidth = Math.max(2, fs / 5); ctx.strokeStyle = 'rgba(255,255,255,0.9)'; ctx.fillStyle = o.color || '#dc2626';
      ctx.strokeText(o.text, W - fs, H - fs * 0.8); ctx.fillText(o.text, W - fs, H - fs * 0.8);
      ctx.restore();
    }
  }
  return c;
}

/* ---------- Script loader ---------- */
const scriptPromises = {};
function loadScript(src) {
  if (!scriptPromises[src]) scriptPromises[src] = new Promise((res, rej) => {
    const s = document.createElement('script'); s.src = src; s.async = true;
    s.onload = res;
    s.onerror = () => { delete scriptPromises[src]; s.remove(); rej(new Error('Failed to load ' + src)); };
    document.head.appendChild(s);
  });
  return scriptPromises[src];
}

/* ---------- OpenCV (edge sensor) ---------- */
const CV_URL = 'https://docs.opencv.org/4.8.0/opencv.js';
let cvState = 'idle'; // idle | loading | ok | fail
let cvPromise = null;
const cvListeners = new Set();
function setCvState(s) { cvState = s; cvListeners.forEach(fn => { try { fn(s); } catch (e) {} }); }
function ensureOpenCV() {
  if (cvState === 'ok') return Promise.resolve(true);
  if (cvPromise) return cvPromise;
  setCvState('loading');
  cvPromise = new Promise(resolve => {
    let done = false;
    const finish = ok => { if (done) return; done = true; if (!ok) cvPromise = null; setCvState(ok ? 'ok' : 'fail'); resolve(ok); };
    loadScript(CV_URL).then(() => {
      try {
        if (window.cv && !window.cv.Mat && typeof window.cv.then === 'function') {
          window.cv.then(m => { if (m && m.Mat) window.cv = m; });
        }
      } catch (e) {}
      const t0 = Date.now();
      const iv = setInterval(() => {
        if (window.cv && window.cv.Mat) { clearInterval(iv); finish(true); }
        else if (Date.now() - t0 > 45000) { clearInterval(iv); finish(false); }
      }, 150);
    }).catch(() => finish(false));
  });
  return cvPromise;
}

const procCanvas = document.createElement('canvas');
/* Finds the largest document-like quadrilateral. source can be a video or canvas. Returns normalized ordered quad or null. */
function detectQuadCV(source, sw, sh, targetW = 400) {
  if (cvState !== 'ok' || !sw || !sh) return null;
  const cv = window.cv;
  const w = targetW, h = Math.max(1, Math.round(sh / sw * w));
  procCanvas.width = w; procCanvas.height = h;
  ctx2d(procCanvas).drawImage(source, 0, 0, w, h);
  const mats = [];
  const M = m => { mats.push(m); return m; };
  try {
    const src = M(cv.imread(procCanvas));
    const gray = M(new cv.Mat());
    cv.cvtColor(src, gray, cv.COLOR_RGBA2GRAY);
    cv.GaussianBlur(gray, gray, new cv.Size(5, 5), 0);
    const edges = M(new cv.Mat());
    cv.Canny(gray, edges, 30, 100);
    const kernel = M(cv.getStructuringElement(cv.MORPH_RECT, new cv.Size(5, 5)));
    cv.morphologyEx(edges, edges, cv.MORPH_CLOSE, kernel);
    const contours = M(new cv.MatVector()), hier = M(new cv.Mat());
    cv.findContours(edges, contours, hier, cv.RETR_LIST, cv.CHAIN_APPROX_SIMPLE);
    let best = null, bestArea = w * h * 0.08;
    for (let i = 0; i < contours.size(); i++) {
      const cnt = contours.get(i);
      const hull = new cv.Mat();
      cv.convexHull(cnt, hull, false, true);
      if (cv.contourArea(hull) > bestArea) {
        const peri = cv.arcLength(hull, true);
        for (const eps of [0.02, 0.035, 0.05, 0.08]) {
          const approx = new cv.Mat();
          cv.approxPolyDP(hull, approx, eps * peri, true);
          const rows = approx.rows;
          if (rows === 4) {
            const a = cv.contourArea(approx);
            if (a > bestArea && cv.isContourConvex(approx)) {
              bestArea = a;
              const dd = approx.data32S;
              best = [0, 1, 2, 3].map(k => ({ x: clamp01(dd[k * 2] / w), y: clamp01(dd[k * 2 + 1] / h) }));
            }
          }
          approx.delete();
          if (rows <= 4) break;
        }
      }
      hull.delete(); cnt.delete();
    }
    return best ? orderQuad(best) : null;
  } catch (e) {
    return null;
  } finally {
    mats.forEach(m => { try { m.delete(); } catch (e) {} });
  }
}
function safeDetect(canvas) {
  try { return detectQuadCV(canvas, canvas.width, canvas.height, 500); } catch (e) { return null; }
}
