/* PP-OCRv6 (det) + PP-OCRv4 mobile (cls) + PP-OCRv6 small (rec) pipeline in plain JS,
 * faithful re-implementation of rapidocr 3.10.0 defaults (config.yaml).
 * App copy: lib/ocr-engine.js, loaded by the MAIN process (onnxruntime-node is a
 * native module; the renderer has no Node). Entry: createEngine(ort, modelsDir)
 * -> { recognize({w,h,rgba}), warmup(), getState() }. Pixels arrive as RGBA
 * Uint8Array decoded in the renderer (canvas drawImage; handles PNG/JPEG/EXIF).
 * Row grouping (groupRows, added 2026-12-07 OCR switch): det returns one box
 * per TABLE CELL, so a bank statement comes back as 29 separate cell-lines;
 * parseOcrBillLines (bzl-zijin.js) needs date+amount on ONE line, and a 1.5
 * degree skew scrambles sorted_boxes order (bk02). groupRows estimates the
 * global skew from box top edges, clusters boxes into rows on skew-corrected
 * centre-y, and merges each row left-to-right into a single line. Without it
 * the bill import parses 0 rows from every bank image (verified on bk01-05).
 *  Det: limit_side_len 736, limit_type min, mean/std 0.5, thresh 0.3, box_thresh 0.5,
 *       max_candidates 1000, unclip_ratio 1.6, dilation 2x2, score_mode fast, min_size 3.
 *  Cls: shape [3,48,192], batch 6, cls_thresh 0.9, labels ["0","180"].
 *  Rec: shape [3,48,320], batch 6, CTC greedy decode (blank=0, space at last index).
 *  Global: text_score 0.5, min_side 30, max_side 2000.
 * Simplifications vs Python (documented): box_score_fast averages the prob map over
 * the connected-component pixels instead of the filled minAreaRect polygon (difference
 * is negligible for solid text lines); perspective warp uses bilinear instead of
 * cv2 INTER_CUBIC; minAreaRect via convex hull + rotating calipers (exact for the
 * rectangle case); dilation anchor = bottom-right 2x2 (1px ambiguity, noted).
 * No Electron APIs are used here on purpose: the same file runs under plain Node
 * (correctness check) and under Electron 22 main process (the load test).
 */
'use strict';
const fs = require('fs');
const path = require('path');

/* ---------- image helpers ---------- */
// RGB float image: {w, h, data: Float32Array(w*h*3), values 0..255}
// (rgba: Uint8Array RGBA, as produced by canvas getImageData in the renderer)
function rgbaToRgb(img) {
  const n = img.w * img.h;
  const out = new Float32Array(n * 3);
  const d = img.rgba;
  for (let i = 0; i < n; i++) {
    out[i * 3] = d[i * 4];
    out[i * 3 + 1] = d[i * 4 + 1];
    out[i * 3 + 2] = d[i * 4 + 2];
  }
  return { w: img.w, h: img.h, data: out };
}
// Bilinear resize of an RGB float image.
function resizeBilinear(src, dw, dh) {
  const out = new Float32Array(dw * dh * 3);
  const sx = src.w / dw, sy = src.h / dh;
  for (let y = 0; y < dh; y++) {
    const fy = (y + 0.5) * sy - 0.5;
    const y0 = Math.max(0, Math.floor(fy)), y1 = Math.min(src.h - 1, y0 + 1);
    const wy = Math.min(1, Math.max(0, fy - y0));
    for (let x = 0; x < dw; x++) {
      const fx = (x + 0.5) * sx - 0.5;
      const x0 = Math.max(0, Math.floor(fx)), x1 = Math.min(src.w - 1, x0 + 1);
      const wx = Math.min(1, Math.max(0, fx - x0));
      const o = (y * dw + x) * 3;
      for (let c = 0; c < 3; c++) {
        const v00 = src.data[(y0 * src.w + x0) * 3 + c];
        const v01 = src.data[(y0 * src.w + x1) * 3 + c];
        const v10 = src.data[(y1 * src.w + x0) * 3 + c];
        const v11 = src.data[(y1 * src.w + x1) * 3 + c];
        out[o + c] = (v00 * (1 - wx) + v01 * wx) * (1 - wy) + (v10 * (1 - wx) + v11 * wx) * wy;
      }
    }
  }
  return { w: dw, h: dh, data: out };
}
// Sample an RGB float image at float coords (BORDER_REPLICATE clamp), bilinear.
function sampleBilinear(img, fx, fy) {
  const x0 = Math.max(0, Math.min(img.w - 1, Math.floor(fx)));
  const x1 = Math.max(0, Math.min(img.w - 1, x0 + 1));
  const y0 = Math.max(0, Math.min(img.h - 1, Math.floor(fy)));
  const y1 = Math.max(0, Math.min(img.h - 1, y0 + 1));
  const wx = Math.min(1, Math.max(0, fx - x0));
  const wy = Math.min(1, Math.max(0, fy - y0));
  const r = [0, 0, 0];
  for (let c = 0; c < 3; c++) {
    const v00 = img.data[(y0 * img.w + x0) * 3 + c];
    const v01 = img.data[(y0 * img.w + x1) * 3 + c];
    const v10 = img.data[(y1 * img.w + x0) * 3 + c];
    const v11 = img.data[(y1 * img.w + x1) * 3 + c];
    r[c] = (v00 * (1 - wx) + v01 * wx) * (1 - wy) + (v10 * (1 - wx) + v11 * wx) * wy;
  }
  return r;
}
function normalizeCHW(img) {
  const n = img.w * img.h;
  const out = new Float32Array(n * 3);
  for (let i = 0; i < n; i++) {
    out[i] = img.data[i * 3] / 255 * 2 - 1;
    out[n + i] = img.data[i * 3 + 1] / 255 * 2 - 1;
    out[2 * n + i] = img.data[i * 3 + 2] / 255 * 2 - 1;
  }
  return out;
}
// rotate an RGB float image 180 degrees
function rotate180(img) {
  const out = new Float32Array(img.data.length);
  for (let y = 0; y < img.h; y++) {
    for (let x = 0; x < img.w; x++) {
      const s = ((img.h - 1 - y) * img.w + (img.w - 1 - x)) * 3;
      const d = (y * img.w + x) * 3;
      out[d] = img.data[s]; out[d + 1] = img.data[s + 1]; out[d + 2] = img.data[s + 2];
    }
  }
  return { w: img.w, h: img.h, data: out };
}
// rotate 90 deg counter-clockwise (np.rot90)
function rot90ccw(img) {
  const out = new Float32Array(img.data.length);
  const nw = img.h, nh = img.w;
  for (let y = 0; y < nh; y++) {
    for (let x = 0; x < nw; x++) {
      // dst[y][x] = src[x][h-1-y]
      const s = (x * img.w + (img.h - 1 - y)) * 3;
      const d = (y * nw + x) * 3;
      out[d] = img.data[s]; out[d + 1] = img.data[s + 1]; out[d + 2] = img.data[s + 2];
    }
  }
  return { w: nw, h: nh, data: out };
}

/* ---------- geometry helpers ---------- */
// convex hull (Andrew monotone chain), points as [x,y]
function convexHull(pts) {
  const p = pts.slice().sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const cross = (o, a, b) => (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0]);
  const lower = [];
  for (const q of p) {
    while (lower.length >= 2 && cross(lower[lower.length - 2], lower[lower.length - 1], q) <= 0) lower.pop();
    lower.push(q);
  }
  const upper = [];
  for (let i = p.length - 1; i >= 0; i--) {
    const q = p[i];
    while (upper.length >= 2 && cross(upper[upper.length - 2], upper[upper.length - 1], q) <= 0) upper.pop();
    upper.push(q);
  }
  lower.pop(); upper.pop();
  return lower.concat(upper);
}
// min-area enclosing rectangle of a convex polygon (rotating calipers); returns 4 corners
function minAreaRect(hull) {
  if (hull.length === 1) return [hull[0], hull[0], hull[0], hull[0]];
  if (hull.length === 2) return [hull[0], hull[1], hull[1], hull[0]];
  let best = null;
  const n = hull.length;
  for (let i = 0; i < n; i++) {
    const a = hull[i], b = hull[(i + 1) % n];
    const ex = b[0] - a[0], ey = b[1] - a[1];
    const len = Math.hypot(ex, ey) || 1;
    const ux = ex / len, uy = ey / len;      // edge direction
    const vx = -uy, vy = ux;                 // perpendicular
    let minU = Infinity, maxU = -Infinity, minV = Infinity, maxV = -Infinity;
    for (const q of hull) {
      const u = (q[0] - a[0]) * ux + (q[1] - a[1]) * uy;
      const v = (q[0] - a[0]) * vx + (q[1] - a[1]) * vy;
      if (u < minU) minU = u; if (u > maxU) maxU = u;
      if (v < minV) minV = v; if (v > maxV) maxV = v;
    }
    const area = (maxU - minU) * (maxV - minV);
    if (!best || area < best.area) {
      best = { area, a, ux, uy, vx, vy, minU, maxU, minV, maxV };
    }
  }
  const { a, ux, uy, vx, vy, minU, maxU, minV, maxV } = best;
  const pt = (u, v) => [a[0] + ux * u + vx * v, a[1] + uy * u + vy * v];
  return [pt(minU, minV), pt(maxU, minV), pt(maxU, maxV), pt(minU, maxV)];
}
// order 4 points clockwise starting at top-left (same as rapidocr order_points_clockwise)
function orderClockwise(pts) {
  const s = pts.slice().sort((a, b) => a[0] - b[0]);
  const left = s.slice(0, 2).sort((a, b) => a[1] - b[1]);
  const right = s.slice(2, 4).sort((a, b) => a[1] - b[1]);
  return [left[0], right[0], right[1], left[1]]; // tl, tr, br, bl
}
// mean of prob map over pixels of a polygon (scanline fill)
function polyMeanProb(prob, pw, ph, poly) {
  const xs = poly.map(p => p[0]), ys = poly.map(p => p[1]);
  const x0 = Math.max(0, Math.floor(Math.min(...xs))), x1 = Math.min(pw - 1, Math.ceil(Math.max(...xs)));
  const y0 = Math.max(0, Math.floor(Math.min(...ys))), y1 = Math.min(ph - 1, Math.ceil(Math.max(...ys)));
  let sum = 0, cnt = 0;
  for (let y = y0; y <= y1; y++) {
    // scanline intersections
    const nodes = [];
    for (let i = 0; i < 4; i++) {
      const p1 = poly[i], p2 = poly[(i + 1) % 4];
      if ((p1[1] <= y + 0.5 && p2[1] > y + 0.5) || (p2[1] <= y + 0.5 && p1[1] > y + 0.5)) {
        nodes.push(p1[0] + (y + 0.5 - p1[1]) / (p2[1] - p1[1]) * (p2[0] - p1[0]));
      }
    }
    nodes.sort((a, b) => a - b);
    for (let k = 0; k + 1 < nodes.length; k += 2) {
      const xa = Math.max(x0, Math.ceil(nodes[k])), xb = Math.min(x1, Math.floor(nodes[k + 1]));
      for (let x = xa; x <= xb; x++) { sum += prob[y * pw + x]; cnt++; }
    }
  }
  return cnt ? sum / cnt : 0;
}
// perspective warp of a quad to an axis-aligned rect (bilinear, BORDER_REPLICATE)
function warpCrop(img, quad) {
  const w = Math.max(
    Math.hypot(quad[0][0] - quad[1][0], quad[0][1] - quad[1][1]),
    Math.hypot(quad[2][0] - quad[3][0], quad[2][1] - quad[3][1]));
  const h = Math.max(
    Math.hypot(quad[0][0] - quad[3][0], quad[0][1] - quad[3][1]),
    Math.hypot(quad[1][0] - quad[2][0], quad[1][1] - quad[2][1]));
  const dw = Math.max(1, Math.round(w)), dh = Math.max(1, Math.round(h));
  // homography dst->src: solve for 8 params with dst corners (0,0),(dw,0),(dw,dh),(0,dh)
  const dst = [[0, 0], [dw, 0], [dw, dh], [0, dh]];
  const A = [], b = [];
  for (let i = 0; i < 4; i++) {
    const [X, Y] = dst[i], [x, y] = quad[i];
    A.push([X, Y, 1, 0, 0, 0, -x * X, -x * Y]); b.push(x);
    A.push([0, 0, 0, X, Y, 1, -y * X, -y * Y]); b.push(y);
  }
  // Gaussian elimination 8x8
  for (let col = 0; col < 8; col++) {
    let piv = col;
    for (let r = col + 1; r < 8; r++) if (Math.abs(A[r][col]) > Math.abs(A[piv][col])) piv = r;
    [A[col], A[piv]] = [A[piv], A[col]]; [b[col], b[piv]] = [b[piv], b[col]];
    const d = A[col][col] || 1e-12;
    for (let r = 0; r < 8; r++) {
      if (r === col) continue;
      const f = A[r][col] / d;
      for (let c = col; c < 8; c++) A[r][c] -= f * A[col][c];
      b[r] -= f * b[col];
    }
  }
  const H = b.map((v, i) => v / (A[i][i] || 1e-12));
  const out = new Float32Array(dw * dh * 3);
  for (let y = 0; y < dh; y++) {
    for (let x = 0; x < dw; x++) {
      const wgt = H[6] * x + H[7] * y + 1;
      const sx = (H[0] * x + H[1] * y + H[2]) / wgt;
      const sy = (H[3] * x + H[4] * y + H[5]) / wgt;
      const px = sampleBilinear(img, sx, sy);
      const o = (y * dw + x) * 3;
      out[o] = px[0]; out[o + 1] = px[1]; out[o + 2] = px[2];
    }
  }
  let crop = { w: dw, h: dh, data: out };
  if (dh / dw >= 1.5) crop = rot90ccw(crop);
  return crop;
}

/* ---------- PP-OCR pipeline ---------- */
let ort = null; /* set by createEngine; pipeline fns below use it */
let MODELS = null;

function createEngine(ortModule, modelsDir) {
  ort = ortModule;
  MODELS = {
    det: path.join(modelsDir, 'PP-OCRv6_det_small.onnx'),
    cls: path.join(modelsDir, 'ch_ppocr_mobile_v2.0_cls_mobile.onnx'),
    rec: path.join(modelsDir, 'PP-OCRv6_rec_small.onnx'),
    keys: path.join(modelsDir, 'ppocr_keys_v1.json'),
  };
  let _sessions = null;
  let _sessionsPromise = null;
  let _loadMs = 0;
  async function createSessions() {
    if (_sessions) return _sessions;
    if (_sessionsPromise) return _sessionsPromise;
    const t0 = Date.now();
    _sessionsPromise = (async () => {
      const opts = { executionProviders: ['cpu'] };
      const det = await ort.InferenceSession.create(MODELS.det, opts);
      const cls = await ort.InferenceSession.create(MODELS.cls, opts);
      const rec = await ort.InferenceSession.create(MODELS.rec, opts);
      const keys = JSON.parse(fs.readFileSync(MODELS.keys, 'utf-8'));
      _sessions = { det, cls, rec, keys };
      _loadMs = Date.now() - t0;
      return _sessions;
    })();
    return _sessionsPromise;
  }
  async function recognize(pixels) {
    const sessions = await createSessions();
    const r = await ocrPixels(sessions, pixels);
    r.loadMs = _loadMs;
    return r;
  }
  async function warmup() { await createSessions(); return { ok: true, loadMs: _loadMs }; }
  function getState() { return { ready: !!_sessions, loadMs: _loadMs }; }
  return { createSessions, recognize, warmup, getState };
}

// det preprocess: limit_type=min, limit_side_len=736, round to /32, normalize
function detPreprocess(img) {
  let ratio = 1.0;
  if (Math.min(img.h, img.w) < 736) {
    ratio = img.h < img.w ? 736 / img.h : 736 / img.w;
  }
  let rh = Math.round((img.h * ratio) / 32) * 32;
  let rw = Math.round((img.w * ratio) / 32) * 32;
  rh = Math.max(32, rh); rw = Math.max(32, rw);
  const resized = resizeBilinear(img, rw, rh);
  const chw = normalizeCHW(resized);
  return { tensor: new ort.Tensor('float32', chw, [1, 3, rh, rw]), rw, rh };
}

// det post: DBPostProcess (thresh 0.3, dilation 2x2, box_thresh 0.5, unclip 1.6, min_size 3)
function detPostprocess(prob, pw, ph, destW, destH) {
  // dilate 2x2 (anchor bottom-right): out[y][x] = max(seg[y-1..y][x-1..x])
  const seg = new Uint8Array(pw * ph);
  for (let i = 0; i < pw * ph; i++) seg[i] = prob[i] > 0.3 ? 1 : 0;
  const dil = new Uint8Array(pw * ph);
  for (let y = 0; y < ph; y++) {
    for (let x = 0; x < pw; x++) {
      let v = 0;
      for (let dy = -1; dy <= 0; dy++) for (let dx = -1; dx <= 0; dx++) {
        const yy = y + dy, xx = x + dx;
        if (yy >= 0 && xx >= 0 && seg[yy * pw + xx]) { v = 1; break; }
      }
      dil[y * pw + x] = v;
    }
  }
  // union-find connected components (8-connectivity)
  const parent = new Int32Array(pw * ph).fill(-1);
  const find = (a) => {
    let r = a;
    while (parent[r] !== r) r = parent[r];
    while (parent[a] !== r) { const t = parent[a]; parent[a] = r; a = t; }
    return r;
  };
  const union = (a, b) => {
    const ra = find(a), rb = find(b);
    if (ra !== rb) parent[ra] = rb;
  };
  for (let y = 0; y < ph; y++) {
    for (let x = 0; x < pw; x++) {
      const i = y * pw + x;
      if (!dil[i]) continue;
      parent[i] = i;
      if (x > 0 && dil[i - 1]) union(i, i - 1);
      if (y > 0 && dil[i - pw]) union(i, i - pw);
      if (x > 0 && y > 0 && dil[i - pw - 1]) union(i, i - pw - 1);
      if (x < pw - 1 && y > 0 && dil[i - pw + 1]) union(i, i - pw + 1);
    }
  }
  const comps = new Map();
  for (let y = 0; y < ph; y++) {
    for (let x = 0; x < pw; x++) {
      const i = y * pw + x;
      if (!dil[i]) continue;
      const r = find(i);
      let c = comps.get(r);
      if (!c) { c = []; comps.set(r, c); }
      c.push([x, y]);
    }
  }
  const boxes = [], scores = [];
  let n = 0;
  for (const pts of comps.values()) {
    if (++n > 1000) break;
    if (pts.length < 3) continue;
    const hull = convexHull(pts);
    let rect = minAreaRect(hull);
    const w = Math.hypot(rect[0][0] - rect[1][0], rect[0][1] - rect[1][1]);
    const h = Math.hypot(rect[1][0] - rect[2][0], rect[1][1] - rect[2][1]);
    const sside = Math.min(w, h);
    if (sside < 3) continue;
    const score = polyMeanProb(prob, pw, ph, rect);
    if (score < 0.5) continue;
    // unclip: distance = area * 1.6 / perimeter (rectangle: expand each side by d)
    const area = w * h, per = 2 * (w + h);
    const d = area * 1.6 / per;
    const cx = (rect[0][0] + rect[2][0]) / 2, cy = (rect[0][1] + rect[2][1]) / 2;
    const ux = (rect[1][0] - rect[0][0]) / (w || 1), uy = (rect[1][1] - rect[0][1]) / (w || 1);
    const vx = (rect[3][0] - rect[0][0]) / (h || 1), vy = (rect[3][1] - rect[0][1]) / (h || 1);
    const nw = w + 2 * d, nh = h + 2 * d;
    const expand = (u, v) => [cx + ux * u + vx * v, cy + uy * u + vy * v];
    rect = [expand(-nw / 2, -nh / 2), expand(nw / 2, -nh / 2), expand(nw / 2, nh / 2), expand(-nw / 2, nh / 2)];
    const sside2 = Math.min(nw, nh);
    if (sside2 < 5) continue;
    // scale to dest size, round, clip
    const scaled = rect.map(([x, y]) => [
      Math.min(destW, Math.max(0, Math.round(x / pw * destW))),
      Math.min(destH, Math.max(0, Math.round(y / ph * destH)))]);
    const ordered = orderClockwise(scaled);
    const rw2 = Math.hypot(ordered[0][0] - ordered[1][0], ordered[0][1] - ordered[1][1]);
    const rh2 = Math.hypot(ordered[0][0] - ordered[3][0], ordered[0][1] - ordered[3][1]);
    if (Math.round(rw2) <= 3 || Math.round(rh2) <= 3) continue;
    boxes.push(ordered);
    scores.push(score);
  }
  // sorted_boxes: stable sort by y of first point, line groups dy>=10, then x
  const idx = boxes.map((_, i) => i).sort((a, b) => boxes[a][0][1] - boxes[b][0][1]);
  let lineId = 0;
  const lines = new Array(idx.length);
  for (let k = 0; k < idx.length; k++) {
    if (k > 0 && boxes[idx[k]][0][1] - boxes[idx[k - 1]][0][1] >= 10) lineId++;
    lines[k] = lineId;
  }
  const order = idx.map((v, k) => k).sort((a, b) => lines[a] - lines[b] || boxes[idx[a]][0][0] - boxes[idx[b]][0][0]);
  return { boxes: order.map(k => boxes[idx[k]]), scores: order.map(k => scores[idx[k]]) };
}

// cls: resize to (48,192) padded; returns crops rotated 180 where cls says so
async function runCls(session, crops) {
  if (!crops.length) return { crops, labels: [] };
  const order = crops.map((c, i) => i).sort((a, b) => crops[a].w / crops[a].h - crops[b].w / crops[b].h);
  const labels = new Array(crops.length);
  const out = crops.map(c => ({ ...c, data: c.data.slice() }));
  for (let b = 0; b < order.length; b += 6) {
    const batch = order.slice(b, b + 6);
    const tensors = [];
    for (const i of batch) {
      const c = crops[i];
      const ratio = c.w / c.h;
      const resizedW = ratio >= 192 / 48 ? 192 : Math.ceil(48 * ratio);
      const resized = resizeBilinear(c, resizedW, 48);
      const padded = new Float32Array(3 * 48 * 192);
      const chw = normalizeCHW(resized);
      for (let ch = 0; ch < 3; ch++) {
        for (let y = 0; y < 48; y++) {
          for (let x = 0; x < resizedW; x++) {
            padded[ch * 48 * 192 + y * 192 + x] = chw[ch * 48 * resizedW + y * resizedW + x];
          }
        }
      }
      tensors.push(padded);
    }
    const n = batch.length;
    const data = new Float32Array(n * 3 * 48 * 192);
    tensors.forEach((t, k) => data.set(t, k * 3 * 48 * 192));
    const res = await session.run({ x: new ort.Tensor('float32', data, [n, 3, 48, 192]) });
    const outName = Object.keys(res)[0];
    const probs = res[outName].data;
    for (let k = 0; k < n; k++) {
      // cls model output is ALREADY softmax probabilities (output name
      // 'save_infer_model/scale_0.tmp_1'); rapidocr's ClsPostProcess takes
      // argmax + raw value directly, no second softmax. (A second softmax
      // would cap the score at 0.731 and kill the 180-degree rotation path.)
      const p0 = probs[k * 2], p1 = probs[k * 2 + 1];
      const label = p1 > p0 ? '180' : '0';
      const score = p1 > p0 ? p1 : p0;
      labels[batch[k]] = { label, score };
      if (label === '180' && score > 0.9) out[batch[k]] = rotate180(crops[batch[k]]);
    }
  }
  return { crops: out, labels };
}

// rec: resize to height 48, batch sorted by ratio, CTC greedy decode
async function runRec(session, keys, crops) {
  if (!crops.length) return [];
  const order = crops.map((c, i) => i).sort((a, b) => crops[a].w / crops[a].h - crops[b].w / crops[b].h);
  const results = new Array(crops.length);
  for (let b = 0; b < order.length; b += 6) {
    const batch = order.slice(b, b + 6);
    let maxWh = 320 / 48;
    const ratios = batch.map(i => crops[i].w / crops[i].h);
    for (const r of ratios) if (r > maxWh) maxWh = r;
    const imgW = Math.floor(48 * maxWh);
    const tensors = [];
    for (let k = 0; k < batch.length; k++) {
      const c = crops[batch[k]];
      const ratio = ratios[k];
      const resizedW = ratio >= maxWh ? imgW : Math.ceil(48 * ratio);
      const resized = resizeBilinear(c, resizedW, 48);
      const padded = new Float32Array(3 * 48 * imgW);
      const chw = normalizeCHW(resized);
      for (let ch = 0; ch < 3; ch++) {
        for (let y = 0; y < 48; y++) {
          for (let x = 0; x < resizedW; x++) {
            padded[ch * 48 * imgW + y * imgW + x] = chw[ch * 48 * resizedW + y * resizedW + x];
          }
        }
      }
      tensors.push(padded);
    }
    const n = batch.length;
    const data = new Float32Array(n * 3 * 48 * imgW);
    tensors.forEach((t, k) => data.set(t, k * 3 * 48 * imgW));
    const res = await session.run({ x: new ort.Tensor('float32', data, [n, 3, 48, imgW]) });
    const outName = Object.keys(res)[0];
    const out = res[outName];
    const [bn, T, C] = out.dims;
    const arr = out.data;
    for (let k = 0; k < bn; k++) {
      // greedy argmax per timestep
      const idxs = [];
      const probs = [];
      for (let t = 0; t < T; t++) {
        let best = 0, bestV = -Infinity;
        for (let c = 0; c < C; c++) {
          const v = arr[(k * T + t) * C + c];
          if (v > bestV) { bestV = v; best = c; }
        }
        idxs.push(best); probs.push(bestV);
      }
      // CTC decode: remove consecutive duplicates, remove blank(0); 18709 -> ' '
      let text = '';
      let confSum = 0, confCnt = 0;
      for (let t = 0; t < T; t++) {
        const c = idxs[t];
        if (c !== 0 && (t === 0 || idxs[t - 1] !== c)) {
          text += c === 18709 ? ' ' : (keys[c - 1] || '');
          confSum += probs[t]; confCnt++;
        }
      }
      results[batch[k]] = { text, score: confCnt ? confSum / confCnt : 0 };
    }
  }
  return results;
}

/* ---------- row grouping: cells -> logical rows (skew-corrected) ----------
 * det emits one box per table cell. Two jobs here: (1) restore reading order
 * on skewed images (sorted_boxes groups on raw first-point y; a 1.5-degree
 * skew drifts ~30px across a 1168px-wide table, wider than the 10px line
 * threshold, so bk02 header cells and row cells interleave); (2) merge the
 * cells of one visual row into a single line, so downstream per-line parsers
 * (parseOcrBillLines: date+amount must share a line) see rows, not cells.
 * Skew is estimated as the median top-edge angle of wide boxes (|angle|<=6
 * deg, >=2 boxes, else 0). Rows cluster on y' = cy - tan(angle)*cx with a
 * tolerance of max(10, 0.5*median box height). Cells inside a row sort by
 * centre-x and join with a single space. */
function groupRows(cellLines) {
  const items = cellLines
    .filter((l) => l && String(l.text || '').trim())
    .map((l) => {
      const b = l.box;
      const cx = (b[0][0] + b[1][0] + b[2][0] + b[3][0]) / 4;
      const cy = (b[0][1] + b[1][1] + b[2][1] + b[3][1]) / 4;
      const wTop = Math.hypot(b[1][0] - b[0][0], b[1][1] - b[0][1]);
      const wBot = Math.hypot(b[2][0] - b[3][0], b[2][1] - b[3][1]);
      const hLeft = Math.hypot(b[3][0] - b[0][0], b[3][1] - b[0][1]);
      const hRight = Math.hypot(b[2][0] - b[1][0], b[2][1] - b[1][1]);
      const ang = Math.atan2(b[1][1] - b[0][1], b[1][0] - b[0][0]) * 180 / Math.PI;
      return { l, cx, cy, w: (wTop + wBot) / 2, h: (hLeft + hRight) / 2, ang };
    });
  if (!items.length) return { lines: [], deskewDeg: 0 };
  const angles = items.filter((it) => it.w >= 40 && it.h >= 8 && Math.abs(it.ang) <= 6)
    .map((it) => it.ang).sort((a, b) => a - b);
  let deskewDeg = 0;
  if (angles.length >= 2) {
    const med = angles[Math.floor(angles.length / 2)];
    if (Math.abs(med) >= 0.3) deskewDeg = med;
  }
  const tan = Math.tan(deskewDeg * Math.PI / 180);
  items.forEach((it) => { it.yAdj = it.cy - tan * it.cx; });
  const heights = items.map((it) => it.h).sort((a, b) => a - b);
  const medH = heights[Math.floor(heights.length / 2)] || 20;
  const tol = Math.max(10, 0.5 * medH);
  items.sort((a, b) => a.yAdj - b.yAdj);
  const rows = [];
  items.forEach((it) => {
    const last = rows[rows.length - 1];
    if (last && Math.abs(it.yAdj - last.meanY) <= tol) {
      last.items.push(it);
      last.meanY = last.items.reduce((s, x) => s + x.yAdj, 0) / last.items.length;
    } else {
      rows.push({ items: [it], meanY: it.yAdj });
    }
  });
  const lines = rows.map((r) => {
    const cells = r.items.slice().sort((a, b) => a.cx - b.cx);
    const xs = cells.flatMap((c) => c.l.box.map((p) => p[0]));
    const ys = cells.flatMap((c) => c.l.box.map((p) => p[1]));
    const minX = Math.min(...xs), maxX = Math.max(...xs);
    const minY = Math.min(...ys), maxY = Math.max(...ys);
    const conf = cells.reduce((s, c) => s + (c.l.recScore || 0), 0) / cells.length;
    return {
      text: cells.map((c) => c.l.text).join(' '),
      confidence: Math.round(conf * 100),
      box: [[minX, minY], [maxX, minY], [maxX, maxY], [minX, maxY]],
      cells: cells.length,
    };
  });
  return { lines, deskewDeg: +deskewDeg.toFixed(2) };
}

async function ocrPixels(sessions, pixels) {
  const t0 = Date.now();
  if (!pixels || !pixels.w || !pixels.h || !pixels.rgba || pixels.rgba.length < pixels.w * pixels.h * 4) {
    throw new Error('ocrPixels: bad pixels (need {w,h,rgba})');
  }
  const img = rgbaToRgb(pixels);
  const tDet0 = Date.now();
  const { tensor, rw, rh } = detPreprocess(img);
  const detRes = await sessions.det.run({ x: tensor });
  const detOut = detRes[Object.keys(detRes)[0]];
  const [ , , ph, pw ] = detOut.dims;
  const prob = detOut.data;
  const tDet1 = Date.now();
  const { boxes, scores } = detPostprocess(prob, pw, ph, img.w, img.h);
  const tDet2 = Date.now();
  const crops = boxes.map(b => warpCrop(img, b));
  const tCrop = Date.now();
  const { crops: crops2, labels } = await runCls(sessions.cls, crops);
  const tCls = Date.now();
  const recs = await runRec(sessions.rec, sessions.keys, crops2);
  const tRec = Date.now();
  const cellLines = boxes.map((b, i) => ({
    box: b.map(p => p.map(v => Math.round(v))),
    score: +scores[i].toFixed(3),
    cls: labels[i],
    text: recs[i].text,
    recScore: +recs[i].score.toFixed(3),
  }));
  const grouped = groupRows(cellLines);
  return {
    lines: grouped.lines,
    cells: cellLines.filter((l) => String(l.text || '').trim()).length,
    deskewDeg: grouped.deskewDeg,
    timing: {
      totalMs: Date.now() - t0,
      detInferMs: tDet1 - tDet0, detPostMs: tDet2 - tDet1,
      cropMs: tCrop - tDet2, clsMs: tCls - tCrop, recMs: tRec - tCls,
    },
  };
}

module.exports = { createEngine, groupRows, ocrPixels };
