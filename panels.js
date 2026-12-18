import {ruled} from './rules.js';
// Detecção de quadros do Quadrora, portada de vision.gutters e framing.plan (app de Windows).
// Diferença: o fundo é medido na borda da página, então sarjetas pretas ou coloridas também
// funcionam (o app de Windows supõe papel branco).
// Entrada: tons de cinza (Uint8Array, W×H). Saída: caixas [x, y, w, h] de 0 a 1 na ordem de
// leitura. Lista vazia quando a página deve ser lida inteira.

const area = a => a[2] * a[3];
const overlap = (a, b) => Math.max(0, Math.min(a[0] + a[2], b[0] + b[2]) - Math.max(a[0], b[0]))
  * Math.max(0, Math.min(a[1] + a[3], b[1] + b[3]) - Math.max(a[1], b[1]));

// Cor dominante da borda da página. null quando a borda não é uniforme (arte sangrando).
export function background(gray, W, H) {
  const b = Math.max(4, Math.round(.015 * W)), hist = new Uint32Array(256);
  let n = 0;
  const add = i => { hist[gray[i]]++; n++; };
  for (let y = 0; y < H; y++) {
    const edge = y < b || y >= H - b;
    for (let x = 0; x < W; x++) if (edge || x < b || x >= W - b) add(y * W + x);
  }
  let level = 0;
  for (let v = 1; v < 256; v++) if (hist[v] > hist[level]) level = v;
  let near = 0;
  for (let v = Math.max(0, level - 24); v <= Math.min(255, level + 24); v++) near += hist[v];
  return near >= .6 * n ? level : null;
}

export function detect(gray, W, H, { rtl = false, threshold = .72, raw = false } = {}) {
  if (W > H * 1.15 || H > 2400) return [];              // página dupla ou tira longa: inteira
  const bg = background(gray, W, H);
  if (bg === null) return ruled(gray,W,H,rtl);
  const ink = new Uint8Array(W * H);
  for (let i = 0; i < ink.length; i++) ink[i] = Math.abs(gray[i] - bg) > 38 ? 1 : 0;   // 255 - 217 no app
  const out = [];

  // Densidade de tinta por linha (axis 1) ou por coluna (axis 0) dentro do retângulo.
  function density(x, y, r, b, axis) {
    const n = axis ? b - y : r - x, d = new Float64Array(n);
    for (let yy = y; yy < b; yy++) {
      const row = yy * W;
      for (let xx = x; xx < r; xx++) if (ink[row + xx]) d[axis ? yy - y : xx - x]++;
    }
    const len = axis ? r - x : b - y;
    for (let i = 0; i < n; i++) d[i] /= len;
    return d;
  }
  const mean = (a, s = 0, e = a.length) => { let t = 0; for (let i = s; i < e; i++) t += a[i]; return e > s ? t / (e - s) : 0; };
  const max = (a, s, e) => { let m = 0; for (let i = Math.max(0, s); i < Math.min(a.length, e); i++) m = Math.max(m, a[i]); return m; };

  // Mais de uma linha de 5 px no meio da sarjeta toda coberta de tinta = arte atravessando.
  // As pontas (6%) ficam de fora: ali passam as linhas da moldura da página, não arte.
  function bridged(x, y, r, b, axis, mid) {
    let full = 0;
    const ey = Math.round((b - y) * .06), ex = Math.round((r - x) * .06);
    if (axis === 0) {
      for (let yy = y + ey; yy < b - ey; yy++) { let all = true; for (let k = -2; k <= 2; k++) if (!ink[yy * W + x + mid + k]) { all = false; break; } if (all && ++full > 1) return true; }
    } else {
      for (let xx = x + ex; xx < r - ex; xx++) { let all = true; for (let k = -2; k <= 2; k++) if (!ink[(y + mid + k) * W + xx]) { all = false; break; } if (all && ++full > 1) return true; }
    }
    return false;
  }

  function split(x, y, r, b, depth) {
    const h = b - y, w = r - x;
    if (depth < 7) {
      for (const [axis, n, minimum] of [[1, h, Math.trunc(.128 * H)], [0, w, 137]]) {
        if (n < minimum * 2) continue;
        const d = density(x, y, r, b, axis);
        const options = [];
        let a = -1;
        for (let i = 0; i <= n; i++) {
          const blank = i < n && d[i] < .054;
          if (blank && a < 0) a = i;
          if (!blank && a >= 0) {
            const z = i, mid = Math.trunc((a + z) / 2);
            const left = max(d, a - 18, a), right = max(d, z, z + 18);
            if (z - a >= 3 && Math.min(mid, n - mid) >= minimum && Math.min(left, right) >= .19
              && d[mid] <= .012 && !bridged(x, y, r, b, axis, mid)
              && mean(d, 0, mid) >= .093 && mean(d, mid) >= .093)
              options.push([Math.min(z - a, 16) + Math.min(left, right) * 5, mid]);
            a = -1;
          }
        }
        if (!options.length) continue;
        const v = options.reduce((p, q) => (q[0] > p[0] || (q[0] === p[0] && q[1] > p[1]) ? q : p))[1];
        const parts = axis ? [[x, y, r, y + v], [x, y + v, r, b]] : [[x, y, x + v, b], [x + v, y, r, b]];
        if (!axis && rtl) parts.reverse();
        for (const p of parts) split(...p, depth + 1);
        return;
      }
    }
    const rows = density(x, y, r, b, 1), cols = density(x, y, r, b, 0);
    const ri = [], ci = [];
    rows.forEach((v, i) => v > .035 && ri.push(i));
    cols.forEach((v, i) => v > .035 && ci.push(i));
    if (ri.length < .09 * H || ci.length < .12 * W) return;
    const l = x + ci[0], t = y + ri[0], rr = x + ci.at(-1) + 1, bb = y + ri.at(-1) + 1;
    const pad = .009, L = Math.max(0, l / W - pad), T = Math.max(0, t / H - pad);
    out.push([L, T, Math.min(1, rr / W + pad) - L, Math.min(1, bb / H + pad) - T]);
  }
  split(0, 0, W, H, 0);
  let valid = out.length >= 2 && out.length <= 14 && out.reduce((s, p) => s + area(p), 0) > .57;
  if (valid && raw) return out;
  const tol = tolerance(gray, bg);
  valid = valid && confidence(gray, W, H, out, bg, tol) >= threshold;
  const shapes = polygons(gray, W, H, bg, rtl);
  // Sarjeta inclinada: o polígono vence, a não ser que junte quadros que o corte reto separou.
  if (shapes.some(p => p.slanted) && (!valid || shapes.length >= out.length)) return shapes;
  if (valid) return out.map(p => trim(gray, W, H, p, bg, tol));
  return shapes.length ? shapes : ruled(gray,W,H,rtl);
}

// Quadros de qualquer formato convexo: a sarjeta é o fundo ligado à borda da página; cada
// mancha que sobra é um quadro. Devolve caixas [x, y, w, h] com .poly = [[x, y], ...] (0 a 1,
// sentido horário) e .slanted quando o polígono não é um retângulo alinhado. Lista vazia na dúvida.
export function polygons(gray, W, H, bg, rtl = false) {
  const N = W * H, free = new Uint8Array(N);
  for (let i = 0; i < N; i++) free[i] = Math.abs(gray[i] - bg) <= 38 ? 1 : 0;
  // Erosão 3×3: falhas de 1 px na moldura não deixam a sarjeta vazar para dentro do quadro.
  const tmp = new Uint8Array(N), gut = new Uint8Array(N), R = 1;
  for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {
    let ok = 1;
    for (let k = -R; k <= R && ok; k++) { const xx = x + k; if (xx >= 0 && xx < W && !free[y * W + xx]) ok = 0; }
    tmp[y * W + x] = ok;
  }
  for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {
    let ok = 1;
    for (let k = -R; k <= R && ok; k++) { const yy = y + k; if (yy >= 0 && yy < H && !tmp[yy * W + x]) ok = 0; }
    gut[y * W + x] = ok;
  }
  // Sarjeta = fundo erodido alcançável a partir da borda.
  const outside = new Uint8Array(N), stack = new Int32Array(N);
  let sp = 0;
  const seed = i => { if (gut[i] && !outside[i]) { outside[i] = 1; stack[sp++] = i; } };
  for (let x = 0; x < W; x++) { seed(x); seed((H - 1) * W + x); }
  for (let y = 0; y < H; y++) { seed(y * W); seed(y * W + W - 1); }
  while (sp) {
    const i = stack[--sp], x = i % W;
    if (x > 0) seed(i - 1);
    if (x < W - 1) seed(i + 1);
    if (i >= W) seed(i - W);
    if (i < N - W) seed(i + W);
  }
  // Manchas: componentes 4-conexos do que não é sarjeta. Guarda o contorno por linha.
  const label = new Int32Array(N), blobs = [];
  for (let s = 0; s < N; s++) {
    if (outside[s] || label[s]) continue;
    const id = blobs.length + 1, rows = new Map();
    let n = 0, l = W, t = H, r = 0, b = 0, sum = 0, sq = 0, edges = 0;
    label[s] = id; stack[sp++] = s;
    while (sp) {
      const i = stack[--sp], x = i % W, y = (i - x) / W;
      n++; sum += gray[i]; sq += gray[i] * gray[i];
      if ((x < W - 1 && Math.abs(gray[i] - gray[i + 1]) > 20) || (y < H - 1 && Math.abs(gray[i] - gray[i + W]) > 20)) edges++;
      const e = rows.get(y);
      if (e) { if (x < e[0]) e[0] = x; if (x > e[1]) e[1] = x; } else rows.set(y, [x, x]);
      if (x < l) l = x; if (x > r) r = x; if (y < t) t = y; if (y > b) b = y;
      const push = j => { if (!outside[j] && !label[j]) { label[j] = id; stack[sp++] = j; } };
      if (x > 0) push(i - 1);
      if (x < W - 1) push(i + 1);
      if (y > 0) push(i - W);
      if (y < H - 1) push(i + W);
    }
    blobs.push({ n, rows, l, t, r: r + 1, b: b + 1, flat: Math.sqrt(Math.max(0, sq / n - (sum / n) ** 2)) < 12 || edges < .05 * n });
  }
  const page = N;
  let small = 0;
  let parts = [];
  for (const o of blobs) {
    if (o.n < .012 * page) { small += o.n; continue; }   // número de página, legenda solta
    if (o.flat) continue;                                // faixa lisa (cabeçalho, sombra do scan): não é quadro
    const pts = [];
    for (const [y, [x0, x1]] of o.rows) pts.push([x0, y], [x1 + 1, y], [x0, y + 1], [x1 + 1, y + 1]);
    parts.push({ n: o.n, hull: hull(pts), box: [o.l, o.t, o.r, o.b] });
  }
  if (small > .08 * page) return [];
  // Um quadro partido por uma sombra que encostou na sarjeta: fecha os pedaços sobrepostos.
  for (let merged = true; merged;) {
    merged = false;
    for (let i = 0; i < parts.length && !merged; i++) for (let j = i + 1; j < parts.length && !merged; j++) {
      const A = parts[i], B = parts[j];
      if (A.box[2] <= B.box[0] || B.box[2] <= A.box[0] || A.box[3] <= B.box[1] || B.box[3] <= A.box[1]) continue;
      const common = clipArea(A.hull, B.hull);
      if (common > .15 * Math.min(polyArea(A.hull), polyArea(B.hull))) {
        parts[i] = { n: A.n + B.n, hull: hull([...A.hull, ...B.hull]),
          box: [Math.min(A.box[0], B.box[0]), Math.min(A.box[1], B.box[1]), Math.max(A.box[2], B.box[2]), Math.max(A.box[3], B.box[3])] };
        parts.splice(j, 1);
        merged = true;
      }
    }
  }
  if (parts.length < 2 || parts.length > 14) return [];
  let covered = 0;
  for (const p of parts) {
    const a = polyArea(p.hull);
    if (p.n < .86 * a) return [];                        // mancha irregular: arte sem moldura, não quadro
    covered += a;
  }
  if (covered < .5 * page) return [];
  const shapes = [];
  for (const p of parts) {
    // Quadro tem lados retos: triângulo a hexágono. Precisar de mais vértices = mancha de arte (capa, splash).
    const a = polyArea(p.hull);
    let poly = null;
    for (let k = 3; k <= 6 && !poly; k++) { const q = simplify(p.hull, k, true); if (polyArea(q) >= .97 * a) poly = q; }
    if (!poly) return [];
    shapes.push(poly);
  }
  const boxes = shapes.map(shape => {
    const poly = shape.map(([x, y]) => [x / W, y / H]);
    const xs = poly.map(q => q[0]), ys = poly.map(q => q[1]);
    const box = [Math.min(...xs), Math.min(...ys), 0, 0];
    box[2] = Math.max(...xs) - box[0]; box[3] = Math.max(...ys) - box[1];
    box.poly = grow(poly, .006);
    box.slanted = polyArea(poly) < .93 * box[2] * box[3];
    return box;
  });
  return order(boxes, rtl);
}

// Ordem de leitura: faixas de cima para baixo, cada uma da esquerda para a direita (ou o contrário).
function order(boxes, rtl) {
  const out = [];
  let pending = boxes.slice().sort((a, b) => a[1] - b[1]);
  while (pending.length) {
    const a = pending[0], row = pending.filter(b => b[1] - a[1] < .35 * Math.min(a[3], b[3]));
    row.sort((p, q) => rtl ? (q[0] + q[2] / 2) - (p[0] + p[2] / 2) : (p[0] + p[2] / 2) - (q[0] + q[2] / 2));
    out.push(...row);
    pending = pending.filter(b => !row.includes(b));
  }
  return out;
}

// Envoltória convexa (cadeia monótona), sentido horário na tela.
function hull(pts) {
  pts = pts.slice().sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const cross = (o, a, b) => (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0]);
  const lower = [], upper = [];
  for (const p of pts) { while (lower.length >= 2 && cross(lower.at(-2), lower.at(-1), p) <= 0) lower.pop(); lower.push(p); }
  for (let i = pts.length - 1; i >= 0; i--) { const p = pts[i]; while (upper.length >= 2 && cross(upper.at(-2), upper.at(-1), p) <= 0) upper.pop(); upper.push(p); }
  return lower.slice(0, -1).concat(upper.slice(0, -1)).reverse();
}
function polyArea(p) {
  let s = 0;
  for (let i = 0; i < p.length; i++) { const a = p[i], b = p[(i + 1) % p.length]; s += a[0] * b[1] - b[0] * a[1]; }
  return Math.abs(s) / 2;
}
// Área comum de dois polígonos convexos (Sutherland–Hodgman).
function clipArea(subject, clip) {
  const sign = Math.sign(signed(clip));
  let out = subject;
  for (let i = 0; i < clip.length && out.length; i++) {
    const a = clip[i], b = clip[(i + 1) % clip.length], input = out;
    const side = p => sign * ((b[0] - a[0]) * (p[1] - a[1]) - (b[1] - a[1]) * (p[0] - a[0]));
    out = [];
    for (let k = 0; k < input.length; k++) {
      const p = input[k], q = input[(k + 1) % input.length], sp = side(p), sq = side(q);
      if (sp >= 0) out.push(p);
      if ((sp >= 0) !== (sq >= 0)) { const t = sp / (sp - sq); out.push([p[0] + t * (q[0] - p[0]), p[1] + t * (q[1] - p[1])]); }
    }
  }
  return out.length > 2 ? polyArea(out) : 0;
}
function signed(p) { let s = 0; for (let i = 0; i < p.length; i++) { const a = p[i], b = p[(i + 1) % p.length]; s += a[0] * b[1] - b[0] * a[1]; } return s / 2; }
// Reduz a até `max` vértices tirando o que menos muda a forma (Visvalingam). Os cantos cortados
// são pequenos; grow() devolve essa margem.
function simplify(p, max, exact = false) {
  p = p.slice();
  const tri = (a, b, c) => Math.abs((b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0])) / 2;
  while (p.length > 3) {
    let k = -1, best = Infinity;
    for (let i = 0; i < p.length; i++) { const v = tri(p[(i + p.length - 1) % p.length], p[i], p[(i + 1) % p.length]); if (v < best) { best = v; k = i; } }
    if (p.length <= max && (exact || best > 40)) break;              // 40 px²: menos que isso é ruído do contorno
    p.splice(k, 1);
  }
  return p;
}
function grow(poly, pad) {
  const cx = poly.reduce((s, q) => s + q[0], 0) / poly.length, cy = poly.reduce((s, q) => s + q[1], 0) / poly.length;
  return poly.map(([x, y]) => { const d = Math.hypot(x - cx, y - cy) || 1; return [Math.min(1, Math.max(0, x + (x - cx) / d * pad)), Math.min(1, Math.max(0, y + (y - cy) / d * pad))]; });
}

// Quanto um pixel pode variar e ainda ser sarjeta (ruído do scan, papel amarelado).
function tolerance(gray, bg) {
  const devs = new Uint32Array(41);
  let n = 0;
  for (const v of gray) { const d = Math.abs(v - bg); if (d <= 40) { devs[d]++; n++; } }
  let acc = 0, noise = 0;
  for (let k = 0; k < devs.length; k++) { acc += devs[k]; if (acc >= n / 2) { noise = k; break; } }
  return Math.min(70, Math.max(10, 3 * noise));
}

// 0 a 1. Produto: um único sinal ruim basta para derrubar a nota (mesma regra do app).
function confidence(gray, W, H, panels, bg, tol) {
  const total = panels.reduce((s, p) => s + area(p), 0);
  let cross = 0;
  panels.forEach((a, i) => panels.slice(i + 1).forEach(b => { cross += overlap(a, b); }));
  const coverage = Math.min(1, total / .70);
  const disjoint = Math.max(0, 1 - 4 * cross / Math.max(total, 1e-9));
  const size = Math.min(1, Math.min(...panels.map(p => Math.min(p[2] / .12, p[3] / .08))));
  const inside = new Uint8Array(W * H);
  for (const [x, y, w, h] of panels)
    for (let yy = Math.trunc(y * H); yy < Math.min(H, Math.ceil((y + h) * H)); yy++)
      inside.fill(1, yy * W + Math.trunc(x * W), yy * W + Math.min(W, Math.ceil((x + w) * W)));
  let out = 0, clean = 0;
  for (let i = 0; i < inside.length; i++) if (!inside[i]) { out++; if (Math.abs(gray[i] - bg) <= tol) clean++; }
  const gutter = out ? clean / out : 0;
  return coverage * disjoint * size * (.35 + .65 * gutter);
}

// Apara a sarjeta que sobrou nas quatro bordas do quadro, até a primeira linha com arte.
function trim(gray, W, H, box, bg, tol, limit = .12, clean = .985) {
  const l = Math.round(box[0] * W), t = Math.round(box[1] * H);
  const r = Math.round((box[0] + box[2]) * W), b = Math.round((box[1] + box[3]) * H);
  if (Math.min(r - l, b - t) < 16) return box;
  const g = i => Math.abs(gray[i] - bg) <= tol;
  const row = yy => { let c = 0; for (let xx = l; xx < r; xx++) if (g(yy * W + xx)) c++; return c / (r - l); };
  const col = xx => { let c = 0; for (let yy = t; yy < b; yy++) if (g(yy * W + xx)) c++; return c / (b - t); };
  const run = (get, from, dir, size) => {
    const stop = Math.trunc(size * limit);
    for (let k = 0; k <= stop; k++) if (get(from + dir * k) < clean) return k;
    return 0;                                            // tudo igual ao fundo até o limite: é arte, não sarjeta
  };
  const top = run(row, t, 1, b - t), bottom = run(row, b - 1, -1, b - t);
  const left = run(col, l, 1, r - l), right = run(col, r - 1, -1, r - l);
  const nl = l + left, nt = t + top, nr = r - right, nb = b - bottom;
  return [nl / W, nt / H, (nr - nl) / W, (nb - nt) / H];
}

// Lê uma imagem (blob URL) em 840 px de largura e devolve os quadros.
export async function panelsOf(url, options) {
  const img = new Image();
  img.src = url;
  await img.decode();
  const W = 840, H = Math.round(840 * img.naturalHeight / img.naturalWidth);
  if (H > 2400) return [];
  const c = typeof OffscreenCanvas==='function'?new OffscreenCanvas(W,H):Object.assign(document.createElement('canvas'),{width:W,height:H});
  const g=c.getContext('2d',{willReadFrequently:true});
  g.imageSmoothingQuality = 'high';
  g.drawImage(img, 0, 0, W, H);
  const rgba = g.getImageData(0, 0, W, H).data, gray = new Uint8Array(W * H);
  for (let i = 0, j = 0; j < gray.length; i += 4, j++) gray[j] = (rgba[i] * 11 + rgba[i + 1] * 16 + rgba[i + 2] * 5) >> 5;   // qGray, como no app
  return detect(gray, W, H, options);
}
