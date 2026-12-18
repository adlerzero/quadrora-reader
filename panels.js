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
  if (bg === null) return [];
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
  if (!(out.length >= 2 && out.length <= 14 && out.reduce((s, p) => s + area(p), 0) > .57)) return [];
  if (raw) return out;

  const tol = tolerance(gray, bg);
  if (confidence(gray, W, H, out, bg, tol) < threshold) return [];
  return out.map(p => trim(gray, W, H, p, bg, tol));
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
  const c = new OffscreenCanvas(W, H), g = c.getContext('2d', { willReadFrequently: true });
  g.imageSmoothingQuality = 'high';
  g.drawImage(img, 0, 0, W, H);
  const rgba = g.getImageData(0, 0, W, H).data, gray = new Uint8Array(W * H);
  for (let i = 0, j = 0; j < gray.length; i += 4, j++) gray[j] = (rgba[i] * 11 + rgba[i + 1] * 16 + rgba[i + 2] * 5) >> 5;   // qGray, como no app
  return detect(gray, W, H, options);
}
