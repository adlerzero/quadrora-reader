// PDFs de scan (uma imagem JPEG por página) lidos por trechos: baixa o índice do arquivo,
// a lista de páginas e, para cada página aberta, só o JPEG dela. Qualquer estrutura diferente
// lança erro, e o leitor usa o pdf.js com o arquivo inteiro.

const text = bytes => { let s = ''; for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode(...bytes.subarray(i, i + 8192)); return s; };

// Leitor mínimo de objetos PDF: dicionários, arrays, nomes, números, referências e strings.
function parse(src, start = 0) {
  let i = start;
  const ws = () => { for (;;) { while (/\s/.test(src[i] || '')) i++; if (src[i] === '%') { while (i < src.length && src[i] !== '\n' && src[i] !== '\r') i++; } else return; } };
  function value() {
    ws();
    const c = src[i];
    if (c === '<' && src[i + 1] === '<') {
      i += 2; const d = {};
      for (;;) { ws(); if (src[i] === '>' && src[i + 1] === '>') { i += 2; return d; } if (src[i] !== '/') throw new Error('dicionário'); const k = value().name; d[k] = value(); }
    }
    if (c === '[') { i++; const a = []; for (;;) { ws(); if (src[i] === ']') { i++; return a; } a.push(value()); } }
    if (c === '/') { i++; let n = ''; while (i < src.length && !/[\s/<>\[\]()%{}]/.test(src[i])) n += src[i++]; return { name: n }; }
    if (c === '(') { let depth = 0; do { if (src[i] === '\\') i++; else if (src[i] === '(') depth++; else if (src[i] === ')') depth--; i++; } while (depth && i < src.length); return { string: true }; }
    if (c === '<') { while (src[i] !== '>') i++; i++; return { string: true }; }
    const m = /^[+-]?(\d+\.?\d*|\.\d+)/.exec(src.slice(i, i + 32));
    if (m) {
      i += m[0].length;
      const r = /^\s+(\d+)\s+R(?![A-Za-z])/.exec(src.slice(i, i + 24));
      if (r && Number.isInteger(+m[0])) { i += r[0].length; return { ref: +m[0] }; }
      return +m[0];
    }
    const w = /^(true|false|null)/.exec(src.slice(i, i + 5));
    if (w) { i += w[0].length; return w[0] === 'null' ? null : w[0] === 'true'; }
    throw new Error('valor inesperado');
  }
  const v = value();
  return { value: v, end: i };
}

export async function openScan(range, size) {
  const tail = await range(Math.max(0, size - 2048), size);
  const sx = /startxref\s+(\d+)/g; let m, start = -1;
  const t = text(tail);
  while ((m = sx.exec(t))) start = +m[1];
  if (start < 0 || size - start > 8 << 20) throw new Error('sem índice simples');
  const xref = text(await range(start, size));
  if (!xref.startsWith('xref')) throw new Error('índice comprimido');
  const offsets = new Map();
  const head = /\s*(\d+)\s+(\d+)[ \t]*\r?\n/y, entry = /\s*(\d{10})\s+(\d{5})\s+([nf])/y;
  let pos = 4;
  for (;;) {
    head.lastIndex = pos;
    const h = head.exec(xref);
    if (!h) break;
    pos = head.lastIndex;
    for (let k = 0, first = +h[1]; k < +h[2]; k++) {
      entry.lastIndex = pos;
      const e = entry.exec(xref);
      if (!e) throw new Error('índice ilegível');
      pos = entry.lastIndex;
      if (e[3] === 'n') offsets.set(first + k, +e[1]);
    }
  }
  const trailer = parse(xref, xref.indexOf('<<', xref.indexOf('trailer'))).value;
  if (trailer.Prev || trailer.XRefStm) throw new Error('índice incremental');

  const cache = new Map();
  async function object(n, window = 4096) {
    if (cache.has(n)) return cache.get(n);
    const at = offsets.get(n);
    if (at === undefined) throw new Error('objeto ausente ' + n);
    for (let size2 = window; size2 <= 1 << 20; size2 *= 4) {
      const raw = await range(at, Math.min(size, at + size2));
      const s = text(raw);
      const h = /^\s*(\d+)\s+(\d+)\s+obj/.exec(s);
      if (!h || +h[1] !== n) throw new Error('deslocamento errado');
      try {
        const { value, end } = parse(s, h[0].length);
        const after = /^\s*stream(\r\n|\n|\r)/.exec(s.slice(end, end + 16));
        const result = { value, stream: after ? at + end + after[0].length : null };
        cache.set(n, result);
        return result;
      } catch (e) { if (at + size2 >= size) throw e; }        // objeto maior que a janela: lê mais
    }
    throw new Error('objeto grande demais');
  }
  const resolve = async v => (v && v.ref !== undefined ? (await object(v.ref)).value : v);

  const catalog = await resolve(trailer.Root);
  const pages = (await object(catalog.Pages.ref, 64 << 10)).value;
  const kids = await resolve(pages.Kids);
  if (!Array.isArray(kids) || kids.length !== pages.Count || kids.some(k => k.ref === undefined)) throw new Error('árvore de páginas aninhada');

  async function image(i) {
    const page = await resolve(kids[i]);
    if (page.Type?.name !== 'Page' || (page.Rotate && page.Rotate % 360)) throw new Error('página especial');
    const res = await resolve(page.Resources);
    const xo = await resolve(res?.XObject);
    const names = xo ? Object.keys(xo) : [];
    if (names.length !== 1 || xo[names[0]].ref === undefined) throw new Error('página sem imagem única');
    const img = await object(xo[names[0]].ref);
    const d = img.value, filter = Array.isArray(d.Filter) ? d.Filter.map(f => f.name) : [d.Filter?.name];
    if (d.Subtype?.name !== 'Image' || filter.join() !== 'DCTDecode' || d.SMask || d.Decode || img.stream === null) throw new Error('imagem não é JPEG simples');
    const length = await resolve(d.Length);
    return { start: img.stream, length };
  }

  await image(0);                                              // confere a estrutura antes de aceitar
  return {
    count: kids.length,
    page: async i => {
      const { start: s, length } = await image(i);
      const jpeg = await range(s, s + length);
      return URL.createObjectURL(new Blob([jpeg], { type: 'image/jpeg' }));
    },
    close() { cache.clear(); },
  };
}
