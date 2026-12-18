import {Cloud,identity} from './cloud.js';
import { panelsOf } from './panels.js';
import { openScan } from './pdfscan.js';
// Quadrora · leitor web: lê HQs da pasta Quadrora do OneDrive ou do computador.
const CONFIG = {
  clientId: '4b09a7c6-ea18-461a-9ef4-ae4d8cf49654',      // ID público do app no Microsoft Entra
  authority: 'https://login.microsoftonline.com/common',
  redirectUri: 'https://adlerzero.github.io/quadrora-reader/',
};
const SCOPES = ['Files.ReadWrite'];
const ROOT = 'Quadrora';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const BOOKS = /\.(cbz|zip|cbr|rar|cb7|7z|cbt|tar|pdf)$/i;
const IMAGES = /\.(jpe?g|png|webp|gif|avif|bmp)$/i;
const $ = id => document.getElementById(id);
const collator = new Intl.Collator('pt-BR', { numeric: true, sensitivity: 'base' });
const store = {
  get(k) { try { return JSON.parse(localStorage.getItem(k)) } catch { return null } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)) } catch { /* sem espaço: segue sem guardar */ } },
};

let cloud, remoteKey='',syncBusy=false,cacheBusy=false,revision=0;
const banner=t=>$('sync').textContent=t;
let auth = null;          // MSAL
let path = [];            // pastas abertas: [{id, name}]

function status(text, error = false) {
  $('status').textContent = text || '';
  $('status').className = 'status' + (error ? ' error' : '');
}
const title = name => name.replace(BOOKS, '');
const mb = bytes => bytes > 0 ? (bytes / 1048576).toLocaleString('pt-BR', { maximumFractionDigits: 0 }) + ' MB' : '';

/* ---------- Conta Microsoft ---------- */

async function token() {
  const account = auth.getActiveAccount();
  if(!account){$('renew').hidden=false;throw Error('Entre de novo para sincronizar.');}
  try {
    return (await auth.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
  } catch (e) {
    const ask = ['consent_required', 'interaction_required', 'login_required', 'monitor_window_timeout', 'no_account_error'];
    if (e instanceof msal.InteractionRequiredAuthError || ask.includes(e.errorCode)) {
      $('renew').hidden=false;
      throw Error('Toque em Autorizar OneDrive para continuar a sincronização.');                    // a página vai sair para a Microsoft
    }
    throw e;
  }
}

async function graph(url,opts={}) {
  if(url.startsWith('http')&&!url.startsWith(GRAPH+'/'))throw Error('Endereço inesperado.');
  const r = await fetch(url.startsWith('http') ? url : GRAPH + url, { ...opts,redirect:'error',headers: { Authorization: 'Bearer ' + await token(), ...(opts.body?{'Content-Type':'application/json'}:{}) } });
  if (!r.ok) { const e = new Error('OneDrive respondeu ' + r.status); e.status = r.status; throw e; }
  return r.json();
}

function signedIn(account) {
  $('who').textContent = account.name || account.username || '';
  $('signout').hidden = false;
  $('welcome').hidden = true;
  $('library').hidden = false;
  store.set('quadrora:last',account.homeAccountId);
  cloud=new Cloud(account.homeAccountId,graph,banner);
  $('auto').checked=cloud.get('auto')!==false;
  browse([]);
}

async function start() {
  const official = location.origin + location.pathname === CONFIG.redirectUri;
  if (!official || !window.msal) {
    $('welcome').hidden = false;
    $('signin').hidden = true;
    status(!window.msal ? 'Não foi possível carregar o login. Você ainda pode abrir arquivos do computador.'
      : 'O login com a Microsoft só funciona em ' + CONFIG.redirectUri + '. Aqui dá para abrir arquivos do computador.');
    return;
  }
  auth = new msal.PublicClientApplication({ auth: CONFIG, cache: { cacheLocation: 'localStorage' } });
  try {
    await auth.initialize();
    const result = await auth.handleRedirectPromise();
    if (result?.account) auth.setActiveAccount(result.account);
    const account = auth.getActiveAccount() || auth.getAllAccounts()[0];
    if (account) { auth.setActiveAccount(account); signedIn(account); }
    else if(!navigator.onLine&&store.get('quadrora:last'))signedIn({homeAccountId:store.get('quadrora:last'),name:'Offline'});
    else $('welcome').hidden = false;
  } catch (e) {
    if(!navigator.onLine&&store.get('quadrora:last')){signedIn({homeAccountId:store.get('quadrora:last'),name:'Offline'});return;}
    $('welcome').hidden = false;
    status('O login falhou: ' + (e.errorMessage || e.message), true);
  }
}

$('signin').onclick = () => { status('Abrindo a página da Microsoft…'); auth.loginRedirect({ scopes: ['openid', 'profile', ...SCOPES] }); };
$('renew').onclick=()=>!auth?.getActiveAccount()?$('signin').click():auth.acquireTokenRedirect({scopes:SCOPES,account:auth.getActiveAccount()});
$('signout').onclick=()=>{
 if(!confirm('Sair da conta? As cópias offline ficam neste dispositivo.'))return;
 cloud.stopped=true;
 localStorage.removeItem('quadrora:last');
 if(!auth?.getActiveAccount()){location.reload();return;}
 auth.logoutRedirect({account:auth.getActiveAccount(),postLogoutRedirectUri:CONFIG.redirectUri});
};

/* ---------- Estante ---------- */

async function browse(next,quiet=false) {
  const seq=++revision;
  path=next;
  const crumbs = $('crumbs');
  crumbs.replaceChildren();
  [{ name: ROOT }, ...path].forEach((p, i) => {
    if (i) crumbs.append('›');
    const b = document.createElement('button');
    b.textContent = p.name;
    b.onclick = () => browse(path.slice(0, i));
    crumbs.append(b);
  });
  if(!quiet)status('Carregando a pasta…');
  const id=next.at(-1)?.id||'';
  let items=await cloud.op('list:'+id)||[];
  let online=false;
  try {
    if(navigator.onLine){
      if(!quiet&&items.length)await draw(items,seq);
      items=await cloud.list(id);
      online=true;
      await cloud.pull(id?await cloud.list(''):items);
    }
  }catch(e){banner(e.message||'Offline');}
  if(seq!==revision||state.open)return;
  await draw(items,seq);
  if(online){
    if(!cacheBusy&&!cloud.uploading)banner('OneDrive conectado');
    if(!cloud.uploading&&(cloud.get('jobs')||[]).length)sendBooks();
    cacheAll(items);
  }else if(!navigator.onLine)banner('Offline · as alterações serão sincronizadas ao reconectar.');
}
async function draw(items,seq){
  const content=document.createDocumentFragment();
  const folders = items.filter(i => i.folder).sort((a, b) => collator.compare(a.name, b.name));
  const books = items.filter(i => i.file && BOOKS.test(i.name)).sort((a, b) => collator.compare(a.name, b.name));
  for (const f of folders) content.append(card(f.name, `${f.folder.childCount} itens`, null, null, () => browse([...path, { id: f.id, name: f.name }]), true));
  for (const b of books) {
    const key='od:'+b.id;
    b.token=await identity([...path.map(p=>p.name),b.name].join('/'));
    const local=store.get('qp:'+key);
    const synced=cloud.progress[b.token];
    const done=synced?{at:synced.page,count:local?.count}:local;
    const saved=await cloud.saved(b);
    const thumb=store.get('qc:'+key)||b.thumb;
    const meta=done?'Pág. '+(done.at+1):mb(b.size);
    const tile=card(title(b.name),(saved?'✓ Offline · ':'')+meta,thumb,done?.count?done:null,()=>openRemote(b));
    const box=document.createElement('div');
    const act=document.createElement('button');
    act.className='download';
    act.textContent=saved?'Remover cópia local':'Baixar agora';
    act.onclick=async()=>{
      try{
        if(saved){cloud.set('skip:'+b.id,true);await cloud.remove(b);}
        else{cloud.set('skip:'+b.id,false);cloud.paused=false;await cloud.cache(b);}
        await draw(items,seq);
      }catch(e){banner(e.message);}
    };
    box.append(tile,act);content.append(box);
  }
  if(seq!==revision||state.open)return;
  $('grid').replaceChildren(content);
  status(folders.length + books.length ? '' : 'Esta pasta está vazia. Coloque HQs nela pelo OneDrive.');
}

function card(name, meta, cover, progress, open, folder = false) {
  const b = document.createElement('button');
  b.className = 'card';
  b.onclick = open;
  const c = document.createElement('div');
  c.className = 'cover';
  if (cover) { const img = new Image(); img.src = cover; img.alt = ''; img.loading = 'lazy'; img.onerror = () => img.replaceWith(placeholder(name)); c.append(img); }
  else if (folder) { const s = document.createElement('span'); s.className = 'folder'; s.textContent = '▦'; c.append(s); }
  else c.append(placeholder(name));
  if (progress) { const bar = document.createElement('div'); bar.className = 'bar'; const i = document.createElement('i'); i.style.width = Math.round((progress.at + 1) / progress.count * 100) + '%'; bar.append(i); c.append(bar); }
  const n = document.createElement('div'); n.className = 'name'; n.textContent = name;
  const m = document.createElement('div'); m.className = 'meta'; m.textContent = meta || '';
  b.append(c, n, m);
  return b;
}
function placeholder(name) { const p = document.createElement('span'); p.className = 'ph'; p.textContent = name; return p; }

/* ---------- Abrir arquivos ---------- */

async function downloadUrl(item) {
  const meta = await graph(`/me/drive/items/${item.id}`);
  if (!meta['@microsoft.graph.downloadUrl']) throw new Error('o OneDrive não liberou o download');
  return meta['@microsoft.graph.downloadUrl'];
}

async function openRemote(item) {
  remoteKey=item.token;
  showReader(title(item.name));
  const key = 'od:' + item.id;
  try {
    const copy=await cloud.local(item);
    if(copy){await read(()=>book(copy),key);return;}
    if(!navigator.onLine)throw Error('Baixe a edição antes de ler offline.');
    if (/\.pdf$/i.test(item.name)) {
      // PDF de scan: baixa só o índice e o JPEG de cada página lida, mesmo em arquivos de 300 MB.
      loading('Abrindo…');
      let url = await downloadUrl(item);
      const range = async (begin, end) => {
        for (let retry = 0; ; retry++) {
          const r = await fetch(url, { headers: { Range: `bytes=${begin}-${end - 1}` } });
          if (r.status === 206) return new Uint8Array(await r.arrayBuffer());
          if (retry || ![401, 403, 404, 410].includes(r.status)) throw new Error('o OneDrive respondeu ' + r.status);
          url = await downloadUrl(item);                       // o link de download expira
        }
      };
      const scan = await openScan(range, item.size).catch(() => null);
      if (scan) { await read(async () => scan, key); return; }
      // Outros PDFs: o pdf.js precisa do arquivo inteiro.
    }
    loading('Baixando do OneDrive…', 0);
    const r = await fetch(await downloadUrl(item));
    if (!r.ok) throw new Error('o download respondeu ' + r.status);
    const total = item.size || +r.headers.get('content-length') || 0;
    const reader = r.body.getReader(), chunks = [];
    let got = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      chunks.push(value); got += value.length;
      loading(`Baixando do OneDrive… ${mb(got)}${total ? ' de ' + mb(total) : ''}`, total ? got / total : 0);
      if (!state.open) { reader.cancel(); return; }
    }
    await read(() => book(new File(chunks, item.name)), key);
  } catch (e) { fail(e); }
}

$('local').onchange = async () => {
  const file = $('local').files[0];
  $('local').value = '';
  $('local').blur();
  if (!file) return;
  if (!BOOKS.test(file.name)) { status('Formato não suportado. Use CBZ, CBR, CB7, CBT ou PDF.', true); return; }
  showReader(title(file.name));
  try { await read(() => book(file), 'pc:' + file.name + ':' + file.size); } catch (e) { fail(e); }
};

let queue = Promise.resolve();
const serial = job => (queue = queue.then(job, job));    // uma extração ou renderização por vez

async function pdfBook(source) {            // PDFs que não são scans simples: pdf.js com o arquivo todo
  const pdfjs = await import('./vendor/pdfjs/pdf.min.mjs');
  pdfjs.GlobalWorkerOptions.workerSrc = new URL('vendor/pdfjs/pdf.worker.min.mjs', location.href).href;
  const doc = await pdfjs.getDocument({ data: source.data, isEvalSupported: false }).promise;
  return {
    count: doc.numPages,
    page: i => serial(async () => {
      const p = await doc.getPage(i + 1);
      const base = p.getViewport({ scale: 1 });
      // Resolução maior que a tela: no modo Painel o quadro é ampliado.
      const want = Math.min(2600, Math.max(1600, innerWidth * devicePixelRatio * 1.5, innerHeight * devicePixelRatio * base.width / base.height));
      const view = p.getViewport({ scale: want / base.width });
      const canvas = document.createElement('canvas');
      canvas.width = Math.round(view.width); canvas.height = Math.round(view.height);
      await p.render({ canvasContext: canvas.getContext('2d'), viewport: view }).promise;
      p.cleanup();
      return URL.createObjectURL(await new Promise(res => canvas.toBlob(res, 'image/jpeg', .9)));
    }),
    close: () => doc.destroy(),
  };
}

async function book(file) {
  if (/\.pdf$/i.test(file.name)) {
    const scan = await openScan(async (b, e) => new Uint8Array(await file.slice(b, e).arrayBuffer()), file.size).catch(() => null);
    return scan || pdfBook({ data: new Uint8Array(await file.arrayBuffer()) });
  }
  const { Archive } = await import('./vendor/libarchive/libarchive.js');
  Archive.init({ workerUrl: new URL('vendor/libarchive/worker-bundle.js', location.href).href });
  const archive = await Archive.open(file);
  const entries = (await archive.getFilesArray())
    .filter(e => IMAGES.test(e.file.name) && !/(^|\/)(__MACOSX|\.)/.test(e.path) && !e.file.name.startsWith('.'))
    .sort((a, b) => collator.compare(a.path + a.file.name, b.path + b.file.name));
  if (!entries.length) { archive.close?.(); throw new Error('não há imagens dentro deste arquivo'); }
  return {
    count: entries.length,
    page: i => serial(async () => URL.createObjectURL(await entries[i].file.extract())),
    close: () => archive.close?.(),
  };
}

/* ---------- Leitor ---------- */

const state = {
  open: false, book: null, key: '', at: 0, pages: new Map(), found: new Map(), coverSaved: false,
  mode: store.get('q:mode') || 'panel',   // panel | page | width
  boxes: [], panel: -1, box: null,
};

function showReader(name) {
  state.open = true;
  $('rtitle').textContent = name;
  $('page').removeAttribute('src');
  $('page').removeAttribute('style');
  $('count').textContent = '';
  $('reader').hidden = false;
  $('reader').classList.remove('calm');
  document.body.style.overflow = 'hidden';
  setMode(state.mode, false);
}

function loading(text, fraction) {
  $('loading').hidden = !text;
  $('loadtext').textContent = text || '';
  $('loadbar').hidden = fraction === undefined;
  if (fraction !== undefined) $('loadbar').value = fraction;
}

function fail(e) {
  loading(null);
  closeReader();
  status('Não foi possível abrir: ' + (e?.message || e), true);
}

async function read(make, key) {
  loading('Abrindo…');
  const b = await make();
  if (!state.open) { b.close(); return; }
  Object.assign(state, { book: b, key, pages: new Map(), found: new Map(), coverSaved: !!store.get('qc:' + key) });
  $('slider').max = b.count - 1;
  const saved = store.get('qp:' + key);
  const remote=remoteKey?cloud?.progress[remoteKey]:null;
  await go(remote?remote.page:(saved&&saved.count===b.count?saved.at:0),remote?.panel??saved?.panel??0,false);
  loading(null);
  setTimeout(() => state.open && $('reader').classList.add('calm'), 1800);
}

function page(i) {
  if (!state.pages.has(i)) state.pages.set(i, state.book.page(i));
  return state.pages.get(i);
}
function panelsFor(i) {
  if (!state.found.has(i)) state.found.set(i, page(i).then(url => panelsOf(url)).catch(() => []));
  return state.found.get(i);
}

// Posiciona a página para mostrar a caixa atual (um quadro) ou a página inteira.
// Recorte do quadro: sempre um polígono de 8 pontos, para o navegador animar de um quadro
// para o outro, seja retângulo ou quadro inclinado.
function clip(box) {
  const [x, y, w, h] = box || [0, 0, 1, 1];
  let pts = box?.poly || [[x, y], [x + w, y], [x + w, y + h], [x, y + h]];
  // Começa no vértice mais perto do canto superior esquerdo, sentido horário na tela.
  const area = pts.reduce((s, p, i) => { const q = pts[(i + 1) % pts.length]; return s + p[0] * q[1] - q[0] * p[1]; }, 0);
  if (area < 0) pts = pts.slice().reverse();
  const k = pts.reduce((b, p, i) => p[0] + p[1] < pts[b][0] + pts[b][1] ? i : b, 0);
  pts = pts.slice(k).concat(pts.slice(0, k));
  while (pts.length < 8) {                                 // divide a aresta mais longa
    let j = 0, best = -1;
    pts.forEach((p, i) => { const q = pts[(i + 1) % pts.length], d = Math.hypot(q[0] - p[0], q[1] - p[1]); if (d > best) { best = d; j = i; } });
    const p = pts[j], q = pts[(j + 1) % pts.length];
    pts.splice(j + 1, 0, [(p[0] + q[0]) / 2, (p[1] + q[1]) / 2]);
  }
  return `polygon(${pts.map(([a, b]) => `${(a * 100).toFixed(3)}% ${(b * 100).toFixed(3)}%`).join(', ')})`;
}

function layout(animate) {
  const img = $('page'), s = $('stage');
  if (state.mode === 'width' || !img.naturalWidth) { img.removeAttribute('style'); return; }
  const box = state.box || [0, 0, 1, 1], whole = !state.box;
  const nw = img.naturalWidth, nh = img.naturalHeight, SW = s.clientWidth, SH = s.clientHeight;
  const room = whole ? 1 : .94;
  const k = Math.min(SW * room / (box[2] * nw), SH * room / (box[3] * nh));
  const w = nw * k, h = nh * k;
  img.style.transition = animate ? '' : 'none';
  Object.assign(img.style, {
    width: w + 'px', height: h + 'px',
    left: SW / 2 - (box[0] + box[2] / 2) * w + 'px',
    top: SH / 2 - (box[1] + box[3] / 2) * h + 'px',
    clipPath: clip(whole ? null : box),
  });
  if (!animate) img.getBoundingClientRect();              // aplica antes de religar a animação
}

function label() {
  const b = state.book;
  if (!b) return;
  $('count').textContent = `${state.at + 1} / ${b.count}` + (state.panel >= 0 ? ` · quadro ${state.panel + 1}/${state.boxes.length}` : '');
}

// `at`: 0 = primeiro quadro, 'last' = último quadro (voltando da página seguinte).
async function go(i, at = 0, persist=true) {
  const b = state.book;
  if (!b) return;
  i = Math.max(0, Math.min(b.count - 1, i));
  state.at = i;
  loadingPage=true;clearTimeout(playTimer);
  $('slider').value = i;
  Object.assign(state, { boxes: [], panel: -1, box: null });
  label();
  const slow = setTimeout(() => state.at === i && loading('Carregando página…'), 250);
  let url;
  try { url = await page(i); } catch (e) { autoplay(false);loadingPage=false;clearTimeout(slow); state.pages.delete(i); loading(null); status('Página com erro: ' + e.message, true); return; }
  if (state.at !== i || state.book !== b) { clearTimeout(slow); return; }
  const img = $('page');
  img.src = url;
  await img.decode().catch(() => {});
  clearTimeout(slow);
  if (state.at !== i || state.book !== b) return;
  loading(null);
  layout(false);
  $('stage').scrollTop = 0;

  if (!state.coverSaved && i === 0) saveCover(url);
  for (const [k, p] of state.pages) if (k < i - 2 || k > i + 3) {
    state.pages.delete(k); state.found.delete(k);
    p.then(u => URL.revokeObjectURL(u), () => {});
  }
  if (state.mode === 'panel') await enterPanels(i, at);
  if(state.at!==i||state.book!==b)return;
  remember(persist);
  if (i + 1 < b.count) state.mode === 'panel' ? panelsFor(i + 1) : page(i + 1);
  if (i + 2 < b.count) page(i + 2);
}

async function enterPanels(i, at) {
  const boxes = await panelsFor(i);
  if (state.at !== i || state.mode !== 'panel' || !boxes.length) return;
  state.boxes = boxes;
  state.panel = at === 'last' ? boxes.length - 1 : Math.min(at,boxes.length-1);
  state.box = boxes[state.panel];
  layout(true);
  label();
}

function step(d) {
  const b = state.book;
  if (!b||loadingPage) return;
  const s = $('stage');
  if (state.mode === 'width') {
    if (d > 0 && s.scrollTop + s.clientHeight < s.scrollHeight - 4) { s.scrollBy({ top: s.clientHeight * .85, behavior: 'smooth' }); return; }
    if (d < 0 && s.scrollTop > 4) { s.scrollBy({ top: -s.clientHeight * .85, behavior: 'smooth' }); return; }
  }
  if (state.panel >= 0) {
    const j = state.panel + d;
    if (j >= 0 && j < state.boxes.length) { state.panel = j; state.box = state.boxes[j]; layout(true); label(); remember(true); return; }
  }
  if (state.at + d < 0 || state.at + d >= b.count) return;
  go(state.at + d, d < 0 ? 'last' : 0);
}

function setMode(mode, apply = true) {
  if(mode!=='panel'&&playing)autoplay(false);
  state.mode = mode;
  store.set('q:mode', mode);
  $('stage').classList.toggle('width', mode === 'width');
  for (const [id, m] of [['modePanel', 'panel'], ['modePage', 'page'], ['modeWidth', 'width']]) $(id).setAttribute('aria-pressed', String(mode === m));
  if (!apply || !state.book) return;
  Object.assign(state, { boxes: [], panel: -1, box: null });
  layout(false);
  label();
  if (mode === 'panel') enterPanels(state.at, 0);
}

function saveCover(url) {
  state.coverSaved = true;
  const img = new Image();
  img.onload = () => {
    const c = document.createElement('canvas');
    c.width = 200; c.height = Math.round(200 * img.naturalHeight / img.naturalWidth);
    c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
    store.set('qc:' + state.key, c.toDataURL('image/jpeg', .7));
  };
  img.src = url;
}

function closeReader() {
  autoplay(false);loadingPage=false;
  remoteKey='';
  state.open = false;
  state.book?.close();
  for (const p of state.pages.values()) p.then(u => URL.revokeObjectURL(u), () => {});
  Object.assign(state, { book: null, pages: new Map(), found: new Map(), boxes: [], panel: -1, box: null });
  $('reader').hidden = true;
  $('page').removeAttribute('src');
  $('page').removeAttribute('style');
  document.body.style.overflow = '';
  loading(null);
  if (cloud && !$('library').hidden) browse(path);   // atualiza o progresso nos cartões
}

$('prev').onclick = () => step(-1);
$('next').onclick = () => step(1);
$('close').onclick = closeReader;
$('slider').oninput = () => go(+$('slider').value);
$('modePanel').onclick = () => setMode('panel');
$('modePage').onclick = () => setMode('page');
$('modeWidth').onclick = () => setMode('width');
$('stage').onclick = e => {
  const x = e.clientX / innerWidth;
  if (x < .3) step(-1);
  else if (x > .7) step(1);
  else $('reader').classList.toggle('calm');
};
let touch = null;
$('stage').addEventListener('touchstart', e => { touch = e.touches.length === 1 ? e.touches[0].clientX : null; }, { passive: true });
$('stage').addEventListener('touchend', e => {
  if (touch === null) return;
  const dx = e.changedTouches[0].clientX - touch;
  if (Math.abs(dx) > 50) { e.preventDefault(); step(dx < 0 ? 1 : -1); }
  touch = null;
});
addEventListener('resize', () => state.open && layout(false));
addEventListener('keydown', e => {
  if (!state.open || e.target.matches?.('input[type=text],input[type=search],textarea')) return;
  const k = e.key.toLowerCase();
  if (k === 'arrowright' || k === ' ') { e.preventDefault(); step(1); }
  else if (k === 'arrowleft') { e.preventDefault(); step(-1); }
  else if (k === 'pagedown') { e.preventDefault(); go(state.at + 1); }
  else if (k === 'pageup') { e.preventDefault(); go(state.at - 1); }
  else if (k === 'home') go(0);
  else if (k === 'end') go(state.book ? state.book.count - 1 : 0);
  else if (k === 'escape') closeReader();
  else if (k === 'p') setMode('panel');
  else if (k === 'i') setMode('page');
  else if (k === 'l' || k === 'f') setMode('width');
});

let playTimer,playing=false,loadingPage=false;
function autoplay(on){
 playing=on;
 $('play').setAttribute('aria-pressed',String(on));
 $('play').textContent=on?'Pausar':'Auto';
 clearTimeout(playTimer);
 if(on)schedulePlay();
}
function schedulePlay(){
 clearTimeout(playTimer);
 if(!playing||!state.book||document.hidden)return;
 const delay=state.panel<0?11500:6800;
 playTimer=setTimeout(()=>{
  if(!state.book||!playing)return;
  if(loadingPage){schedulePlay();return;}
  if(state.at+1===state.book.count&&state.panel+1>=state.boxes.length){autoplay(false);$('reader').classList.remove('calm');return;}
  step(1);
 },delay);
}
$('play').onclick=()=>{
 if(!state.book)return;
 if(!playing&&state.mode!=='panel')setMode('panel');
 autoplay(!playing);
};
document.addEventListener('visibilitychange',()=>{if(document.hidden)autoplay(false);});
function remember(write){
  loadingPage=false;
  schedulePlay();
  const panel=Math.max(0,state.panel);
  store.set('qp:'+state.key,{at:state.at,panel,count:state.book.count});
  if(write&&remoteKey)cloud.record(remoteKey,state.at,panel);
}
async function cacheAll(items){
 if(cacheBusy||!$('auto').checked||document.hidden)return;
 cacheBusy=true;
 try{
  cloud.paused=false;
  for(const item of items.filter(i=>i.file&&BOOKS.test(i.name))){
   if(state.open||cloud.paused||document.hidden||cloud.stopped)break;
   if(cloud.get('skip:'+item.id)||await cloud.saved(item))continue;
   await cloud.cache(item);
   if(!state.open&&!cloud.paused&&!document.hidden){
    banner('Disponível offline · '+item.name);
    if(items[0]?.id===(await cloud.op('list:'+(path.at(-1)?.id||'')))?.[0]?.id)await draw(items,revision);
   }
  }
 }catch(e){
   if(e.name==='QuotaExceededError'){$('auto').checked=false;cloud.set('auto',false);banner('Espaço insuficiente. Remova uma cópia local.');}
   else banner('Download pausado · '+e.message);
 }finally{cacheBusy=false;}
}
$('auto').onchange=()=>{cloud.set('auto',$('auto').checked);cloud.paused=!$('auto').checked;if(!cloud.paused)browse(path,true);};
async function sendBooks(){
 try{await cloud.upload();if(!state.open&&!cloud.uploading&&!(cloud.get('jobs')||[]).length)browse([],true);}
 catch(e){banner('Na fila · '+e.message);}
}
$('upload').onchange=async e=>{
 const files=Array.from(e.target.files);e.target.value='';
 try{for(const file of files)await cloud.enqueue(file);banner('Envio na fila');await sendBooks();}
 catch(e){banner(e.message);}
};
async function sync(){
 if(syncBusy||!cloud||cloud.stopped||document.hidden||!navigator.onLine)return;
 syncBusy=true;
 try{
  if(!state.open)await browse(path,true);
  else if(remoteKey){
   const before=cloud.progress[remoteKey]?.time||0;
   const original=remoteKey;
   await cloud.pull(await cloud.list(''));
   const after=cloud.progress[original];
   if(remoteKey===original&&after?.time>before&&state.book&&after.page<state.book.count)
    await go(after.page,after.panel,false);
  }
 }catch(e){banner(e.message);}finally{syncBusy=false;}
}
window.addEventListener('online',()=>{if(!auth&&cloud){banner('Conexão restabelecida. Reabra o leitor para entrar na Microsoft.');return;}sync();});
document.addEventListener('visibilitychange',()=>document.hidden?cloud?.flush().catch(()=>{}):sync());
setInterval(sync,30000);
if('serviceWorker' in navigator)navigator.serviceWorker.register('./sw.js').catch(()=>banner('Falha ao preparar o modo offline.'));
start();
