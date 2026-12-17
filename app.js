// Quadrora · leitor web: lê HQs da pasta Quadrora do OneDrive (somente leitura) ou do computador.
const CONFIG = {
  clientId: '4b09a7c6-ea18-461a-9ef4-ae4d8cf49654',      // ID público do app no Microsoft Entra
  authority: 'https://login.microsoftonline.com/common',
  redirectUri: 'https://adlerzero.github.io/quadrora-reader/',
};
const SCOPES = ['Files.Read'];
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
  try {
    return (await auth.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
  } catch (e) {
    const ask = ['consent_required', 'interaction_required', 'login_required', 'monitor_window_timeout', 'no_account_error'];
    if (e instanceof msal.InteractionRequiredAuthError || ask.includes(e.errorCode)) {
      await auth.acquireTokenRedirect({ scopes: SCOPES, account });
      return new Promise(() => {});                    // a página vai sair para a Microsoft
    }
    throw e;
  }
}

async function graph(url) {
  const r = await fetch(url.startsWith('http') ? url : GRAPH + url, { headers: { Authorization: 'Bearer ' + await token() } });
  if (!r.ok) { const e = new Error('OneDrive respondeu ' + r.status); e.status = r.status; throw e; }
  return r.json();
}

function signedIn(account) {
  $('who').textContent = account.name || account.username || '';
  $('signout').hidden = false;
  $('welcome').hidden = true;
  $('library').hidden = false;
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
    else $('welcome').hidden = false;
  } catch (e) {
    $('welcome').hidden = false;
    status('O login falhou: ' + (e.errorMessage || e.message), true);
  }
}

$('signin').onclick = () => { status('Abrindo a página da Microsoft…'); auth.loginRedirect({ scopes: ['openid', 'profile', ...SCOPES] }); };
$('signout').onclick = () => auth.logoutRedirect({ account: auth.getActiveAccount(), postLogoutRedirectUri: CONFIG.redirectUri });

/* ---------- Estante ---------- */

async function browse(next) {
  path = next;
  const crumbs = $('crumbs');
  crumbs.replaceChildren();
  [{ name: ROOT }, ...path].forEach((p, i) => {
    if (i) crumbs.append('›');
    const b = document.createElement('button');
    b.textContent = p.name;
    b.onclick = () => browse(path.slice(0, i));
    crumbs.append(b);
  });
  $('grid').replaceChildren();
  status('Carregando a pasta…');
  let url = (path.length ? `/me/drive/items/${path.at(-1).id}/children` : `/me/drive/root:/${ROOT}:/children`) + '?$top=200&$expand=thumbnails';
  const items = [];
  try {
    while (url) { const d = await graph(url); items.push(...d.value); url = d['@odata.nextLink']; }
  } catch (e) {
    if (e.status === 404 && !path.length) status('Não encontrei a pasta “Quadrora” no seu OneDrive. Crie essa pasta na raiz do OneDrive e coloque nela as suas HQs (CBZ, CBR, CB7 ou PDF).', true);
    else status('Não foi possível abrir a pasta: ' + e.message, true);
    return;
  }
  const folders = items.filter(i => i.folder).sort((a, b) => collator.compare(a.name, b.name));
  const books = items.filter(i => i.file && BOOKS.test(i.name)).sort((a, b) => collator.compare(a.name, b.name));
  for (const f of folders) $('grid').append(card(f.name, `${f.folder.childCount} itens`, null, null, () => browse([...path, { id: f.id, name: f.name }]), true));
  for (const b of books) {
    const key = 'od:' + b.id;
    const done = store.get('qp:' + key);
    const thumb = store.get('qc:' + key) || b.thumbnails?.[0]?.medium?.url;
    $('grid').append(card(title(b.name), done ? `pág. ${done.at + 1} de ${done.count}` : mb(b.size), thumb, done, () => openRemote(b)));
  }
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

async function openRemote(item) {
  loading('Baixando do OneDrive…', 0);
  showReader(title(item.name));
  try {
    const meta = await graph(`/me/drive/items/${item.id}?$select=id,size,@microsoft.graph.downloadUrl`);
    let r = meta['@microsoft.graph.downloadUrl'] ? await fetch(meta['@microsoft.graph.downloadUrl'])
      : await fetch(`${GRAPH}/me/drive/items/${item.id}/content`, { headers: { Authorization: 'Bearer ' + await token() } });
    if (!r.ok) throw new Error('download respondeu ' + r.status);
    const total = meta.size || +r.headers.get('content-length') || 0;
    const reader = r.body.getReader(), chunks = [];
    let got = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      chunks.push(value); got += value.length;
      loading(`Baixando do OneDrive… ${mb(got)}${total ? ' de ' + mb(total) : ''}`, total ? got / total : 0);
      if (!state.open) { reader.cancel(); return; }
    }
    await read(new File(chunks, item.name), 'od:' + item.id);
  } catch (e) { fail(e); }
}

$('local').onchange = async () => {
  const file = $('local').files[0];
  $('local').value = '';
  $('local').blur();
  if (!file) return;
  if (!BOOKS.test(file.name)) { status('Formato não suportado. Use CBZ, CBR, CB7, CBT ou PDF.', true); return; }
  showReader(title(file.name));
  try { await read(file, 'pc:' + file.name + ':' + file.size); } catch (e) { fail(e); }
};

let queue = Promise.resolve();
const serial = job => (queue = queue.then(job, job));    // uma extração por vez no worker

async function book(file) {
  if (/\.pdf$/i.test(file.name)) {
    const pdfjs = await import('./vendor/pdfjs/pdf.min.mjs');
    pdfjs.GlobalWorkerOptions.workerSrc = new URL('vendor/pdfjs/pdf.worker.min.mjs', location.href).href;
    const doc = await pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()), isEvalSupported: false }).promise;
    return {
      count: doc.numPages,
      page: i => serial(async () => {
        const p = await doc.getPage(i + 1);
        const base = p.getViewport({ scale: 1 });
        const want = Math.min(2400, Math.max(1200, innerWidth * devicePixelRatio, innerHeight * devicePixelRatio * base.width / base.height));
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

const state = { open: false, book: null, key: '', at: 0, pages: new Map(), coverSaved: false };

function showReader(name) {
  state.open = true;
  $('rtitle').textContent = name;
  $('page').removeAttribute('src');
  $('count').textContent = '';
  $('reader').hidden = false;
  $('reader').classList.remove('calm');
  document.body.style.overflow = 'hidden';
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

async function read(file, key) {
  loading('Abrindo…');
  const b = await book(file);
  if (!state.open) { b.close(); return; }
  Object.assign(state, { book: b, key, pages: new Map(), coverSaved: !!store.get('qc:' + key) });
  $('slider').max = b.count - 1;
  const saved = store.get('qp:' + key);
  await go(saved && saved.count === b.count ? saved.at : 0);
  loading(null);
  setTimeout(() => state.open && $('reader').classList.add('calm'), 1800);
}

function page(i) {
  if (!state.pages.has(i)) state.pages.set(i, state.book.page(i));
  return state.pages.get(i);
}

async function go(i) {
  const b = state.book;
  if (!b) return;
  i = Math.max(0, Math.min(b.count - 1, i));
  state.at = i;
  $('count').textContent = `${i + 1} / ${b.count}`;
  $('slider').value = i;
  const slow = setTimeout(() => state.at === i && loading('Carregando página…'), 250);
  let url;
  try { url = await page(i); } catch (e) { clearTimeout(slow); state.pages.delete(i); loading(null); status('Página com erro: ' + e.message, true); return; }
  clearTimeout(slow);
  if (state.at !== i || state.book !== b) return;
  loading(null);
  $('page').src = url;
  $('stage').scrollTop = 0;
  store.set('qp:' + state.key, { at: i, count: b.count });
  if (!state.coverSaved && i === 0) saveCover(url);
  for (const [k, p] of state.pages) if (k < i - 2 || k > i + 3) { state.pages.delete(k); p.then(u => URL.revokeObjectURL(u), () => {}); }
  page(i + 1 < b.count ? i + 1 : i); if (i + 2 < b.count) page(i + 2);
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
  state.open = false;
  state.book?.close();
  for (const p of state.pages.values()) p.then(u => URL.revokeObjectURL(u), () => {});
  Object.assign(state, { book: null, pages: new Map() });
  $('reader').hidden = true;
  $('page').removeAttribute('src');
  document.body.style.overflow = '';
  loading(null);
  if (auth?.getActiveAccount() && !$('library').hidden) browse(path);   // atualiza o progresso nos cartões
}

const step = d => { const s = $('stage'); if ($('stage').classList.contains('width') && d > 0 && s.scrollTop + s.clientHeight < s.scrollHeight - 4) { s.scrollBy({ top: s.clientHeight * .85, behavior: 'smooth' }); return; } go(state.at + d); };
$('prev').onclick = () => go(state.at - 1);
$('next').onclick = () => go(state.at + 1);
$('close').onclick = closeReader;
$('slider').oninput = () => go(+$('slider').value);
$('fit').onclick = () => { const w = $('stage').classList.toggle('width'); $('fit').textContent = w ? 'Inteira' : 'Largura'; };
$('stage').onclick = e => {
  const x = e.clientX / innerWidth;
  if (x < .3) go(state.at - 1);
  else if (x > .7) step(1);
  else $('reader').classList.toggle('calm');
};
let touch = null;
$('stage').addEventListener('touchstart', e => { touch = e.touches.length === 1 ? e.touches[0].clientX : null; }, { passive: true });
$('stage').addEventListener('touchend', e => {
  if (touch === null) return;
  const dx = e.changedTouches[0].clientX - touch;
  if (Math.abs(dx) > 50) { e.preventDefault(); go(state.at + (dx < 0 ? 1 : -1)); }
  touch = null;
});
addEventListener('keydown', e => {
  if (!state.open || e.target.matches?.('input[type=text],input[type=search],textarea')) return;
  const k = e.key;
  if (k === 'ArrowRight' || k === 'PageDown' || k === ' ') { e.preventDefault(); step(1); }
  else if (k === 'ArrowLeft' || k === 'PageUp') { e.preventDefault(); go(state.at - 1); }
  else if (k === 'Home') go(0);
  else if (k === 'End') go(state.book ? state.book.count - 1 : 0);
  else if (k === 'Escape') closeReader();
  else if (k === 'f' || k === 'F') $('fit').click();
});

start();
