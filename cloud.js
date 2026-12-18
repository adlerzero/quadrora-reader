// Only authenticated Microsoft Graph operations go through graph().
// Signed upload/download URLs are used without the Graph token.
const dict = new Map();
const block = 5 * 1024 * 1024;
const stamp = item => item.id + ':' + (item.cTag || item.eTag || item.size);
export async function identity(name) {
  const bytes = new TextEncoder().encode(name.normalize('NFC').toLowerCase());
  const digest = await crypto.subtle.digest('SHA-256', bytes);
  return Array.from(new Uint8Array(digest), n => n.toString(16).padStart(2,'0')).join('');
}
export class Cloud {
  constructor(account, graph, notify) {
    this.graph = graph;
    this.notify = notify;
    this.prefix = 'quadrora:direct:' + account + ':';
    this.device = this.get('device') || crypto.randomUUID().replaceAll('-','');
    this.set('device',this.device);
    this.file = 'QuadroraSync-' + this.device + '.json';
    this.progress = this.get('progress') || {};
    this.dirty = this.get('dirty') || 0;
    this.db = new Promise((resolve,reject)=>{
      const req=indexedDB.open(this.prefix+'v1',1);
      req.onupgradeneeded=()=>req.result.createObjectStore('data');
      req.onsuccess=()=>resolve(req.result);
      req.onerror=()=>reject(req.error);
    });
  }
  get(k) { try {return JSON.parse(localStorage.getItem(this.prefix+k));} catch{return null;} }
  set(k,v) { localStorage.setItem(this.prefix+k,JSON.stringify(v)); }
  async op(k,value) {
    const db = await this.db;
    return new Promise((resolve,reject)=>{
      const tx=db.transaction('data',value===undefined?'readonly':'readwrite');
      const s=tx.objectStore('data');
      const q=value===undefined?s.get(k):value===null?s.delete(k):s.put(value,k);
      tx.oncomplete=()=>resolve(q.result);
      tx.onabort=()=>reject(tx.error||Error('Gravação interrompida'));
      tx.onerror=()=>reject(tx.error||Error('Sem espaço disponível'));
    });
  }
  async list(id) {
    let url=(id?'/me/drive/items/'+encodeURIComponent(id):'/me/drive/root:/Quadrora:')+'/children?$top=200&$expand=thumbnails';
    const items=[];
    while(url){
      const data=await this.graph(url);
      for(const item of data.value)items.push({id:item.id,name:item.name,size:item.size,file:!!item.file,folder:item.folder&&{childCount:item.folder.childCount},cTag:item.cTag,eTag:item.eTag,thumb:item.thumbnails?.[0]?.medium?.url});
      url=data['@odata.nextLink'];
    }
    await this.op('list:'+(id||''),items.map(({thumb,...item})=>item));
    return items;
  }
  async link(item){
    const data=await this.graph('/me/drive/items/'+encodeURIComponent(item.id));
    const url=data['@microsoft.graph.downloadUrl'];
    if(!url?.startsWith('https://'))throw Error('O OneDrive não liberou o arquivo.');
    return url;
  }
  async saved(item){
    const m=await this.op('saved:'+item.id);
    return m?.tag===stamp(item);
  }
  async local(item){
    if(!await this.saved(item))return null;
    const slices=[];
    for(let i=0;i<item.size;i+=block){
      const blob=await this.op([stamp(item),i]);
      if(!blob)return null;
      slices.push(blob);
    }
    return new File(slices,item.name);
  }
  async remove(item){
    const tag=stamp(item);
    await this.op('saved:'+item.id,null);
    await this.op(IDBKeyRange.bound([tag,0],[tag,Number.MAX_SAFE_INTEGER]),null);
  }
  async cache(item){
    if(await this.saved(item))return;
    const tag=stamp(item);
    let url=await this.link(item);
    for(let i=0;i<item.size;i+=block){
      if(this.paused||this.stopped||document.hidden)return;
      const end=Math.min(item.size,i+block);
      if((await this.op([tag,i]))?.size===end-i)continue;
      const r=await fetch(url,{headers:{Range:'bytes='+i+'-'+(end-1)},referrerPolicy:'no-referrer'});
      if(r.status!==206&&!(r.status===200&&item.size<=block))throw Error('Não foi possível baixar por partes. Tente de novo.');
      const data=await r.blob();
      if(data.size!==end-i)throw Error('Download incompleto.');
      await this.op([tag,i],data);
      this.notify('Baixando '+item.name+' · '+Math.floor(100*end/item.size)+'%');
    }
    const old=await this.op('saved:'+item.id);
    await this.op('saved:'+item.id,{tag});
    if(old&&old.tag!==tag)await this.op(IDBKeyRange.bound([old.tag,0],[old.tag,Number.MAX_SAFE_INTEGER]),null);
  }
  async enqueue(file){
    if(!/\.(cbr|cbz|cb7|pdf)$/i.test(file.name)||/[<>:"/\\|?*]/.test(file.name)||!file.size)throw Error('Escolha um CBR, CBZ, CB7 ou PDF com nome válido.');
    const uid=crypto.randomUUID();
    await this.op('file:'+uid,file);
    const jobs=this.get('jobs')||[];
    jobs.push({uid,name:file.name,size:file.size});
    this.set('jobs',jobs);
  }
  async upload(){
    if(this.uploading||!navigator.onLine)return;
    this.uploading=true;
    try{
      while(!this.stopped){
        const job=(this.get('jobs')||[])[0];
        if(!job)break;
        const file=await this.op('file:'+job.uid);
        if(!file)throw Error('Selecione o arquivo novamente.');
        let session=await this.op('session:'+job.uid);
        if(session&&Date.parse(session.expirationDateTime)<=Date.now())session=null;
        if(!session){
          session=await this.graph('/me/drive/root:/Quadrora/'+encodeURIComponent(job.name)+':/createUploadSession',{
            method:'POST',body:JSON.stringify({item:{'@microsoft.graph.conflictBehavior':'rename',name:job.name}})});
          if(!session.uploadUrl?.startsWith('https://'))throw Error('Sessão de envio inválida.');
          await this.op('session:'+job.uid,session);
        }
        let i=session.offset||0;
        if(session.offset){
          const r=await fetch(session.uploadUrl,{referrerPolicy:'no-referrer'});
          if(r.status===404||r.status===410){await this.op('session:'+job.uid,null);continue;}
          if(!r.ok)throw Error('Envio pausado.');
          i=parseInt((await r.json()).nextExpectedRanges[0],10);
        }
        while(i<file.size){
          if(this.stopped||document.hidden)return;
          const end=Math.min(i+block,file.size);
          this.notify('Enviando '+job.name+' · '+Math.floor(100*i/file.size)+'%');
          const r=await fetch(session.uploadUrl,{method:'PUT',headers:{'Content-Range':'bytes '+i+'-'+(end-1)+'/'+file.size},body:file.slice(i,end),referrerPolicy:'no-referrer'});
          if(!r.ok)throw Error('Envio pausado pelo OneDrive ('+r.status+').');
          if(r.status===200||r.status===201){i=file.size;break;}
          const result=await r.json();
          i=parseInt(result.nextExpectedRanges[0],10);
          if(!Number.isSafeInteger(i)||i<0||i>=file.size)throw Error('Resposta de envio inválida.');
          session.offset=i;
          await this.op('session:'+job.uid,session);
        }
        this.set('jobs',(this.get('jobs')||[]).filter(j=>j.uid!==job.uid));
        await this.op('file:'+job.uid,null);
        await this.op('session:'+job.uid,null);
        this.notify('Enviado · '+job.name);
      }
    }finally{this.uploading=false;}
  }
  record(key,page,panel){
    if(!key)return;
    const old=this.progress[key];
    if(old?.page===page&&old?.panel===panel)return;
    this.progress[key]={page,panel,time:Date.now()};
    this.set('progress',this.progress);
    this.set('dirty',++this.dirty);
    clearTimeout(this.delay);
    this.delay=setTimeout(()=>this.flush().catch(()=>this.notify('Progresso salvo neste aparelho.')),1100);
  }
  async flush(){
    if(!this.dirty||this.writing||this.stopped||!navigator.onLine)return;
    this.writing=true;
    const version=this.dirty;
    try{
      await this.graph('/me/drive/root:/Quadrora/'+this.file+':/content',{method:'PUT',body:JSON.stringify({schema:1,entries:this.progress})});
      if(this.dirty===version){this.set('dirty',0);this.dirty=0;}
    }finally{this.writing=false;}
  }
  async pull(items){
    for(const item of items){
      if(!/^QuadroraSync-[a-f0-9]{32}\.json$/.test(item.name)||item.size>2000000||dict.get(item.id)===stamp(item))continue;
      const r=await fetch(await this.link(item),{referrerPolicy:'no-referrer'});
      if(!r.ok)continue;
      const doc=await r.json();
      if(doc.schema!==1||!doc.entries)continue;
      for(const [k,p] of Object.entries(doc.entries)){
        if(!/^[a-f0-9]{64}$/.test(k)||!p||![p.time,p.page,p.panel].every(Number.isSafeInteger)||p.page<0||p.panel<0||p.panel>=100||p.time>Date.now()+300000)continue;
        if(p.time>(this.progress[k]?.time||0))this.progress[k]=p;
      }
      this.set('progress',this.progress);
      dict.set(item.id,stamp(item));
    }
    await this.flush();
  }
}
