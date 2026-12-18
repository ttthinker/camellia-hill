'use strict';
driveTrial=(()=>{
  const el=name=>$('od-'+name);
  const graph='https://graph.microsoft.com/v1.0/me/drive/';
  const scopes=['https://graph.microsoft.com/Files.ReadWrite.AppFolder'];
  const siteClient='a4248160-f265-41d7-8da5-dc2cbdb99b80';
  const uuid=/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
  let remote=new Map(),noticeTimer,backupTimer,waiting=false;
  const ownerKey='hill-drive-owner',statesKey='hill-drive-states';
  const identity=()=>account?.homeAccountId;
  const linked=()=>!!identity()&&setting(ownerKey,'')===identity();
  const allowed=()=>linked()&&app.getActiveAccount()?.homeAccountId===identity()&&!el('tools').hidden;
  const syncLabel=()=>{el('auto').textContent=linked()?'暫停自動備份':'啟用自動備份';};
  const stateOf=id=>setting(statesKey,{})[id];
  function mark(id,value){
    const states=setting(statesKey,{});
    states[id]=value;
    save(statesKey,states);
  }
  const cloudID=b=>uuid.test(b.id)?b.id:'74156d75-b4de-4cae-b14d-'+String(samples.findIndex(x=>x.id===b.id)+1).padStart(12,'0');
  async function digest(data){
    const bytes=new TextEncoder().encode(JSON.stringify(data));
    return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes)),b=>b.toString(16).padStart(2,'0')).join('');
  }
  let app,account,root,opened,busy=false,timer,queue=Promise.resolve(),pending=0;
  let phase='',lastProblem='',synced=false;
  const unresolved=new Map(),shown=new Set(),choice=el('choice');
  let selected=null;
  function paint(){
    el('resolve').hidden=!unresolved.size||!linked();
    const status=phase||(unresolved.size&&linked()?'待確認':(lastProblem||indexError)?'同步失敗':!account?'登入 OneDrive':!linked()?'已連線':synced?'已同步':'已連線');
    el('state').textContent=status;
    el('more').dataset.state=(lastProblem||indexError)?'error':'normal';
    el('more').title=lastProblem||indexError||status;
    el('more').setAttribute('aria-label','OneDrive · '+status);
  }
  const message=(t,brief=false,error=false)=>{
    clearTimeout(noticeTimer);
    if(error)lastProblem=t;
    phase=t.startsWith('正在')?'同步中':'';
    el('msg').textContent=[...new Set([t,lastProblem,indexError].filter(Boolean))].join(' ');
    paint();
    if(brief)noticeTimer=setTimeout(()=>message(''),4500);
  };
  const failure=text=>Object.assign(new Error(text),{safe:true});
  const explain=e=>e?.safe?e.message:({
    user_cancelled:'已取消登入。',popup_window_error:'請允許 Microsoft 登入彈出視窗。',
    interaction_required:'授權已失效，請重新登入。',login_required:'請重新登入。',
    invalid_client:'請核對應用程式 ID 和 SPA 重新導向網址。'
  }[e?.errorCode]||'連線失敗。請檢查網路、應用程式 ID、SPA 網址與 Microsoft 權限後重試。');
  async function action(fn){
    if(busy||pending){message('正在同步，請稍候再試。',true);return;}
    busy=true;
    try{await fn();}catch(e){message(explain(e),false,e.errorCode!=='user_cancelled');if(!currentBook&&currentCategory!==null)$('status').textContent=explain(e);}
    finally{busy=false;if(waiting&&!opened)schedule();}
  }
  const transport=msg=>Object.assign(failure(msg),{transport:true});
  const checkedURL=(value,label)=>{
    try{const u=new URL(value);if(u.protocol==='https:')return u.href;}catch{}
    throw failure(label+'未取得有效網址。');
  };
  async function api(path,options={}){
    const url=new URL(path,graph);
    if(url.origin!=='https://graph.microsoft.com'||!url.pathname.startsWith('/v1.0/'))throw failure('無效的檔案位址。');
    let auth;
    try{auth=await app.acquireTokenSilent({account,scopes});}
    catch{throw failure('無法取得授權，請檢查網路或重新登入。');}
    let res;try{res=await fetch(url.href,{...options,redirect:'error',cache:'no-store',credentials:'omit',
      headers:{Authorization:'Bearer '+auth.accessToken,...options.headers}});}catch{throw transport((options.method==='PUT'?'上傳':'OneDrive 請求')+'沒有收到回應。');}
    if(!res.ok)throw failure(({
      401:'授權已失效，請重新登入。',403:'請核對 OneDrive 帳戶與 Files.ReadWrite.AppFolder 權限。',
      404:'找不到雲端檔案或資料夾，請重新整理。',409:'檔案已存在，請重新整理。',
      412:'另一台裝置已修改這本書。未覆寫雲端版本，請先匯出編輯稿。',
      429:'請稍候再試。',507:'OneDrive 空間不足。'
    }[res.status]||'OneDrive 暫時無法使用。')+' ('+res.status+')');
    try{return await res.json();}catch{throw transport('OneDrive 回應不完整。');}
  }
  const item=id=>'items/'+encodeURIComponent(id);
  const metadata=id=>api(item(id)+'?$select=id,eTag,size,file,@microsoft.graph.downloadUrl');
  async function read(id,info){
    info=info||await metadata(id);
    if(!info['@microsoft.graph.downloadUrl'])info=await api(item(id));
    const url=checkedURL(info['@microsoft.graph.downloadUrl'],'下載');
    if(info.size>100000000)throw failure('此檔案不適合在線上開啟。');
    let res;
    try{res=await fetch(url,{credentials:'omit',referrerPolicy:'no-referrer',cache:'no-store'});}
    catch{throw transport('無法從 OneDrive 下載書檔。');}
    if(!res.ok)throw transport('下載失敗（HTTP '+res.status+'）。');
    try{return {data:await res.json(),tag:info.eTag};}
    catch{throw failure('下載內容不是完整的 JSON 書檔。');}
  }
  async function verify(saved,data){
    const info=await metadata(saved.id);
    if(!info.eTag)throw failure('雲端檔案缺少版本號，請重新整理。');
    const expected=JSON.stringify(data);
    const hash=info.file?.hashes?.sha1Hash;
    if(hash&&/^[0-9a-f]{40}$/i.test(hash)){
      const bytes=new TextEncoder().encode(expected);
      const local=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-1',bytes)),b=>b.toString(16).padStart(2,'0')).join('');
      if(info.size===bytes.length&&hash.toLowerCase()===local)return info.eTag;
    }
    const check=await read(saved.id,info);
    if(JSON.stringify(check.data)!==expected)throw failure('讀回內容不一致，已保留本機書檔。');
    return info.eTag;
  }
  // Use the pre-authorized upload URL without forwarding the Graph access token.
  async function multipart(name,data){
    const session=await api(item(root)+':/'+encodeURIComponent(name)+':/createUploadSession',{
      method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({item:{name,'@microsoft.graph.conflictBehavior':'fail'}})
    });
    const url=checkedURL(session.uploadUrl,'分段上傳');
    const bytes=new TextEncoder().encode(JSON.stringify(data)),step=320*1024;
    for(let off=0;off<bytes.length;off+=step){
      const end=Math.min(off+step,bytes.length);
      let res;
      try{res=await fetch(url,{method:'PUT',credentials:'omit',referrerPolicy:'no-referrer',
        headers:{'Content-Range':'bytes '+off+'-'+(end-1)+'/'+bytes.length},body:bytes.slice(off,end)});}
      catch{throw transport('分段上傳中斷。');}
      if(!res.ok)throw failure('分段上傳失敗（HTTP '+res.status+'）。');
      if(end===bytes.length){const file=await res.json();if(file.id)return file;}
    }
    throw failure('分段上傳未完成。');
  }
  const upload=(path,data,headers={})=>api(path,{method:'PUT',headers:{'Content-Type':'text/plain',...headers},body:JSON.stringify(data)});
  const pathFor=name=>item(root)+':/'+encodeURIComponent(name)+':/content';
  const nameFor=b=>'hill-'+b.id+'-'+(titleOf(b).replace(/[\\/:*?"<>|#%\x00-\x1f]/g,'_').slice(0,75).replace(/[\uD800-\uDBFF]$/,'')||'書')+'.json';
  function archive(book,pos=0){
    const a=bookArchive(book);
    a.progress={[book.id]:pos};
    try{readArchive(a);}catch{throw failure('本機書檔的排版資料無法通過檢查。');}
    return a;
  }
  async function add(book,pos=0){
    const data=archive(book,pos);
    if(new Blob([JSON.stringify(data)]).size>100000000)throw failure('書檔超過線上閱讀大小限制。');
    const name=nameFor(book);
    let result;
    try{result=await upload(pathFor(name)+'?@microsoft.graph.conflictBehavior=fail',data);}
    catch(e){
      if(!e.transport||navigator.onLine===false)throw e;
      await list();
      result=remote.get(book.id)?.f||await multipart(name,data);
    }
    try{return {...result,eTag:await verify(result,data)};}
    catch(e){throw failure('上傳後核對失敗。'+(e.safe?e.message:'請重新整理再核對。'));}
  }
  async function fetchBook(id){
    const {f,marker}=remote.get(id);
    const {data,tag}=await read(f.id);
    const parsed=readArchive(data),book=parsed.records[0];
    if(parsed.records.length!==1||book.id!==id||book.deletedAt||!tag)throw failure('書檔格式錯誤，無法開啟。');
    let pos=parsed.positions[id]||0;
    if(marker){
      const saved=(await read(marker.id)).data;
      if(saved.tag===tag&&Number.isFinite(saved.pos)&&saved.pos>=0&&saved.pos<=1)pos=saved.pos;
    }
    return {book,tag,pos,file:f.id,marker};
  }
  const catalogName='hill-shelf.json';
  let catalog={},catalogFile=null,dirty=new Map(),indexError='';
  const describe=b=>({title:titleOf(b),author:b.author||'',category:b.category});
  function validEntry(b){
    return b&&typeof b.title==='string'&&typeof b.author==='string'&&typeof b.category==='string'&&
      b.category.length<=4096&&b.category.split(divider).every(part=>part.trim());
  }
  function indexBook(b){
    const entry=describe(b),id=cloudID(b);
    if(JSON.stringify(entry)===JSON.stringify(catalog[id]))return;
    dirty.set(id,entry);
    if(remote.has(id))Object.assign(remote.get(id),entry);
  }
  async function writeCatalog(){
    if(!dirty.size||indexError)return;
    const entries={...catalog,...Object.fromEntries(dirty)};
    try{
      const f=catalogFile?await upload(item(catalogFile.id)+'/content',entries,{'If-Match':catalogFile.eTag}):
        await upload(pathFor(catalogName)+'?@microsoft.graph.conflictBehavior=fail',entries);
      if(!f.id||!f.eTag)throw failure('未取得書目版本。');
      catalogFile=f;catalog=entries;dirty.clear();
    }catch{indexError='書櫃分類未更新，請重新整理。';}
  }
  async function list(){
    let url=item(root)+'/children?$select=id,name,eTag',files=[];
    while(url){
      const page=await api(url);
      files.push(...page.value);
      url=page['@odata.nextLink'];
    }
    indexError='';
    const byName=new Map(files.map(f=>[f.name,f]));
    const file=byName.get(catalogName);
    if(!file){catalogFile=null;catalog={};}
    else if(!catalogFile||file.id!==catalogFile.id||!file.eTag||file.eTag!==catalogFile.eTag){
      try{
        const {data,tag}=await read(file.id);
        if(!tag||!data||typeof data!=='object'||Array.isArray(data))throw Error();
        catalog=Object.fromEntries(Object.entries(data).filter(([id,b])=>uuid.test(id)&&validEntry(b)));
        catalogFile={id:file.id,eTag:tag};
      }catch{indexError='無法讀取書櫃分類，請重新整理。';}
    }
    remote=new Map();
    for(const f of files){
      const match=/^hill-(.{36})-(.+)\.json$/i.exec(f.name);
      if(!match||!uuid.test(match[1]))continue;
      const id=match[1];
      const entry=dirty.get(id)||catalog[id]||{title:match[2],author:'',category:id==='7b219c64-bad4-48ac-95fd-e54877dd429a'?'散文':'其他'};
      remote.set(id,{f,marker:byName.get('place-'+id+'.json'),title:entry.title,author:entry.author,category:entry.category});
    }
    renderLibrary();
    message('');
  }
  function shelf(local){
    if(!account||el('tools').hidden)return local;
    const ids=new Set(books.map(cloudID)),result=local.slice();
    for(const [id,b] of remote){
      if(!ids.has(id))result.push({id,title:b.title,author:b.author,category:b.category,cloudOnly:true});
    }
    return result;
  }
  function openRemote(id){
    return action(async()=>{
      const origin=currentCategory;
      $('status').textContent='正在讀取…';
      try{
        const entry=await fetchBook(id);
        if(currentBook||currentCategory!==origin)return;
        opened=entry;
        indexBook(entry.book);
        el('sync').hidden=true;
        openBook(entry.book);
        $('status').textContent='';
        await writeCatalog();
        paint();
      }finally{
        if($('status').textContent==='正在讀取…')$('status').textContent='';
      }
    });
  }
  async function connect(user){
    account=user;lastProblem='';synced=false;
    el('out').hidden=false;
    el('login').hidden=true;
    el('tools').hidden=true;
    message('正在連接 OneDrive…');
    try{
      root=(await api('special/approot')).id;
      if(!root)throw failure('找不到書房資料夾。');
      await list();
      el('user').textContent=user.username;
      el('backup').append($('backup-open'));
      el('tools').hidden=false;renderLibrary();
      syncLabel();
      if(!setting(ownerKey,'')&&identity()){
        if(confirm('將本機已儲存的藏書、排版與進度自動備份到 '+user.username+'？日後登入同一帳戶會自動備份，回收站除外。')){
          save(ownerKey,identity());
        }else save(ownerKey,'paused');
        syncLabel();
      }
      if(linked()){message('正在同步…');schedule(100);}
      else message('自動備份未啟用，可在此啟用。',true);
    }catch(e){el('login').hidden=false;throw e;}
  }
  async function init(){
    app=new msal.PublicClientApplication({auth:{clientId:siteClient,authority:'https://login.microsoftonline.com/consumers',
      redirectUri:window.location.origin+window.location.pathname.replace(/[^/]*$/,'')+'onedrive.html'},
      cache:{cacheLocation:'localStorage'}});
    await app.initialize();
    el('login').hidden=false;
    message('');
    const cached=app.getActiveAccount();
    if(cached)await connect(cached);
  }
  el('login').onclick=()=>action(async()=>{
    const result=await app.loginPopup({scopes,prompt:'select_account'});
    app.setActiveAccount(result.account);
    await connect(result.account);
  });
  el('out').onclick=()=>action(async()=>{
    await app.clearCache({account});
    app.setActiveAccount(null);
    account=root=null;
    el('user').textContent='';el('destination').textContent='';pick.replaceChildren();
    catalog={};catalogFile=null;dirty.clear();indexError=lastProblem='';synced=false;
    remote.clear();unresolved.clear();shown.clear();clearTimeout(backupTimer);
    renderLibrary();
    el('tools').hidden=el('out').hidden=true;
    el('login').hidden=false;
    message('');
  });
  el('refresh').onclick=()=>action(async()=>{lastProblem='';message('正在更新…');await list();await writeCatalog();schedule(100);});
  function schedule(delay=1000){
    if(!allowed())return;
    if(delay>=30000&&backupTimer)return;
    clearTimeout(backupTimer);
    backupTimer=setTimeout(()=>{
      backupTimer=null;
      if(!allowed())return;
      if(busy||pending||!shelfReady||opened){waiting=true;return;}
      waiting=false;
      action(backup);
    },delay);
  }
  async function reconcile(file,book,pos,hash){
    const {data,tag}=await read(file.id);
    if(data?.format!=='camellia-hill-v2'||data.books?.length!==1||data.books[0]?.id!==book.id||!tag)throw failure('無法確認雲端書檔身分，未覆寫。');
    file.eTag=tag;
    if(JSON.stringify(data.books[0])!==JSON.stringify(book)||data.progress?.[book.id]!==pos)return false;
    mark(book.id,{owner:identity(),file:file.id,tag,hash,pos});
    return true;
  }
  function edition(source,defaults){
    const book={...source,id:cloudID(source),layout:layoutOf(source.layout||defaults)};
    if(isSample(source)&&book.edited===undefined)book.edited=displayText(source);
    return book;
  }
  function noteConflict(book,hash,file){
    const id=book.id,owner=identity(),tag=file?.eTag||'',fileID=file?.id||'';
    const key=JSON.stringify([owner,id,hash,fileID,tag]);
    unresolved.set(id,{owner,id,hash,fileID,tag,key,title:titleOf(book)});
  }
  function ask(force=false){
    if(!allowed()||choice.open||currentBook||document.querySelector('dialog[open]'))return;
    const c=Array.from(unresolved.values()).find(x=>force||!shown.has(x.key));
    if(!c)return;
    selected=c;shown.add(c.key);
    el('choice-book').textContent='《'+c.title+'》';
    el('choice-note').textContent=c.fileID?
      '將以本機已儲存的正文、排版及閱讀進度，覆寫 '+account.username+' 的 OneDrive 版本。稍後處理會保留兩邊的版本。':
      '在 '+account.username+' 的 OneDrive 找不到這本書。要用本機版重新建立雲端書檔嗎？';
    el('replace').textContent=c.fileID?'使用本機版覆寫':'重新備份';
    choice.showModal();
  }
  el('resolve').onclick=()=>ask(true);
  el('later').onclick=()=>{choice.close();selected=null;};
  choice.oncancel=()=>{selected=null;};
  el('replace').onclick=()=>action(async()=>{
    const c=selected;
    selected=null;choice.close();
    if(!c||!allowed()||identity()!==c.owner)throw failure('帳戶已變更，未覆寫。');
    clearTimeout(backupTimer);
    lastProblem='';message('正在核對《'+c.title+'》…');
    const source=(await storedBooks()).find(b=>!b.removedSample&&!b.deletedAt&&cloudID(b)===c.id);
    const book=source&&edition(source,setting('hill-layout',defaultLayout));
    const pos=source&&(setting('jj-progress',progress)[source.id]||0);
    if(!book||await digest(book)!==c.hash){
      schedule(50);throw failure('本機版本已變更，請重新確認。');
    }
    await list();
    const file=remote.get(c.id)?.f;
    if((file?.id||'')!==c.fileID||(file&&(!c.tag||(await api(item(file.id)+'?$select=eTag')).eTag!==c.tag))){
      schedule(50);throw failure('雲端版本已變更，請重新確認。');
    }
    if(!allowed()||identity()!==c.owner)throw failure('帳戶已變更，未覆寫。');
    const data=archive(book,pos);
    if(new Blob([JSON.stringify(data)]).size>100000000)throw failure('書檔超過線上閱讀大小限制。');
    message('正在儲存《'+c.title+'》…');
    let saved;
    if(file){
      await upload(item(file.id)+'/content',data,{'If-Match':c.tag});
      saved={id:file.id,eTag:await verify(file,data)};
    }else saved=await add(book,pos);
    mark(c.id,{owner:c.owner,file:saved.id,tag:saved.eTag,hash:c.hash,pos});
    unresolved.delete(c.id);
    indexBook(book);await writeCatalog();await list();
    lastProblem='';synced=false;
    message('《'+c.title+'》已用本機版備份並核對。',true);
    schedule(1100);
  });
  async function backup(){
    const all=await storedBooks();
    const active=all.filter(b=>!b.deletedAt&&!b.removedSample);
    unresolved.clear();
    if(!active.length){synced=true;lastProblem='';message('');return;}
    let count=0,conflicts=0,failed=0;
    const errors=new Set();
    const positions=setting('jj-progress',progress),defaults=setting('hill-layout',defaultLayout);
    for(const b of active){
      if(!allowed())return;
      const id=cloudID(b),pos=positions[b.id]||0;
      const book=edition(b,defaults);
      let stage='整理本機書檔';
      try{
        const hash=await digest(book);
        const old=stateOf(id),file=remote.get(id)?.f;
        const conflict=()=>{conflicts++;noteConflict(book,hash,file);};
        if(old?.hash===hash&&old.pos===pos&&old.owner===identity()){
          if(file&&!catalog[id]&&file.id===old.file&&file.eTag===old.tag)indexBook(book);
          if(!file)conflict();
          continue;
        }
        if(!file&&old?.owner===identity()){conflict();continue;}
        stage='核對既有雲端書檔';
        if(file&&(!old?.tag||old.owner!==identity()||old.file!==file.id)){
          if(await reconcile(file,book,pos,hash)){indexBook(book);count++;}else conflict();
          continue;
        }
        if(!allowed())return;
        message('正在備份《'+titleOf(book)+'》…');
        stage='上傳書檔';
        let saved;
        if(!file)saved=await add(book,pos);
        else{
          const info=await api(item(file.id)+'?$select=eTag');
          if(info.eTag!==old.tag){
            stage='核對雲端版本';
            if(await reconcile(file,book,pos,hash)){indexBook(book);count++;}else conflict();
            continue;
          }
          if(!allowed())return;
          if(old.hash===hash){
            const marker=await upload(pathFor('place-'+id+'.json'),{tag:old.tag,pos});
            remote.get(id).marker=marker;
            mark(id,{...old,pos});
            continue;
          }
          const data=archive(book,pos);
          if(!allowed())return;
          if(new Blob([JSON.stringify(data)]).size>100000000)throw failure('書檔超過線上閱讀大小限制。');
          saved=await upload(item(file.id)+'/content',data,{'If-Match':old.tag});
          stage='上傳後核對';
          saved.eTag=await verify(file,data);
        }
        mark(id,{owner:identity(),file:saved.id,tag:saved.eTag,hash,pos});
        indexBook(book);
        count++;
      }catch(e){
        failed++;
        errors.add(e.safe?e.message:stage+'失敗（'+(e.name||'Error')+'）。');
      }
    }
    await writeCatalog();
    if(count||failed){
      const problem=indexError;
      try{await list();}catch(e){if(!failed)throw e;}
      if(problem&&dirty.size)indexError=problem;
    }
    synced=!failed&&!conflicts;
    if(synced)lastProblem='';
    if(failed||conflicts)message((count?'已備份 '+count+' 本。':'')+(conflicts?conflicts+' 本雲端版本有變動，未覆寫。':'')+(failed?failed+' 本未完成備份。'+[...errors].join(' '):''),false,true);
    else if(count)message('已備份並核對 '+count+' 本藏書。',true);
    else message('');
    if(conflicts)ask();
  }
  el('auto').onclick=()=>{
    if(busy||!identity())return;
    if(linked()){
      save(ownerKey,'paused');unresolved.clear();lastProblem='';clearTimeout(backupTimer);message('已暫停自動備份。',true);
    }else if(confirm('將本機藏書、排版與進度自動備份到 '+account.username+'？')){
      save(ownerKey,identity());schedule(0);
    }
    syncLabel();paint();
  };
  const local=el('local'),pick=el('pick'),copy=el('copy');
  function retrieve(id=''){
    if(!shelfReady||busy)return;
    pick.replaceChildren(new Option('選擇雲端藏書',''));
    for(const [id,{title}] of remote)pick.append(new Option(title,id));
    pick.value=id;copy.disabled=!id;
    el('destination').textContent=account.username;
    local.showModal();
  };
  el('choose').onclick=()=>retrieve();
  pick.onchange=()=>{copy.disabled=!pick.value;};
  copy.onclick=()=>action(async()=>{
    const id=pick.value;
    if(!remote.has(id))return;
    local.close();
    message('正在取回書檔…');
    const {book,tag,pos,file}=await fetchBook(id);
    const existing=books.find(b=>cloudID(b)===id);
    if(currentBook)throw failure('請先返回書櫃。');
    if(existing&&!confirm('本機已有《'+titleOf(existing)+'》。要用雲端版取代本機的正文、排版和進度嗎？')){message('');return;}
    if((await storedBooks()).some(b=>cloudID(b)===id)&&!existing)throw failure('本機書櫃已變更，請重新載入再取回。');
    const restored={...book,id:existing?.id||id,layout:layoutOf(book.layout)};
    await storeBooks([restored]);
    if(existing)books[books.indexOf(existing)]=restored;else books.push(restored);
    categories=completePaths([...categories,restored.category]);
    save('jj-categories',categories);
    progress[restored.id]=pos;save('jj-progress',progress);
    unresolved.delete(id);
    mark(id,{owner:identity(),file,tag,hash:await digest({...restored,id}),pos});
    renderLibrary();queueBackup();
    message('《'+titleOf(book)+'》已取回本機。',true);
  });
  el('add').onclick=()=>{if(!busy&&!pending)el('file').click();};
  el('file').onchange=()=>action(async()=>{
    const file=el('file').files[0];el('file').value='';
    if(!file)return;
    message('正在匯入並核對雲端書檔…');
    if(!/\.(epub|txt|md)$/i.test(file.name))throw failure('請選擇 EPUB、TXT 或 Markdown。');
    const record=/\.epub$/i.test(file.name)?await importEpub(file,'auto'):{content:(await decode(file)).trimEnd()};
    if(!record.content.trim()||record.content.includes('\u0000'))throw failure('書檔沒有可讀文字。');
    const incoming={id:crypto.randomUUID(),category:'其他',title:record.title||file.name.replace(/\.[^.]+$/,''),
      author:record.author||'',content:record.content,front:!!record.front,layout:importStyle(record,'auto')};
    await add(incoming);indexBook(incoming);await writeCatalog();
    await list();message('已存入 OneDrive，讀回核對成功。',true);
  });
  function flush(){
    clearTimeout(timer);
    const state=opened;
    if(!state?.dirty)return;
    state.dirty=false;
    const {tag,pos}=state;
    pending++;
    message('正在同步閱讀進度…');
    queue=queue.then(async()=>{
      const marker=await upload(pathFor('place-'+state.book.id+'.json'),{tag,pos});
      if(!state.marker){state.marker=marker;if(remote.has(state.book.id))remote.get(state.book.id).marker=marker;}
      if(opened===state)el('sync').textContent='OneDrive · 進度已同步';
      message('');
    }).catch(()=>{
      state.dirty=true;
      message('進度未同步，請檢查網路或重新登入。',false,true);
      if(opened===state)el('sync').textContent='進度未同步，請檢查網路。';
    }).finally(()=>{pending--;if(waiting)schedule();});
  }
  document.addEventListener('visibilitychange',()=>{if(document.hidden)flush();});
  window.addEventListener('pagehide',flush);
  window.addEventListener('online',()=>schedule());
  action(init);
  return {
    schedule,shelf,open:openRemote,retrieve,
    owns:b=>!!opened&&opened.book===b,ratio:()=>opened.pos,
    position(pos){
      if(pos===opened.pos&&!opened.dirty)return;
      opened.pos=pos;opened.dirty=true;
      clearTimeout(timer);timer=setTimeout(flush,1200);
    },
    leave(){flush();opened=null;el('sync').hidden=true;if(waiting)schedule();},
    async commit(book){
      const state=opened;
      try{
        const file=await api(item(state.file)+'?$select=eTag');
        if(file.eTag!==state.tag)throw failure('另一台裝置已修改書檔，請先匯出編輯稿。');
        const saved=await upload(item(state.file)+'/content',archive(book,state.pos),{'If-Match':state.tag});
        if(!saved.eTag)throw failure('無法確認雲端版本，請先匯出編輯稿。');
        state.tag=saved.eTag;
        indexBook(book);await writeCatalog();paint();
        el('sync').textContent='OneDrive · 書檔已儲存';
      }catch(e){throw new Error(explain(e));}
    }
  };
})();
