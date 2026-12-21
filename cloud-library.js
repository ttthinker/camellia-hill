'use strict';
driveTrial=(()=>{
  const el=name=>$('od-'+name);
  const graph='https://graph.microsoft.com/v1.0/me/drive/';
  const scopes=['https://graph.microsoft.com/Files.ReadWrite.AppFolder'];
  const siteClient='a4248160-f265-41d7-8da5-dc2cbdb99b80';
  const uuid=/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;

  let app,account,root,opened,timer,busy=false,saving=false;
  let remote=new Map(),catalogFile=null,paths=[],lastList=0;
  const catalogName='hill-shelf.json';
  const owner=()=>account?.homeAccountId;
  let warning='';
  function message(text,error=false){
    el('msg').textContent=text||warning;
    el('state').textContent=error?'連線異常':busy?'處理中':shelfReady?'OneDrive':'登入 OneDrive';
    el('more').dataset.state=error?'error':'normal';
    if(!shelfReady)$('cloud-note').textContent=text||'登入 OneDrive，開啟你的雲端書櫃。';
    if(error)$('status').textContent=text;
    else if(!busy&&shelfReady)$('status').textContent=text||warning;
  }
  const loginHint='請使用 Microsoft 個人帳號登入。每個帳號都有獨立書櫃。';
  function loginButtons(disabled){
    $('cloud-login').disabled=el('login').disabled=disabled;
  }
  async function connecting(fn){
    loginButtons(true);
    const slow=setTimeout(()=>{
      message('仍在等待回應。請確認 Microsoft 登入視窗已完成授權，或重新載入後再試。');
      $('cloud-retry').hidden=false;
    },30000);
    try{return await fn();}
    finally{clearTimeout(slow);$('cloud-retry').hidden=true;loginButtons(false);}
  }
  async function run(fn,opening=false){
    if(busy||saving)throw failure('正在處理上一項操作，請稍候再試。');
    busy=true;message('正在連接 OneDrive…');
    try{if(!opening)await pendingHistory;const result=await fn();busy=false;message(typeof result==='string'?result:'');return result;}
    catch(e){busy=false;const msg=explain(e);message(msg,true);throw failure(msg);}
  }
  function action(fn){return run(fn).catch(()=>{});}
  const failure=text=>Object.assign(new Error(text),{safe:true});
  const explain=e=>e?.safe?e.message:({
    user_cancelled:'已取消登入。',popup_window_error:'請允許本站開啟彈出式視窗，再重新登入。',
    empty_window_error:'無法開啟登入視窗。請允許彈出式視窗，或改用 Safari 或 Chrome 開啟本站。',
    monitor_popup_timeout:'登入逾時。請在瀏覽器允許彈出式視窗後重試。',
    access_denied:'未取得 OneDrive 授權。請使用 Microsoft 個人帳號並允許存取應用程式資料夾。',
    interaction_required:'授權已失效，請重新登入。',login_required:'請重新登入。',
    invalid_client:'請核對應用程式 ID 和 SPA 重新導向網址。'
  }[e?.errorCode]||'連線失敗。請檢查網路、應用程式 ID、SPA 網址與 Microsoft 權限後重試。');
  const transport=msg=>Object.assign(failure(msg),{transport:true});
  const checkedURL=(value,label)=>{
    try{const u=new URL(value);if(u.protocol==='https:')return u.href;}catch{}
    throw failure(label+'未取得有效網址。');
  };
  async function api(path,options={}){
    const url=new URL(path,graph);
    if(url.origin!=='https://graph.microsoft.com'||!url.pathname.startsWith('/v1.0/'))throw failure('無效的檔案位址。');
    if(!owner()||app.getActiveAccount()?.homeAccountId!==owner())throw failure('登入帳戶已變更，請重新整理。');
    let auth;
    try{auth=await app.acquireTokenSilent({account,scopes});}
    catch{throw failure('無法取得授權，請檢查網路或重新登入。');}
    let res;try{res=await fetch(url.href,{...options,redirect:'error',cache:'no-store',credentials:'omit',
      headers:{Authorization:'Bearer '+auth.accessToken,...options.headers}});}catch{throw transport((options.method==='PUT'?'上傳':'OneDrive 請求')+'沒有收到回應。');}
    if(res.status===400)throw Object.assign(failure('OneDrive 拒絕了請求（HTTP 400）。'),{status:400});
    if(!res.ok)throw failure(({
      401:'授權已失效，請重新登入。',403:'請核對 OneDrive 帳戶與 Files.ReadWrite.AppFolder 權限。',
      404:'找不到雲端檔案或資料夾，請重新整理。',409:'檔案已存在，請重新整理。',
      412:'另一台裝置已修改這本書。未覆寫雲端版本，請先匯出編輯稿。',
      429:'請稍候再試。',507:'OneDrive 空間不足。'
    }[res.status]||'OneDrive 暫時無法使用。')+' ('+res.status+')');
    if(res.status===204)return null;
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
    if(JSON.stringify(check.data)!==expected)throw failure('讀回內容不一致，請重新整理確認雲端版本。');
    return info.eTag;
  }
  // Use the pre-authorized upload URL without forwarding the Graph access token.
  async function multipart(name,data,proof=false,check=()=>{}){
    const session=await api(item(root)+':/'+encodeURIComponent(name)+':/createUploadSession',{
      method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({item:{name,'@microsoft.graph.conflictBehavior':proof?'replace':'fail'}})
    });
    const url=checkedURL(session.uploadUrl,'分段上傳');
    const bytes=proof?data:new TextEncoder().encode(JSON.stringify(data)),step=320*1024*(proof?20:1);
    const total=proof?bytes.size:bytes.length;
    for(let off=0;off<total;off+=step){
      check(off,total);
      const end=Math.min(off+step,total);
      let res;
      try{res=await fetch(url,{method:'PUT',credentials:'omit',referrerPolicy:'no-referrer',
        headers:{'Content-Range':'bytes '+off+'-'+(end-1)+'/'+total},body:bytes.slice(off,end)});}
      catch{throw transport('分段上傳中斷。');}
      if(!res.ok)throw failure('分段上傳失敗（HTTP '+res.status+'）。');
      if(end===total){const file=await res.json();if(file.id)return file;}
    }
    throw failure('分段上傳未完成。');
  }
  async function uploadProof(book,name,file,progress=()=>{}){
    const state=opened;
    if(!state||state.book!==book||state.owner!==owner()||!uuid.test(book.id)||name!=='proof-'+book.id+'.pdf'||file.type!=='application/pdf'||!file.size)
      throw failure('請重新開啟 OneDrive 書籍。');
    const tag=state.tag;
    const verify=async stage=>{
      let info;
      try{info=await api(item(state.file)+'?$select=id,eTag');}
      catch(e){if(e.status===400)throw failure(stage+'核對書檔版本失敗（HTTP 400）。');throw e;}
      if(state!==opened||state.owner!==owner()||!tag||info.eTag!==tag||state.tag!==tag)
        throw failure('雲端書籍已變動，請重新整理後再校對。');
    };
    const send=async chunks=>{
      progress(0,file.size);
      if(!chunks)return api(pathFor(name),{
        method:'PUT',headers:{'Content-Type':'text/plain'},body:file
      });
      return multipart(name,file,true,(off,total)=>{
        if(state!==opened||state.owner!==owner()||state.tag!==tag)throw failure('雲端書籍已變動。');
        progress(off,total);
      });
    };
    let chunks=file.size>16*1024*1024,saved;
    await verify('上傳前');
    for(let attempt=0;attempt<2;attempt++){
      try{saved=await send(chunks);break;}
      catch(e){
        // Only retry a rejected Graph request, never an ambiguous transfer.
        if(e.status!==400)throw e;
        if(attempt||file.size>250000000)
          throw failure((chunks?'建立校樣分段上傳工作階段':'直接上傳校樣')+'失敗（HTTP 400）。');
        await verify('重試前');
        chunks=!chunks;
      }
    }
    if(!saved?.id||saved.name!==name||saved.size!==file.size)throw failure('無法核實校樣大小，請重試。');
    await verify('上傳後');
  }
  const upload=(path,data,headers={})=>api(path,{method:'PUT',headers:{'Content-Type':'text/plain',...headers},body:JSON.stringify(data)});
  const pathFor=name=>item(root)+':/'+encodeURIComponent(name)+':/content';
  const nameFor=b=>'hill-'+b.id+'-'+(titleOf(b).replace(/[\\/:*?"<>|#%\x00-\x1f]/g,'_').slice(0,75).replace(/[\uD800-\uDBFF]$/,'')||'書')+'.json';
  function archive(book,pos=0){
    const a=bookArchive(book);
    a.progress={[book.id]:pos};
    try{readArchive(a);}catch{throw failure('書檔的排版資料無法通過檢查。');}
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
  const validPath=v=>typeof v==='string'&&v.length<=4096&&v.split(divider).every(x=>x.trim());
  const describe=b=>({title:b.title,author:b.author||'',category:b.category,deletedAt:b.deletedAt||null});
  const validEntry=b=>b&&typeof b.title==='string'&&typeof b.author==='string'&&validPath(b.category);
  function present(){
    books=Array.from(remote,([id,x])=>({id,...describe(x),cloudOnly:true}));
    categories=completePaths([...paths,...books.map(b=>b.category)]);
    if(!categories.length)categories=defaults.slice();
    if(!books.some(b=>b.id===latest&&!b.deletedAt))latest='';
    renderLibrary();
  }
  // The catalogue indexes the cloud files. It never contains the manuscript.
  async function writeCatalog(next=categories){
    const data={_paths:completePaths(next)};
    for(const [id,x] of remote)data[id]={...describe(x),tag:x.broken?'retry':x.f.eTag};
    if(catalogFile&&(await api(item(catalogFile.id)+'?$select=eTag')).eTag!==catalogFile.eTag)
      throw failure('其他裝置已更新書櫃。請重新整理核對已儲存的書檔。');
    const f=catalogFile?await upload(item(catalogFile.id)+'/content',data,{'If-Match':catalogFile.eTag}):
      await upload(pathFor(catalogName)+'?@microsoft.graph.conflictBehavior=fail',data);
    if(!f.id||!f.eTag)throw failure('書櫃版本未確認，請重新整理。');
    catalogFile=f;paths=data._paths;
  }
  // A single in-memory manuscript, never persisted. Always revalidate both
  // file identifiers and eTags against the active OneDrive account.
  let recentBody=null,recentMarker=null;
  async function readCurrent(file,cache){
    const accountId=owner(),info=await metadata(file);
    if(cache&&cache.owner===accountId&&cache.file===file&&info.eTag&&cache.tag===info.eTag)return cache;
    return {...await read(file,info),file,owner:accountId};
  }
  async function readPlace(entry){
    // Leaving a book can still be creating its marker. The body need not wait.
    if(entry.writingPlace)await entry.writingPlace;
    const marker=entry.marker;
    if(!marker)return null;
    try{
      const place=await readCurrent(marker.id,recentMarker);
      marker.eTag=place.tag;
      recentMarker=place;
      return place.data;
    }catch{return false}
  }
  async function fetchBook(id,entry=remote.get(id),includeMarker=true,opening=false){
    if(!entry)throw failure('此書已移除，請重新整理。');
    const {f}=entry;
    const [body,place]=await Promise.all([
      readCurrent(f.id,recentBody),includeMarker?readPlace(entry):null
    ]);
    const {data,tag}=body;
    let parsed;
    try{parsed=readArchive(data);}catch{throw failure('無法讀取《'+entry.title+'》的排版資料。');}
    const book=parsed.records[0];
    if(parsed.records.length!==1||book.id!==id||!tag||body.owner!==owner())throw failure('書檔識別或版本不符，未寫入。');
    if(opening||opened?.book.id===id)recentBody=body;
    let pos=parsed.positions[id]||0;
    if(place===false)warning='暫時無法載入書籤，已使用書檔內的閱讀進度。';
    if(place&&place.tag===tag&&Number.isFinite(place.pos)&&place.pos>=0&&place.pos<=1)pos=place.pos;
    return {book,tag,pos,file:f.id,marker:entry.marker,owner:owner()};
  }
  async function list(){
    let url=item(root)+'/children?$select=id,name,eTag,lastModifiedDateTime',files=[];
    while(url){
      const page=await api(url);
      files.push(...page.value);url=page['@odata.nextLink'];
    }
    const byName=new Map(files.map(f=>[f.name,f]));
    const cat=byName.get(catalogName);
    let data={};
    if(cat){
      const saved=await read(cat.id);
      if(!saved.tag||!saved.data||Array.isArray(saved.data)||typeof saved.data!=='object')throw failure('書櫃索引無法讀取，未改動書檔。');
      cat.eTag=saved.tag;data=saved.data;
    }
    const next=new Map();
    let recent='',stamp='',broken=0;
    for(const f of files){
      const match=/^hill-(.{36})-(.+)\.json$/i.exec(f.name);
      if(!match||!uuid.test(match[1]))continue;
      const id=match[1];
      if(next.has(id))throw failure('雲端有重複的書籍編號，請先保留兩份書檔並檢查。');
      const meta=validEntry(data[id])?data[id]:{title:match[2],category:'其他',author:''};
      const marker=byName.get('place-'+id+'.json');
      const entry={...describe(meta),f,marker,history:byName.get(historyName(id))};
      // A different writer can change the book without updating the index.
      if(!validEntry(data[id])||meta.tag&&meta.tag!==f.eTag){
        try{
          const fresh=await fetchBook(id,entry,false);
          Object.assign(entry,describe(fresh.book));f.eTag=fresh.tag;
        }catch{entry.broken=true;broken++;}
      }
      next.set(id,entry);
      if(!entry.deletedAt&&marker?.lastModifiedDateTime>stamp){stamp=marker.lastModifiedDateTime;recent=id;}
    }
    warning=broken?broken+' 本書的資料未能核對，其他藏書仍可開啟。':'';
    catalogFile=cat;remote=next;
    paths=Array.isArray(data._paths)?data._paths.filter(validPath):defaults.slice();
    if(recent)latest=recent;
    lastList=Date.now();present();
  }
  function assertReady(){
    if(!shelfReady||!owner()||app.getActiveAccount()?.homeAccountId!==owner())throw failure('請先登入 OneDrive。');
  }
  // The head is a checkpoint for external edits while the reader is closed.
  // Three distinct preceding editions are exposed for recovery.
  const historyName=id=>'versions-'+id+'.json';
  const historyError=()=>failure('版本紀錄無法核對，已保留原有備份。');
  function edition(book){
    const {category,deletedAt,...rest}=book;
    const stable=readArchive(archive({...rest,layout:rest.layout||layoutOf({}),category:'其他'},0)).records[0];
    delete stable.category;delete stable.deletedAt;
    if(stable.edited===displayText({...stable,edited:undefined}))delete stable.edited;
    for(const key of ['runs','align','blocks','pageBreaks','pageJoins','outline'])
      if(stable[key]&&!Object.keys(stable[key]).length)delete stable[key];
    if(!stable.front)delete stable.front;
    return stable;
  }
  function restoreEdition(state,record){
    const book={...record.book,category:state.book.category,deletedAt:state.book.deletedAt};
    if(book.id!==state.book.id)throw historyError();
    return readArchive(archive({...book,layout:book.layout||layoutOf({})},0)).records[0];
  }
  async function readHistory(state){
    const id=state.book.id,entry=remote.get(id);
    if(!entry||state.owner!==owner())throw historyError();
    if(!entry.history)return {records:[]};
    const {data,tag}=await read(entry.history.id);
    entry.history.eTag=tag;
    if(!tag||data?.bookId!==id||!Array.isArray(data.records)||!data.records.length||data.records.length>4)throw historyError();
    for(const record of data.records){
      if(!Number.isSafeInteger(record?.time)||record.book?.id!==id)throw historyError();
    }
    return {tag,records:data.records};
  }
  async function checkpoint(state,previous){
    const id=state.book.id,entry=remote.get(id);
    if(!entry||state.owner!==owner())throw historyError();
    if(entry.checkedTag===state.tag)return;
    // Store only version identifiers in the tab. Avoid fetching four copies on an unchanged reload.
    const key='hill-versions-'+id;
    const stamp=()=>JSON.stringify([state.owner,state.file,state.tag,entry.history?.id,entry.history?.eTag]);
    try{
      if(entry.history?.eTag&&sessionStorage.getItem(key)===stamp()){
        entry.checkedTag=state.tag;return;
      }
    }catch{}
    const history=await readHistory(state);
    const records=history.records.slice();
    function append(book){
      const head=records[0];
      if(head&&JSON.stringify(edition(head.book))===JSON.stringify(edition(book)))return;
      records.unshift({time:Date.now(),book:JSON.parse(JSON.stringify(book))});
    }
    if(!records.length&&previous)append(previous);
    append(state.book);
    if(records[0]!==history.records[0]){
      const data={bookId:id,records:records.slice(0,4)};
      if(new Blob([JSON.stringify(data)]).size>100000000)throw failure('版本紀錄超過容量限制，未覆寫。');
      const current=await api(item(state.file)+'?$select=eTag');
      if(state.owner!==owner()||current.eTag!==state.tag)throw failure('書檔已有更新，請重新整理。');
      const f=entry.history?await upload(item(entry.history.id)+'/content',data,{'If-Match':history.tag}):
        await upload(pathFor(historyName(id))+'?@microsoft.graph.conflictBehavior=fail',data);
      entry.history={id:f.id,eTag:f.eTag};
      entry.history.eTag=await verify(f,data);
    }
    entry.checkedTag=state.tag;
    try{sessionStorage.setItem(key,stamp())}catch{}
  }
  async function keepVersion(state,previous){
    try{await checkpoint(state,previous);state.historyWarning=''}
    catch(e){state.historyWarning='最新書稿已載入，版本紀錄尚未備份。'+explain(e)}
  }
  async function versions(){
    const state=opened;
    if(!state||busy||saving)throw failure('請稍候再試。');
    await state.ready;
    await checkpoint(state);
    const {records}=await readHistory(state);
    if(opened!==state||!records.length||JSON.stringify(edition(records[0].book))!==JSON.stringify(edition(state.book)))
      throw failure('已有更新，請重新整理。');
    return records.slice(1).map(record=>({time:record.time,title:record.book.title,restore:async()=>{
      if(state!==opened||state.book!==currentBook||draftKey()!==beforeDraft)throw failure('請先儲存目前的修改。');
      const restored=restoreEdition(state,record);
      const pos=readingAnchor(restored);
      await driveTrial.commit(restored);
      stopLayout();studio.close();
      state.book=restored;displayBook(restored,pos);remember();
      showHistoryWarning(state);
    }}));
  }
  function showHistoryWarning(state){
    if(state.historyWarning&&opened===state){el('sync').textContent=state.historyWarning;el('sync').hidden=false;}
  }
  // Do the expensive history work after rendering. Writes and account changes
  // still wait on this barrier; ordinary page turns and opens never do.
  let pendingHistory=Promise.resolve();
  async function openRemote(id){
    let ready;
    await run(async()=>{
      assertReady();
      const origin=currentCategory;
      $('status').textContent='正在從 OneDrive 讀取…';
      const state=await fetchBook(id,remote.get(id),true,true);
      if(currentBook||origin!==currentCategory)return;
      const entry=remote.get(id);
      delete entry.broken;Object.assign(entry,describe(state.book));entry.f.eTag=state.tag;
      if(state.book.deletedAt){present();throw failure('這本書已移至回收站。');}
      opened=state;latest=id;
      try{sessionStorage.setItem('hill-open',JSON.stringify([owner(),id]))}catch{}
      el('sync').hidden=true;$('status').textContent='';
      // Keep the pre-correction cloud record independent of the displayed book.
      const snapshot={...state,book:{...state.book}};
      await openBook(state.book,state.book.front&&state.pos===0?-1:undefined);
      if(entry.checkedTag!==state.tag){
        ready=state.ready=pendingHistory=pendingHistory.then(async()=>{
          await new Promise(resolve=>setTimeout(resolve,0));
          await keepVersion(snapshot);
          if(state.tag===snapshot.tag){
            state.historyWarning=snapshot.historyWarning;
            showHistoryWarning(state);
          }
        });
      }
    },true).catch(()=>{});
    await ready;
  }
  async function saveFile(state,book){
    assertReady();
    if(state.owner!==owner()||state.book.id!==book.id)throw failure('帳戶或書籍已變更。');
    const current=await api(item(state.file)+'?$select=eTag');
    if(!state.tag||state.tag!==current.eTag)throw failure('雲端已有其他修改，未覆寫。請先匯出編輯稿，再重新開啟。');
    if(!book.layout)book.layout=layoutOf(defaultLayout);
    const data=archive(book,state.pos);
    if(new Blob([JSON.stringify(data)]).size>100000000)throw failure('書檔超過線上閱讀大小限制。');
    await checkpoint(state);
    const saved=await upload(item(state.file)+'/content',data,{'If-Match':state.tag});
    state.tag=await verify(saved,data);
    if(opened===state||recentBody?.file===state.file)
      recentBody={owner:state.owner,file:state.file,tag:state.tag,data};
    const x=remote.get(book.id);
    x.f.eTag=state.tag;Object.assign(x,describe(book));
    const updated={...state,book};
    await keepVersion(updated);
    state.historyWarning=updated.historyWarning;
  }
  async function change(entries,next){
    return run(async()=>{
      assertReady();
      try{
        for(const {id,fields} of entries){
          const x=remote.get(id),state=await fetchBook(id);
          if(state.tag!==x.f.eTag)throw failure('雲端版本已變更，請重新整理。');
          await saveFile(state,{...state.book,...fields});
        }
        await writeCatalog(next);
        present();
      }catch(e){await list().catch(()=>{});throw e;}
    });
  }
  async function purge(victims){
    return run(async()=>{
      assertReady();
      try{
        for(const b of victims){
          const x=remote.get(b.id),state=await fetchBook(b.id,x,false);
          if(!b.deletedAt||state.book.deletedAt!==b.deletedAt||x.f.eTag!==state.tag)throw failure('回收站已變更，請重新整理。');
          await api(item(x.f.id),{method:'DELETE',headers:{'If-Match':state.tag}});
          remote.delete(b.id);
          if(recentBody?.file===x.f.id)recentBody=null;
          if(x.history)await api(item(x.history.id),{method:'DELETE',headers:{'If-Match':x.history.eTag}});
          if(x.marker?.eTag)await api(item(x.marker.id),{method:'DELETE',headers:{'If-Match':x.marker.eTag}});
        }
        await writeCatalog();
      }finally{present();}
    });
  }
  async function insert(book,pos){
    const f=await add(book,pos);
    remote.set(book.id,{...describe(book),f});
  }
  async function importBooks(additions){
    return run(async()=>{
      assertReady();
      try{
        for(const [i,book] of additions.entries()){
          $('import-status').textContent='正在上傳並核對 '+(i+1)+' / '+additions.length;
          await insert(book,0);
        }
        await writeCatalog([...categories,...additions.map(b=>b.category)]);
      }finally{present();}
    });
  }
  // A legacy database is read only for an explicit import, never for reading.
  async function oldRecords(){
    return new Promise((resolve,reject)=>{
      const req=indexedDB.open('camellia-hill');
      req.onupgradeneeded=()=>{req.transaction.abort();resolve([]);};
      req.onerror=()=>reject(failure('舊書庫讀取失敗。'));
      req.onsuccess=()=>{
        const conn=req.result;
        if(!conn.objectStoreNames.contains('books')){conn.close();resolve([]);return;}
        const read=conn.transaction('books','readonly').objectStore('books').getAll();
        read.onsuccess=()=>resolve(read.result);
        read.onerror=()=>reject(failure('舊書庫讀取失敗。'));
        conn.close();
      };
    });
  }
  function migrateBook(b,layout){
    const id=uuid.test(b.id)?b.id:'74156d75-b4de-4cae-b14d-'+String(samples.findIndex(x=>x.id===b.id)+1).padStart(12,'0');
    const book={...b,id,layout:layoutOf(b.layout||layout)};
    if(isSample(b)&&book.edited===undefined)book.edited=displayText(b);
    return book;
  }
  const equivalent=(a,b)=>JSON.stringify(readArchive(archive(a)).records[0])===JSON.stringify(readArchive(archive(b)).records[0]);
  const migrationKey=()=> 'hill-migration-v1-'+owner();
  async function migrate(file){
    assertReady();
    const previous=setting('hill-drive-owner','');
    if(!file&&previous&&previous!=='paused'&&previous!==owner())throw failure('舊書庫屬於其他 OneDrive 帳戶，請切回原帳戶。');
    let records,positions,names,layout;
    if(file){
      let data;try{data=readArchive(JSON.parse(await file.text()));}catch{throw failure('請選擇海榴書房的 JSON 備份。');}
      ({records,positions,categories:names,defaults:layout}=data);
    }else{
      records=(await oldRecords()).filter(b=>!b.removedSample);
      positions=setting('jj-progress',{});names=setting('jj-categories',[]);layout=setting('hill-layout',defaultLayout);
    }
    if(!records.length&&!names.length){$('migration-note').hidden=true;return '沒有需要移轉的書籍或書櫃。';}
    if(!confirm('將 '+records.length+' 本書（含回收站）及書櫃匯入 '+account.username+' 的 OneDrive？原檔保留，遇到不同版本會先詢問，不會覆寫。'))return '未移轉。';
    await list();
    let added=0,same=0,skipped=0;
    for(const [i,source] of records.entries()){
      message('正在核對 '+(i+1)+' / '+records.length+'…');
      let book=migrateBook(source,layout);
      if(remote.has(book.id)){
        const state=await fetchBook(book.id);
        if(equivalent(book,state.book)){same++;continue;}
        if(!confirm('《'+titleOf(book)+'》與雲端不同。確定將匯入版另存為副本？取消將跳過此書，兩邊原檔都保留。')){skipped++;continue;}
        book={...book,id:crypto.randomUUID(),title:titleOf(book)+'〔移轉副本〕'};
      }
      await insert(book,positions[source.id]||0);added++;
    }
    await writeCatalog([...categories,...names.filter(validPath),...Array.from(remote.values(),b=>b.category)]);
    present();
    if(!file){save(migrationKey(),true);$('migration-note').hidden=true;}
    return '已移轉 '+added+' 本，相同 '+same+' 本，跳過 '+skipped+' 本。原檔已保留。';
  }
  function reset(){
    recentBody=recentMarker=null;
    warning='';clearTimeout(timer);account=root=opened=catalogFile=null;remote.clear();paths=[];
    books=[];categories=[];latest='';progress={};currentCategory=null;shelfReady=false;
    el('user').textContent=$('status').textContent='';
    el('tools').hidden=el('out').hidden=$('migration-note').hidden=true;
    $('cloud-login').hidden=el('login').hidden=false;
    renderLibrary();
  }
  async function connect(user){
    reset();account=user;
    el('user').textContent=user.username;el('out').hidden=false;
    $('cloud-login').hidden=el('login').hidden=true;
    try{
      message('已登入 Microsoft，正在開啟個人 OneDrive 資料夾…');
      root=(await api('special/approot')).id;
      if(!root)throw failure('找不到 OneDrive 書房資料夾。');
      message('正在讀取這個帳號的書櫃…');
      await list();
      shelfReady=true;el('tools').hidden=false;renderLibrary();
      if(el('menu').open)el('menu').close();
      const previous=setting('hill-drive-owner','');
      const other=previous&&previous!=='paused'&&previous!==owner();
      el('migrate').hidden=!!other;
      if(!other&&!setting(migrationKey(),false)){
        try{
          const dbs=await indexedDB.databases();
          $('migration-note').hidden=!dbs.some(x=>x.name==='camellia-hill');
        }catch{$('migration-note').hidden=!previous;}
      }
    }catch(e){$('cloud-login').hidden=el('login').hidden=false;throw e;}
  }
  async function init(){
    app=new msal.PublicClientApplication({auth:{clientId:siteClient,authority:'https://login.microsoftonline.com/consumers',
      redirectUri:window.location.origin+window.location.pathname.replace(/[^/]*$/,'')+'onedrive.html'},
      cache:{cacheLocation:'localStorage'}});
    await app.initialize();
    reset();
    const cached=app.getActiveAccount();
    return cached?openShelf(cached):loginHint;
  }
  async function openShelf(user){
    await connect(user);
    return warning||(remote.size?'':'已連接 OneDrive。這個帳號的書櫃目前是空的，可匯入書籍。');
  }
  $('cloud-login').onclick=el('login').onclick=()=>run(()=>connecting(async()=>{
    message('請在彈出視窗選擇 Microsoft 個人帳號並完成授權。');
    const result=await app.loginPopup({scopes,prompt:'select_account'});
    app.setActiveAccount(result.account);
    return openShelf(result.account);
  }),true).catch(()=>{});
  el('out').onclick=()=>action(async()=>{
    if(opened||currentBook)throw failure('請先返回書櫃。');
    await progressQueue;
    await app.clearCache({account});app.setActiveAccount(null);
    reset();el('menu').close();
    // Clear rendered pages, drafts and detached event handlers from this tab.
    window.location.reload();
  });
  el('refresh').onclick=()=>action(async()=>{await list();return warning||'書櫃已更新。';});
  el('migrate').onclick=$('migration-note').onclick=()=>action(async()=>{
    try{const result=await migrate();$('status').textContent=result;return result;}
    finally{present();}
  });
  el('restore').onclick=()=>el('file').click();
  el('file').onchange=()=>{
    const file=el('file').files[0];el('file').value='';
    if(file)action(async()=>{try{return await migrate(file);}finally{present();}});
  };
  // Refresh only the open document. Leave any editor in progress untouched.
  let watchTimer,checking=false;
  function watchBook(){
    if(!opened||opened.book!==currentBook)return;
    opened.watchSince=Date.now();
    clearTimeout(watchTimer);
    watchTimer=setTimeout(checkOpened,5000);
  }
  function readable(s){
    return s&&opened===s&&s.book===currentBook&&s.owner===owner()&&
      !saving&&!busy&&!document.querySelector('dialog[open]')&&document.visibilityState!=='hidden';
  }
  function readingAnchor(next){
    if(showingFront)return -1;
    const pos=readerCuts[readerIndex]||0;
    if(!pos)return 0;
    const text=displayText(next).replace(/\r\n?/g,'\n');
    const sample=readerText.slice(pos,pos+40);
    if(sample&&text.indexOf(sample)>=0&&text.indexOf(sample)===text.lastIndexOf(sample))return text.indexOf(sample);
    // Whitespace-only edits can move the page boundary into an altered paragraph.
    const count=readerText.slice(0,pos).replace(/\s/g,'').length;
    let i=0,n=0;
    while(i<text.length&&n<count)if(!/\s/.test(text[i++]))n++;
    return Math.min(i,Math.max(0,text.length-1));
  }
  async function checkOpened(){
    if(checking)return;
    clearTimeout(watchTimer);
    const state=opened,tag=state?.tag;
    checking=true;
    try{
      if(!readable(state))return;
      const entry=remote.get(state.book.id);
      if(!entry)return;
      // A sync client can replace a file with a new item at the same path.
      let info;
      try{info=await api(item(state.file)+'?$select=id,eTag')}
      catch(err){
        if(!err.message.includes('(404)'))throw err;
        let url=item(root)+'/children?$select=id,name,eTag';
        while(url&&!info){
          const page=await api(url);
          info=page.value.find(f=>f.name===entry.f.name);
          url=page['@odata.nextLink'];
        }
        if(!info)throw err;
      }
      if(!readable(state)||state.tag!==tag||!info.eTag||info.id===state.file&&tag===info.eTag)return;
      const fresh=await fetchBook(state.book.id,{f:{id:info.id}},false);
      if(!readable(state)||state.tag!==tag||fresh.tag!==info.eTag||fresh.book.deletedAt)return;
      await state.ready;
      if(!readable(state)||state.tag!==tag)return;
      await keepVersion(fresh,state.book);
      if(!readable(state)||state.tag!==tag)return;
      const pos=readingAnchor(fresh.book);
      const previous=state.book,oldPos=showingFront?-1:readerCuts[readerIndex];
      state.book=fresh.book;
      try{displayBook(fresh.book,pos)}
      catch(e){state.book=previous;displayBook(previous,oldPos);throw e}
      state.tag=fresh.tag;state.file=fresh.file;state.historyWarning=fresh.historyWarning;
      Object.assign(entry.f,{id:state.file,eTag:state.tag});
      Object.assign(entry,describe(fresh.book));
      state.watchSince=0;
      remember();
      el('sync').textContent='已載入 OneDrive 最新版本。';el('sync').hidden=false;
      showHistoryWarning(state);
      setTimeout(()=>{if(opened===state&&el('sync').textContent==='已載入 OneDrive 最新版本。')el('sync').hidden=true},3500);
    }catch(e){
      if(readable(state)&&state.watchSince){
        el('sync').textContent='暫時無法核對新版，已保留原頁，稍後重試。';el('sync').hidden=false;
      }
    }finally{
      checking=false;
      if(opened?.watchSince){
        const age=Date.now()-opened.watchSince;
        watchTimer=setTimeout(checkOpened,age<120000?6000:age<900000?15000:60000);
      }
    }
  }
  function refresh(){
    if(opened){checkOpened();return}
    if(!shelfReady||busy||saving||opened||currentBook||changingShelf||document.querySelector('dialog[open]')||Date.now()-lastList<5000)return;
    action(list);
  }
  window.addEventListener('focus',refresh);
  window.addEventListener('online',refresh);
  let progressQueue=Promise.resolve();
  function flush(){
    clearTimeout(timer);
    const state=opened;
    if(!state?.dirty)return;
    state.dirty=false;
    const {tag,pos}=state;
    progressQueue=progressQueue.then(async()=>{
      if(state.owner!==owner())return;
      const name='place-'+state.book.id+'.json';
      const marker=await upload(state.marker?item(state.marker.id)+'/content':pathFor(name)+'?@microsoft.graph.conflictBehavior=fail',
        {tag,pos},state.marker?{'If-Match':state.marker.eTag}:{});
      state.marker=marker;
      if(marker.eTag)recentMarker={file:marker.id,owner:state.owner,tag:marker.eTag,data:{tag,pos}};
      if(remote.has(state.book.id))remote.get(state.book.id).marker=marker;
      if(opened===state){el('sync').hidden=true;showHistoryWarning(state)}
    }).catch(()=>{
      state.dirty=true;
      const note='閱讀進度未儲存，請檢查網路或重新整理。';
      if(opened===state){el('sync').textContent=note;el('sync').hidden=false;}
      message(note,true);
    });
    const entry=remote.get(state.book.id);
    if(entry)entry.writingPlace=progressQueue;
  }
  document.addEventListener('visibilitychange',()=>{if(document.hidden)flush();else refresh();});
  window.addEventListener('pagehide',flush);
  action(()=>connecting(init)).then(()=>{
    if(!shelfReady&&$('cloud-login').hidden)$('cloud-retry').hidden=false;
    try{
      if(!shelfReady||performance.getEntriesByType?.('navigation')?.[0]?.type!=='reload')return;
      const [accountId,id]=JSON.parse(sessionStorage.getItem('hill-open')||'[]');
      if(owner()===accountId&&remote.has(id)&&!remote.get(id).deletedAt&&!currentBook)openRemote(id);
    }catch{}
  });
  return {
    open:openRemote,importBooks,purge,watchBook,versions,uploadProof,
    historyReady:()=>opened?.ready,
    hasCheckpoint:b=>opened?.book===b&&remote.get(b.id)?.checkedTag===opened.tag,
    sourceName:b=>opened?.book===b?remote.get(b.id)?.f?.name:undefined,
    update:(b,fields)=>change([{id:b.id,fields}],categories),
    reorganize:(entries,next)=>change(entries.map(b=>({id:b.id,fields:{category:b.category}})),next),
    owns:b=>!!opened&&opened.book===b,ratio:()=>opened.pos,
    position(pos){
      if(pos===opened.pos&&!opened.dirty&&opened.marker)return;
      opened.pos=pos;opened.dirty=true;
      clearTimeout(timer);timer=setTimeout(flush,900);
    },
    leave(){try{sessionStorage.removeItem("hill-open")}catch{}clearTimeout(watchTimer);flush();opened=null;el('sync').hidden=true;present();},
    async commit(book){
      if(!opened||busy||saving)throw failure('請稍後再試。');
      const state=opened;
      saving=true;
      try{
        flush();await Promise.all([progressQueue,state.ready]);
        await saveFile(state,book);
        let note='已儲存至 OneDrive。';
        try{await writeCatalog();}catch{note='書檔已儲存。書櫃索引待更新，請重新整理。';warning=note;}
        state.dirty=true;flush();present();message(note);showHistoryWarning(state);
      }catch(e){throw failure(explain(e));}
      finally{saving=false;}
    }
  };
})();
