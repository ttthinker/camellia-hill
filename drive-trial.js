'use strict';
driveTrial=(()=>{
  const el=name=>$('od-'+name);
  const graph='https://graph.microsoft.com/v1.0/me/drive/';
  const scopes=['https://graph.microsoft.com/Files.ReadWrite.AppFolder'];
  const key='hill-onedrive-client';
  const siteClient='';
  const uuid=/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
  const demo='7b219c64-bad4-48ac-95fd-e54877dd429a';
  let app,account,root,opened,busy=false,timer,queue=Promise.resolve(),pending=0;
  const message=t=>{el('msg').textContent=t;};
  const failure=text=>Object.assign(new Error(text),{safe:true});
  const explain=e=>e?.safe?e.message:({
    user_cancelled:'已取消登入。',popup_window_error:'請允許 Microsoft 登入彈出視窗。',
    interaction_required:'授權已失效，請重新登入。',login_required:'請重新登入。',
    invalid_client:'請核對應用程式 ID 和 SPA 重新導向網址。'
  }[e?.errorCode]||'連線失敗。請檢查網路、應用程式 ID、SPA 網址與 Microsoft 權限後重試。');
  async function action(fn){
    if(busy||pending)return;
    busy=true;
    try{await fn();}catch(e){message(explain(e));}
    finally{busy=false;}
  }
  async function api(path,options={}){
    const url=new URL(path,graph);
    if(url.origin!=='https://graph.microsoft.com'||!url.pathname.startsWith('/v1.0/'))throw failure('無效的檔案位址。');
    let auth;
    try{auth=await app.acquireTokenSilent({account,scopes});}
    catch{throw failure('無法取得授權，請檢查網路或重新登入。');}
    const res=await fetch(url.href,{...options,redirect:'error',cache:'no-store',credentials:'omit',
      headers:{Authorization:'Bearer '+auth.accessToken,...options.headers}});
    if(!res.ok)throw failure(({
      401:'授權已失效，請重新登入。',403:'請核對 OneDrive 帳戶與 Files.ReadWrite.AppFolder 權限。',
      404:'找不到雲端檔案或資料夾，請重新整理。',409:'檔案已存在，請重新整理。',
      412:'另一台裝置已修改這本書。未覆寫雲端版本，請先匯出編輯稿。',
      429:'請稍候再試。',507:'OneDrive 空間不足。'
    }[res.status]||'OneDrive 暫時無法使用。')+' ('+res.status+')');
    return res.json();
  }
  const item=id=>'items/'+encodeURIComponent(id);
  async function read(id){
    const info=await api(item(id)+'?$select=id,eTag,size,@microsoft.graph.downloadUrl');
    const url=new URL(info['@microsoft.graph.downloadUrl']);
    if(url.protocol!=='https:'||info.size>100000000)throw failure('此檔案不適合在線上開啟。');
    const res=await fetch(url.href,{credentials:'omit',referrerPolicy:'no-referrer',cache:'no-store'});
    if(!res.ok)throw failure('下載失敗，請重新整理。');
    return {data:await res.json(),tag:info.eTag};
  }
  const upload=(path,data,headers={})=>api(path,{method:'PUT',headers:{'Content-Type':'text/plain',...headers},body:JSON.stringify(data)});
  const pathFor=name=>item(root)+':/'+encodeURIComponent(name)+':/content';
  const nameFor=b=>'hill-'+b.id+'-'+(titleOf(b).replace(/[\\/:*?"<>|#%\x00-\x1f]/g,'_').slice(0,75).replace(/[\uD800-\uDBFF]$/,'')||'書')+'.json';
  function archive(book,pos=0){
    const a=bookArchive(book);
    a.progress={[book.id]:pos};
    readArchive(a);
    return a;
  }
  async function add(book){
    const data=archive(book);
    const result=await upload(pathFor(nameFor(book))+'?@microsoft.graph.conflictBehavior=fail',data);
    const check=await read(result.id);
    if(JSON.stringify(check.data)!==JSON.stringify(data))throw failure('雲端內容核對失敗，請勿刪除原檔。');
    return result;
  }
  async function list(first=false){
    let url=item(root)+'/children?$select=id,name,file',files=[];
    while(url){
      const page=await api(url);
      files.push(...page.value);
      url=page['@odata.nextLink'];
    }
    let tested=false;
    if(first&&!files.some(f=>f.name.startsWith('hill-'+demo+'-'))){
      message('正在寫入試讀書並重新下載核對…');
      files.push(await add({id:demo,title:'山茶試讀',category:'散文',author:'海榴書房',
        content:'夜雪落在山茶上。枝葉深處，還留著一點紅。',layout:layoutOf()}));
      tested=true;
    }
    el('list').replaceChildren();
    for(const f of files){
      const match=/^hill-(.{36})-(.+)\.json$/i.exec(f.name);
      if(!match||!uuid.test(match[1]))continue;
      const id=match[1],button=document.createElement('button');
      button.className='outline';button.textContent=match[2];
      button.onclick=()=>action(async()=>{
        message('正在讀取《'+match[2]+'》…');
        const {data,tag}=await read(f.id);
        const parsed=readArchive(data),book=parsed.records[0];
        if(parsed.records.length!==1||book.id!==id||book.deletedAt||!tag)throw failure('書檔格式錯誤，無法開啟。');
        const marker=files.find(x=>x.name==='place-'+id+'.json');
        let pos=parsed.positions[id]||0;
        if(marker){
          const saved=(await read(marker.id)).data;
          if(saved.tag===tag&&Number.isFinite(saved.pos)&&saved.pos>=0&&saved.pos<=1)pos=saved.pos;
        }
        if(currentBook)throw failure('請先返回書櫃再開啟雲端書。');
        opened={book,tag,pos,file:f.id,marker,files,button};
        el('sync').hidden=false;el('sync').textContent='OneDrive · '+account.username;
        openBook(book);message(account.username+' · 已連線');
      });
      el('list').append(button);
    }
    message(account.username+(tested?' · 試讀書已寫入並讀回，內容一致。':' · 已載入雲端書櫃。'));
  }
  async function connect(user){
    account=user;
    el('change').hidden=true;
    el('out').hidden=false;
    el('login').hidden=true;
    el('tools').hidden=true;
    message('正在連接 OneDrive…');
    try{
      root=(await api('special/approot')).id;
      if(!root)throw failure('找不到書房資料夾。');
      await list(true);
      el('tools').hidden=false;
    }catch(e){el('login').hidden=false;throw e;}
  }
  async function init(id){
    if(!uuid.test(id)){
      el('config').hidden=false;message('只填公開 ID，請勿填寫密碼或用戶端密碼。');return;
    }
    app=new msal.PublicClientApplication({auth:{clientId:id,authority:'https://login.microsoftonline.com/consumers',
      redirectUri:window.location.origin+window.location.pathname.replace(/[^/]*$/,'')+'onedrive.html'},
      cache:{cacheLocation:'localStorage'}});
    await app.initialize();
    el('config').hidden=true;
    el('change').hidden=!!siteClient;
    el('login').hidden=false;
    message('登入後會在你的專屬資料夾測試存取。');
    const cached=app.getActiveAccount();
    if(cached)await connect(cached);
  }
  el('change').onclick=()=>{
    if(busy||account)return;
    el('change').hidden=el('login').hidden=true;
    el('config').hidden=false;
    el('id').value=setting(key,'');
    message('只填 Microsoft 應用程式的公開 ID。');
  };
  el('form').onsubmit=e=>{
    e.preventDefault();
    const id=el('id').value.trim();
    if(!uuid.test(id))return message('ID 格式應為 8-4-4-4-12 位十六進位字元。');
    save(key,id);
    action(()=>init(id));
  };
  el('login').onclick=()=>action(async()=>{
    const result=await app.loginPopup({scopes,prompt:'select_account'});
    app.setActiveAccount(result.account);
    await connect(result.account);
  });
  el('out').onclick=()=>action(async()=>{
    await app.clearCache({account});
    app.setActiveAccount(null);
    account=root=null;
    el('list').replaceChildren();
    el('tools').hidden=el('out').hidden=true;
    el('login').hidden=false;
    el('config').hidden=!!siteClient;
    message('已清除此書房的登入快取。');
  });
  el('refresh').onclick=()=>action(()=>list());
  el('add').onclick=()=>{if(!busy&&!pending)el('file').click();};
  el('file').onchange=()=>action(async()=>{
    const file=el('file').files[0];el('file').value='';
    if(!file)return;
    message('正在匯入並核對雲端書檔…');
    if(!/\.(epub|txt|md)$/i.test(file.name))throw failure('請選擇 EPUB、TXT 或 Markdown。');
    const record=/\.epub$/i.test(file.name)?await importEpub(file,'auto'):{content:(await decode(file)).trimEnd()};
    if(!record.content.trim()||record.content.includes('\u0000'))throw failure('書檔沒有可讀文字。');
    await add({id:crypto.randomUUID(),category:'其他',title:record.title||file.name.replace(/\.[^.]+$/,''),
      author:record.author||'',content:record.content,front:!!record.front,layout:importStyle(record,'auto')});
    await list();message('已存入 OneDrive，讀回核對成功。');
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
      if(!state.marker){state.marker=marker;state.files.push(marker);}
      if(opened===state)el('sync').textContent='OneDrive · 進度已同步';
      message(account.username+' · 進度已同步');
    }).catch(()=>{
      state.dirty=true;
      message('進度未同步，請檢查網路或重新登入。');
      if(opened===state)el('sync').textContent='進度未同步，請檢查網路。';
    }).finally(()=>{pending--;});
  }
  document.addEventListener('visibilitychange',()=>{if(document.hidden)flush();});
  window.addEventListener('pagehide',flush);
  action(()=>init(siteClient||setting(key,'')));
  return {
    owns:b=>!!opened&&opened.book===b,ratio:()=>opened.pos,
    position(pos){
      if(pos===opened.pos&&!opened.dirty)return;
      opened.pos=pos;opened.dirty=true;
      clearTimeout(timer);timer=setTimeout(flush,1200);
    },
    leave(){flush();opened=null;el('sync').hidden=true;},
    async commit(book){
      const state=opened;
      try{
        const file=await api(item(state.file)+'?$select=eTag');
        if(file.eTag!==state.tag)throw failure('另一台裝置已修改書檔，請先匯出編輯稿。');
        const saved=await upload(item(state.file)+'/content',archive(book,state.pos),{'If-Match':state.tag});
        if(!saved.eTag)throw failure('無法確認雲端版本，請先匯出編輯稿。');
        state.tag=saved.eTag;
        state.button.textContent=titleOf(book);
        el('sync').textContent='OneDrive · 書檔已儲存';
      }catch(e){throw new Error(explain(e));}
    }
  };
})();
