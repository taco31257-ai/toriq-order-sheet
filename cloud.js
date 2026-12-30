/* 鳥久 × 隼｜雲端同步模組（v3）
 * - 廠商、品項、酒款：兩店共用一份目錄（Google 試算表），每筆標記各店是否使用
 * - 食材叫貨紀錄、酒類叫貨紀錄：各店分開
 * 原本的功能程式只做了少量修改：資料寫入手機後自動上傳，進入店別時自動下載。
 */
(function () {
  const CLOUD_URL = 'https://script.google.com/macros/s/AKfycbwvcq-_dXucjans6i0FyDOvRaKd1kyEkDIHHdlql4lg0uEFQio3LqsJNlduKM8sJ3eM/exec'; // Apps Script 網頁應用程式網址
  const API_VERSION = 3;
  const STORES = ['隼', '鳥久'];

  const LS = window.localStorage;
  const rawSet = Storage.prototype.setItem;
  const rawGet = Storage.prototype.getItem;
  const KEYS = { food: 'ordersV2:', wine: 'wineOrdersV3:', wines: 'wineLabelV1' };
  let wineFullReplaceRunning = false;
  let wineWriteAuthorized = false; // 酒款寫入只允許明確的管理者操作；所有裝置預設唯讀拉取
  let applying = false, needKeyAsked = false, lastOk = null, lastErr = '';
  const chains = {}, timers = {}, fetchedMonths = {};

  /* ---------- 小工具 ---------- */
  const get = k => { try { return JSON.parse(rawGet.call(LS, k)); } catch (e) { return null; } };
  const put = (k, v) => {
    try {
      applying = true;
      rawSet.call(LS, k, JSON.stringify(v));
    } catch (e) {
      // Never silently claim success when Safari refuses a catalog write.
      if(/^ordersV2:/.test(String(k))) {
        const detail=e?.name==='QuotaExceededError'?'Safari 網站儲存空間不足（QuotaExceededError）':(e?.name||'StorageError')+'：'+(e?.message||'未知錯誤');
        throw new Error('本機叫貨主檔無法儲存：'+detail);
      }
      console.warn('本機儲存未成功',String(k),e?.name||e);
    } finally { applying = false; }
  };
  const getRaw = k => rawGet.call(LS, k);
  const putRaw = (k, v) => { try { applying = true; rawSet.call(LS, k, v); } catch (e) { } finally { applying = false; } };
  const key = () => getRaw('cloud:key') || '';
  const uuid = () => (window.crypto && crypto.randomUUID) ? crypto.randomUUID() : 'w' + Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
  const norm = s => String(s || '').toLowerCase().replace(/[\s　_\-－（）()]/g, '');
  const monthsAgo = n => { const d = new Date(); d.setUTCDate(1); d.setUTCMonth(d.getUTCMonth() - n); return d.toISOString().slice(0, 7); };
  const hash = s => { let h = 5381; for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0; return String(h >>> 0); };
  const masterHash = o => hash(JSON.stringify({ v: o.vendors || [], i: o.items || [] }));
  const wineHash = rows => hash(JSON.stringify(rows || []));
  const readFood = s => get(KEYS.food + s) || { vendors: [], items: [], history: [] };
  const readList = (kind, s) => kind === 'food' ? (readFood(s).history || []) : (get(KEYS.wine + s) || []);
  const syncedSet = (kind, s) => new Set(get('cloud:synced:' + kind + ':' + s) || []);
  const saveSynced = (kind, s, set) => put('cloud:synced:' + kind + ':' + s, [...set]);
  const isCurrent = s => typeof current !== 'undefined' && current === s;
  function serial(name, fn) { chains[name] = (chains[name] || Promise.resolve()).then(fn, fn); return chains[name]; }

  function writeList(kind, s, list) {
    if (kind === 'food') { const o = readFood(s); o.history = list; put(KEYS.food + s, o); syncMemory(s); }
    else put(KEYS.wine + s, list);
  }
  // 寫入手機後立刻更新畫面用的資料，避免之後以舊資料覆蓋
  function syncMemory(s) {
    if (!isCurrent(s)) return;
    od = getOrder();
    if (typeof vendor !== 'undefined' && !od.vendors.some(v => v.id === vendor)) vendor = od.vendors[0] ? od.vendors[0].id : '';
  }
  // 酒款資料：手機上是 {隼:[...], 鳥久:[...]}，以畫面上的 db 為準
  function wineDb() { if (typeof db !== 'undefined' && db) return db; return get(KEYS.wines) || {}; }
  function saveWineDb() { put(KEYS.wines, wineDb()); }
  function ensureWineIds(s) {
    const rows = wineDb()[s] || []; let changed = false;
    rows.forEach(r => { if (r && !r.id) { r.id = uuid(); changed = true; } });
    if (changed) saveWineDb();
    return rows;
  }


  /* 只封存系統自動產生的舊備份，絕不動叫貨紀錄及正式主檔。 */
  const AUTO_BACKUP_PREFIXES=['food:local-before-cloud:','food:snapshot-before-repair:','wine:local-before-cloud:'];
  function backupStore(){
    return new Promise((resolve,reject)=>{
      if(!window.indexedDB)return reject(Error('IndexedDB 不可用'));
      const request=indexedDB.open('toriq-auto-backups-v1',1);
      request.onupgradeneeded=()=>{if(!request.result.objectStoreNames.contains('items'))request.result.createObjectStore('items')};
      request.onsuccess=()=>resolve(request.result);
      request.onerror=()=>reject(request.error||Error('資料庫開啟失敗'));
    });
  }
  function archiveWrite(db,k,value){
    return new Promise((resolve,reject)=>{
      const tx=db.transaction('items','readwrite');
      tx.objectStore('items').put(value,k);
      tx.oncomplete=()=>resolve();
      tx.onerror=()=>reject(tx.error||Error('封存寫入失敗'));
      tx.onabort=()=>reject(tx.error||Error('封存中斷'));
    });
  }
  function archiveRead(db,k){
    return new Promise((resolve,reject)=>{
      const req=db.transaction('items','readonly').objectStore('items').get(k);
      req.onsuccess=()=>resolve(req.result);
      req.onerror=()=>reject(req.error||Error('封存讀回失敗'));
    });
  }
  async function archiveOldAutomaticBackups(){
    const keys=[];
    for(let i=0;i<LS.length;i++){
      const k=LS.key(i);
      if(k&&AUTO_BACKUP_PREFIXES.some(p=>k.startsWith(p)))keys.push(k);
    }
    if(!keys.length)return {count:0,bytes:0};
    const db=await backupStore();
    let count=0,bytes=0;
    try{
      for(const k of keys){
        const value=getRaw(k);
        if(value===null)continue;
        await archiveWrite(db,k,value);
        if(await archiveRead(db,k)!==value)throw Error('封存資料驗證不符：'+k);
        LS.removeItem(k);
        count++;bytes+=value.length*2;
      }
    }finally{db.close()}
    return {count,bytes};
  }
  window.cloudRepairSafariStorage=async function(){
    try{
      const outcome=await archiveOldAutomaticBackups();
      return {state:'ok',message:outcome.count
        ?'已封存 '+outcome.count+' 份舊自動備份到 IndexedDB，釋出約 '+(outcome.bytes/1048576).toFixed(2)+' MB。沒有刪除正式品項或叫貨紀錄。請重新檢查雲端品項。'
        :'沒有找到可安全封存的舊自動備份；沒有更動正式資料。'};
    }catch(e){
      return {state:'error',message:'自動備份封存失敗：'+e.message+'。沒有清除正式資料。'};
    }
  };
  /* ---------- 連線 ---------- */
  async function api(params, post) {
    if (!CLOUD_URL) throw new Error('off');
    if (!key()) throw new Error('nokey');
    const body = Object.assign({ key: key() }, params);
    // Safari may occasionally fail a redirected Apps Script read with "Load failed".
    // Retry only read-only requests. Never automatically retry POST: an order might be duplicated.
    let res;
    if(post){
      try{res=await fetch(CLOUD_URL,{method:'POST',body:JSON.stringify(body)})}
      catch(e){throw new Error('雲端寫入連線中斷（'+(e?.message||e)+'）。請先查看紀錄確認是否已寫入，勿直接重複送出。')}
    }else{
      let issue=null;
      for(let attempt=0;attempt<3;attempt++){
        try{
          const query=new URLSearchParams({...body,_nocache:String(Date.now())+'-'+attempt});
          res=await fetch(CLOUD_URL+'?'+query.toString(),{cache:'no-store',redirect:'follow'});
          if(!res.ok)throw new Error('HTTP '+res.status);
          break;
        }catch(e){
          issue=e;
          if(attempt<2)await new Promise(resolve=>setTimeout(resolve,450*(attempt+1)));
        }
      }
      if(!res)throw new Error('雲端讀取連線失敗，已重試3次（'+(issue?.message||issue)+'）。請確認 Safari 可存取 script.google.com，或切換 Wi-Fi／行動網路後重試。');
    }
    let j;
    try{j=await res.json()}catch(e){throw new Error('雲端回傳資料無法解析：'+(e?.message||e))}

    if (!j.ok && j.error === 'auth') { try { LS.removeItem('cloud:key'); } catch (e) { } throw new Error('auth'); }
    if (!j.ok) throw new Error(j.error || '同步失敗');
    if (j.v !== API_VERSION) throw new Error('old');
    if (j.sid) checkSheet(j.sid);
    return j;
  }
  // 換了一份試算表時，清掉「已同步」標記，避免把手機紀錄誤判為已刪除
  function checkSheet(sid) {
    if (getRaw('cloud:sid') === sid) return;
    Object.keys(LS).filter(k => /^cloud:(synced|master|wine):/.test(k)).forEach(k => LS.removeItem(k));
    putRaw('cloud:sid', sid);
  }

  /* ---------- 上傳 ---------- */
  function pushOrders(kind, s) {
    return serial(kind + ':' + s, async () => {
      if (!CLOUD_URL || !key() || !s) return;
      setBadge('sync');
      try {
        const list = readList(kind, s), S = syncedSet(kind, s), ids = new Set(list.map(h => String(h.id)));
        for (const h of list) {
          if (S.has(String(h.id))) continue;
          await api({ action: 'saveOrder', store: s, kind, order: h }, true);
          S.add(String(h.id)); saveSynced(kind, s, S);
        }
        for (const id of [...S]) {
          if (ids.has(id)) continue;
          await api({ action: 'deleteOrder', store: s, kind, id }, true);
          S.delete(id); saveSynced(kind, s, S);
        }
        // 訂單紀錄同步絕不可順帶上傳本機品項主檔，否則舊手機會覆蓋新版酒樓共用目錄。
        lastOk = new Date(); lastErr = '';
      } catch (e) { lastErr = e.message; }
      setBadge();
    });
  }
  // 只上傳這支手機已經和雲端對過的店；第一次對照在 pullMaster 進行
  async function pushMasterNow(s, first) {
    // 只允許管理者明確按下手動匯入；一般叫貨及紀錄同步只同步訂單。
    if(!first) return;
    const o = readFood(s), h = masterHash(o), last = getRaw('cloud:master:' + s);
    if (h === last || (!last && !first)) return;
    // 先確認遠端已升級為可以保存「6包／半斤」以及兩店商品備註的版本。
    // 舊版伺服器會把文字庫存轉成空白；不能先上傳再驗證。
    const requiresV2 = (o.items||[]).some(i =>
      String(i.note??'').trim() ||
      [i.week,i.holiday].some(v=>String(v??'').trim() && !/^[-+]?\d+(?:\.\d+)?$/.test(String(v).trim()))
    );
    const cap = await api({ action: 'master', store: s });
    if(cap.stockTextSchema!==2||cap.frequencySchema!==1) throw new Error('雲端尚未支援安全庫存及叫貨頻率（需 Apps Script v3.4），已停止上傳以保護舊資料');
    if(!(o.items||[]).length)throw new Error('本機沒有品項，禁止上傳空主檔');
    const r = await api({ action: 'saveMaster', store: s, vendors: o.vendors || [], items: o.items || [] }, true);
    // 避免舊版 GAS 將「6包／半斤」誤轉成空值，或漏存兩店商品備註
    const localById = new Map((o.items || []).map(it => [String(it.id), it]));
    const returned = new Map((r.items || []).map(it => [String(it.id), it]));
    const localVendorName = id => ((o.vendors||[]).find(v=>String(v.id)===String(id))||{}).name||'';
    const remoteVendorName = id => ((r.vendors||[]).find(v=>String(v.id)===String(id))||{}).name||'';
    const remoteByName = new Map((r.items||[]).map(it=>[norm(remoteVendorName(it.vendor))+'|'+norm(it.name),it]));
    const invalid = [...localById.entries()].filter(([id, it]) => {
      const remote = returned.get(id) || remoteByName.get(norm(localVendorName(it.vendor))+'|'+norm(it.name));
      if (!remote) return true;
      for (const field of ['week', 'holiday', 'note']) {
        if (String(it[field] ?? '').trim() !== String(remote[field] ?? '').trim()) return true;
      }
      return false;
    });
    if (invalid.length) throw new Error('雲端試算表程式未保留 '+invalid.length+' 筆安全庫存／備註，請更新 Apps Script v3.2 並重新部署。已保留本機資料');
    if (r.others) { put('cloud:others:' + s, r.others); put('cloud:vendors', r.vendors); }
    putRaw('cloud:master:' + s, h);
  }
  async function pushWinesNow(s, first) {
    if(!wineWriteAuthorized)return;
    const last = getRaw('cloud:wine:' + s);
    if (!last && !first) return;
    const rows = ensureWineIds(s), h = wineHash(rows);
    if (h === last) return;
    await api({ action: 'saveWines', store: s, rows }, true);
    putRaw('cloud:wine:' + s, h);
  }
  function pushWines(s) {
    if(!wineWriteAuthorized||wineFullReplaceRunning)return Promise.resolve();
    return serial('wines:' + s, async () => {
      if (!CLOUD_URL || !key() || !s) return;
      setBadge('sync');
      try { await pushWinesNow(s); lastOk = new Date(); lastErr = ''; } catch (e) { lastErr = e.message; }
      setBadge();
    });
  }
  function pushSoon(name, fn) { clearTimeout(timers[name]); timers[name] = setTimeout(fn, 700); }

  /* ---------- 下載：紀錄合併 ---------- */
  function merge(kind, s, cloudOrders, from, to) {
    const L = readList(kind, s), S = syncedSet(kind, s);
    const C = new Map(cloudOrders.map(h => [String(h.id), h]));
    const inRange = h => { const m = String(h.date || '').slice(0, 7); return m >= from && m <= to; };
    const kept = L.filter(h => !inRange(h) || (!C.has(String(h.id)) && !S.has(String(h.id))));
    const next = kept.concat([...C.values()]).sort((a, b) => String(a.date).localeCompare(String(b.date)));
    C.forEach((_, id) => S.add(id));
    L.forEach(h => { if (inRange(h) && S.has(String(h.id)) && !C.has(String(h.id))) S.delete(String(h.id)); });
    saveSynced(kind, s, S);
    writeList(kind, s, next);
  }

  /* ---------- 下載：共用品項 ---------- */
  async function pullMaster(s) {
    const m=await api({action:'master',store:s});
    if(!Array.isArray(m.items)||!Array.isArray(m.vendors))throw Error('雲端叫貨品項格式有誤');
    // 新版以雲端品項主檔為準；絕不把其他電腦舊清單合併回雲端。
    const old=readFood(s);
    if(m.items.length>0 && m.items.length<(old.items||[]).length){
      const warning=s+' 雲端僅 '+m.items.length+' 筆，本機 '+old.items.length+' 筆；為避免用較舊清單覆蓋新資料，已停止自動更新。請先確認雲端是否完成最新版主檔匯入。';
      lastErr=warning;setBadge();throw Error(warning);
    }
    if(m.items.length===0 && (old.items||[]).length>0){
      lastErr=s+' 雲端返回0筆叫貨商品；本機原有'+old.items.length+'筆，已阻止空資料覆蓋。請檢查雲端品項是否已完成匯入。';
      setBadge();
      throw Error(lastErr);
    }
    if(masterHash(old)!==masterHash({...old,vendors:m.vendors,items:m.items})){
      try{put('food:local-before-cloud:'+s,{saved:new Date().toISOString(),data:old})}catch(e){}
    }
    const next={...old,vendors:m.vendors.map(x=>({...x})),items:m.items.map(x=>({...x})),history:Array.isArray(old.history)?old.history:[]};
    put(KEYS.food+s,next);
    put('cloud:others:'+s,Array.isArray(m.others)?m.others:[]);
    put('cloud:vendors',m.vendors);
    putRaw('cloud:master:'+s,masterHash(next));
    syncMemory(s);
  }

  // 以「同一份」已驗證雲端快照更新本機，不重新 GET 造成版本競爭。
  // 僅替換店別主檔、廠商；不動歷史叫貨紀錄及酒款資料。
  async function installVerifiedFoodSnapshot(shop,remote){
    if(!Array.isArray(remote.items)||!Array.isArray(remote.vendors)||!remote.items.length)
      throw Error('雲端資料不完整，停止更新');
    const before=readFood(shop);
    // Avoid duplicating full catalogs in Safari localStorage before replacing them.
    const next={...before,
      items:remote.items.map(x=>({...x})),
      vendors:remote.vendors.map(x=>({...x})),
      history:Array.isArray(before.history)?before.history:[]};
    try {
      put(KEYS.food+shop,next);
    } catch(e) {
      if(String(e.message).includes('QuotaExceededError')){
        const out=await archiveOldAutomaticBackups();
        if(!out.count)throw Error('Safari 空間仍不足，無可封存的自動備份。請保持舊資料，待正式主檔改用 IndexedDB。');
        try{put(KEYS.food+shop,next)}
        catch(second){throw Error('封存 '+out.count+' 份自動備份後仍無法儲存主檔：'+second.message)}
      }else throw Error('寫入失敗，沒有清除原始資料：'+e.message);
    }
    const saved=readFood(shop);
    const byId=new Map((saved.items||[]).map(x=>[String(x.id),x]));
    const fields=['name','vendor','unit','price','week','holiday','cat','frequency','note'];
    const wrong=(remote.items||[]).filter(x=>{
      const y=byId.get(String(x.id));
      return !y||fields.some(k=>String(y[k]??'')!==String(x[k]??''));
    });
    if(saved.items.length!==remote.items.length||wrong.length){
      try{put(KEYS.food+shop,before)}catch(restoreError){
        throw Error('本機驗證失敗，且還原失敗：'+restoreError.message+'。請保留現場資料，不要清除網站資料。');
      }
      throw Error('寫入 Safari 本機後驗證失敗：應 '+remote.items.length+' 筆，實際 '+saved.items.length+' 筆，內容不同 '+wrong.length+' 筆；原資料已還原');
    }
    put('cloud:others:'+shop,Array.isArray(remote.others)?remote.others:[]);
    put('cloud:vendors',remote.vendors);
    putRaw('cloud:master:'+shop,masterHash(saved));
    syncMemory(shop);
    return saved;
  }
  /* 管理員診斷：比對目前店別本機與雲端品項，預設僅讀取，不更動資料。 */
  window.cloudFoodCompare = async function(shop) {
    if(!STORES.includes(shop))return {state:'error',message:'請先選擇鳥久或隼'};
    if(!key())return {state:'error',message:'尚未登入雲端同步'};
    try{
      const remote=await api({action:'master',store:shop});
      if(!Array.isArray(remote.items)||!Array.isArray(remote.vendors))
        throw Error('雲端品項回傳格式不正確');
      const local=readFood(shop);
      const localItems=Array.isArray(local.items)?local.items:[];
      const localById=new Map(localItems.map(x=>[String(x.id),x]));
      const remoteById=new Map(remote.items.map(x=>[String(x.id),x]));
      const localOnly=localItems.filter(x=>!remoteById.has(String(x.id)));
      const cloudOnly=remote.items.filter(x=>!localById.has(String(x.id)));
      const differing=remote.items.filter(x=>{
        const l=localById.get(String(x.id));
        return l&&['name','unit','price','week','holiday','cat','frequency'].some(k=>String(l[k]??'')!==String(x[k]??''));
      });
      const desc=x=>x.slice(0,3).map(y=>y.name).join('、')+(x.length>3?' 等':'');
      const message=shop+'｜本機 '+localItems.length+' 筆；雲端 '+remote.items.length+' 筆。'+
        '\n本機獨有 '+localOnly.length+' 筆'+(localOnly.length?'（'+desc(localOnly)+'）':'')+
        '；雲端獨有 '+cloudOnly.length+' 筆'+(cloudOnly.length?'（'+desc(cloudOnly)+'）':'')+
        '；同代碼內容不同 '+differing.length+' 筆。'+
        '\n雲端頻率欄位：'+(remote.frequencySchema===1?'支援':'尚未確認支援')+
        '。此操作只比對，沒有覆蓋任何品項。';
      return {state:'ok',message,shop,localCount:localItems.length,cloudCount:remote.items.length,
        localOnly:localOnly.length,cloudOnly:cloudOnly.length,differing:differing.length,
        frequencySchema:remote.frequencySchema===1};
    }catch(e){return {state:'error',message:'雲端比對失敗：'+e.message}}
  };
  window.cloudFoodApplyCloud = async function(shop) {
    const check=await window.cloudFoodCompare(shop);
    if(check.state!=='ok')return check;
    if(!check.cloudCount)return {state:'error',message:'雲端沒有品項，不允許覆蓋本機資料'};
    if(!check.frequencySchema)return {state:'error',message:'雲端尚未支援叫貨頻率，為避免資料流失，請先部署 Apps Script v3.4'};
    try{
      await serial('food:'+shop,()=>pullMaster(shop));
      refreshView(shop);
      return {state:'ok',message:shop+'已重新讀取雲端 '+check.cloudCount+' 筆，歷史叫貨紀錄保留。'};
    }catch(e){return {state:'error',message:'雲端下載失敗：'+e.message}}
  };
  // 叫貨頁單獨核對雲端主檔，不受酒款／歷史紀錄同步錯誤影響。
  // 雲端筆數較少時禁止自動降版；只在無未儲存叫貨數量時更新。
  window.cloudFoodCheckOnOpen=async function(shop) {
    if(!STORES.includes(shop))return {state:'error',message:'未選擇有效店別'};
    masterChecked[shop]=null;
    if(!key())return {state:'error',message:'尚未登入雲端同步。請點「重新登入雲端」。'};
    try{
      const remote=await api({action:'master',store:shop});
      const items=remote.items;
      if(!Array.isArray(items)||!items.length||!Array.isArray(remote.vendors))
        throw Error('雲端未傳回有效的品項／廠商主檔');
      const local=readFood(shop),here=local.items||[];
      if(remote.frequencySchema!==1)return {state:'warning',message:'雲端尚未支援叫貨頻率。請管理員更新 Apps Script 至 v3.4。'};
      // 不再寫死品項筆數：雲端有效且與本機逐筆一致即可叫貨（品項增減不會擋住叫貨）
      const changed=masterHash(local)!==masterHash({...local,vendors:remote.vendors,items});
      if(changed&&shop===current&&typeof amounts!=='undefined'&&Object.values(amounts).some(n=>Number(n)>0))
        return {state:'warning',message:'雲端資料已更新，但目前有尚未儲存的叫貨數量，請先保存草稿或清空數量再同步。'};
      const now=changed?await serial('food:'+shop,()=>installVerifiedFoodSnapshot(shop,remote)):readFood(shop);
      const byId=new Map(now.items.map(x=>[String(x.id),x]));
      const wrong=items.filter(x=>{
        const y=byId.get(String(x.id));
        return !y||['name','vendor','unit','price','week','holiday','cat','frequency','note'].some(k=>String(x[k]??'')!==String(y[k]??''));
      });
      if(now.items.length!==items.length||wrong.length)
        throw Error('本機與雲端仍不一致：本機 '+now.items.length+' 筆／雲端 '+items.length+' 筆，欄位不同 '+wrong.length+' 筆');
      if(changed)refreshView(shop);
      masterChecked[shop]={state:'ok',time:Date.now(),hash:masterHash(now)};
      lastOk=new Date();lastErr='';setBadge();
      return {state:'ok',message:shop+'｜已確認雲端 '+items.length+' 筆，品名、單位、安全庫存與頻率均一致'+(changed?'；已更新本機清單':'')+'。'};
    }catch(err){
      lastErr=err.message;setBadge();
      return {state:'error',message:'品項同步失敗：'+err.message+'。本機舊資料暫存，但不能建立叫貨單。'};
    }
  };

  // 唯讀原始雲端診斷：用來區分雲端舊版與 Safari 本機存取問題。
  window.cloudFoodSourceDiagnostic=async function(shop){
    const local=readFood(shop),items=local.items||[];
    const local5=items.filter(x=>/水蓮\s*[（(]\s*5\s*兩\s*[）)]/.test(String(x.name||'')));
    if(!STORES.includes(shop))return {state:'error',message:'請先選擇鳥久或隼'};
    if(!key())return {state:'error',message:shop+' 本機 '+items.length+' 筆；尚未登入雲端，請按重新登入雲端。'};
    try{
      const r=await api({action:'master',store:shop});
      const remote=Array.isArray(r.items)?r.items:[];
      const remote5=remote.filter(x=>/水蓮\s*[（(]\s*5\s*兩\s*[）)]/.test(String(x.name||'')));
      const localIDs=new Set(items.map(x=>String(x.id)));
      const remoteIDs=new Set(remote.map(x=>String(x.id)));
      const extra=remote.filter(x=>!localIDs.has(String(x.id)));
      const missing=items.filter(x=>!remoteIDs.has(String(x.id)));
      const state=remote.length>0&&!extra.length&&!missing.length&&r.frequencySchema===1?'ok':'warning';
      return {state,message:'【原始雲端唯讀診斷】'+
        '\n店別：'+shop+'｜本機 '+items.length+' 筆｜雲端 '+remote.length+' 筆'+
        '\n水蓮（5兩）：本機 '+local5.length+' 筆／雲端 '+remote5.length+' 筆'+
        '\n雲端有、本機沒有：'+extra.length+' 筆'+(extra.length?'（'+extra.slice(0,5).map(x=>x.name).join('、')+'）':'')+
        '\n本機有、雲端沒有：'+missing.length+' 筆'+
        '\n雲端頻率欄位：'+(r.frequencySchema===1?'已支援':'未支援')+
        '\n'+(state==='ok'?'本機與雲端品項一致。':'本機與雲端不一致：請到叫貨頁按「重新檢查雲端品項」更新本機。')+
        '\n此診斷沒有修改任何資料。'};
    }catch(err){return {state:'error',message:'唯讀診斷失敗：'+err.message+'；本機 '+items.length+' 筆。'}}
  };
  // 同步驗證以每一店最新從雲端讀到的品項為準，不能用訂單「已同步」狀態代替。
  const masterChecked={};
  window.cloudFoodReadyForOrder=function(shop) {
    const state=masterChecked[shop];
    if(!state||state.state!=='ok')return false;
    if(Date.now()-state.time>3*60*60*1000)return false;
    return state.hash===masterHash(readFood(shop));
  };
  window.cloudFoodLoginAgain=function(){
    askKey(true);
    const shop=typeof current==='string'?current:'';
    if(shop&&key())return window.cloudFoodCheckOnOpen(shop);
    return Promise.resolve({state:'error',message:'請先輸入有效的雲端同步密碼。'});
  };
  /* ---------- 下載：共用酒款 ---------- */
  /* 酒款雲端為共用基準。不可因本機雜湊不同而回傳舊資料；也不可在第一次拉取時合併舊庫。 */
  async function pullWines(s) {
    if(wineFullReplaceRunning)return;
    const result=await api({action:'wines',store:s});
    if(!Array.isArray(result.items))throw Error(s+' 雲端酒款格式錯誤，保留本機資料');
    const remote=result.items,local=(wineDb()[s]||[]);
    const descCount=list=>list.filter(x=>String(x.desc||'').trim()).length;
    const rd=descCount(remote),ld=descCount(local);
    // 每次下載前留下本機資料副本，避免另一台電腦舊版本破壞介紹文。
    if(local.length && (wineHash(local)!==wineHash(remote))){
      try{
        const backupKey='wine:local-before-cloud:'+s;
        put(backupKey,{saved:new Date().toISOString(),rows:local});
      }catch(e){console.warn('酒款備份失敗',e)}
    }
    // 最新正式資料由 2026-12-04 Excel 全量取代，共 3,352 筆，其中 4 筆介紹文待補。
    // 舊電腦 2,197／2,406 筆不能阻止新版 3,352 筆主檔下發。
    // 不再寫死筆數：雲端介紹文完整度達 99% 即視為正式主檔（Excel 匯入後筆數會變動）。
    const authoritative=remote.length>=1000 && rd>=remote.length*0.99;
    const incomplete=(remote.length>=2000 && rd/remote.length<0.95);
    if(!remote.length || incomplete || (local.length && rd<ld && !authoritative)){
      lastErr=s+' 雲端 '+remote.length+' 筆／'+rd+' 筆介紹文，本機 '+local.length+' 筆／'+ld+' 筆介紹文；為防資料流失已拒絕套用不完整的雲端酒單。請先從完整 Excel 備份執行全量替換。';
      put('cloud:wine:warning:'+s,{time:new Date().toISOString(),message:lastErr});
      setBadge();
      return;
    }
    put('cloud:wine:warning:'+s,null);
    const db0=wineDb();db0[s]=remote;
    saveWineDb();put('cloud:wothers:'+s,Array.isArray(result.others)?result.others:[]);
    // 讓未匯入過新版的 Mac / Windows 也能更新本機共用目錄，避免酒類叫貨仍列出被刪除的舊酒款。
    if(authoritative && typeof sharedDB!=='undefined'){
      // 只補入新共用品項，避免重建目錄時清空既有酒商報價。
      if(!Array.isArray(sharedDB.products))sharedDB.products=[];
      const known=new Set(sharedDB.products.map(p=>String(p.name).trim().toLowerCase()+'|'+Number(p.ml)));
      let added=0;
      for(const w of remote){
        const identity=String(w.name).trim().toLowerCase()+'|'+Number(w.ml);
        if(known.has(identity))continue;
        sharedDB.products.push({key:'import:'+String(w.id),name:w.name,ml:Number(w.ml),type:w.type||'清酒',
          suppliers:w.supplier?[String(w.supplier)]:[],stores:{'鳥久':true,'隼':true}});
        known.add(identity);added++;
      }
      if(added){
        try{localStorage.setItem('toriqSharedWineLocalV1',JSON.stringify(sharedDB))}
        catch(e){console.warn('共用酒款本機更新失敗',e)}
      }
    }
    putRaw('cloud:wine:'+s,wineHash(remote));
  }

  /* ---------- 進入店別時的完整同步 ---------- */
  async function pull(s) {
    if (!CLOUD_URL || !s) return;
    if (!key()) { askKey(); if (!key()) { setBadge(); return; } }
    setBadge('sync');
    try {
      await serial('food:' + s, () => pullMaster(s));
      await serial('wines:' + s, () => pullWines(s));
      const from = monthsAgo(2), to = '9999-99';
      for (const kind of ['food', 'wine']) {
        const r = await api({ action: 'history', store: s, kind, from, to });
        await serial(kind + ':' + s, () => merge(kind, s, r.orders || [], from, to));
        fetchedMonths[kind + s] = from;
      }
      lastOk = new Date(); lastErr = '';
    } catch (e) { lastErr = e.message; }
    setBadge();
    refreshView(s);
    await flushAddWines();
    await pushOrders('food', s); await pushOrders('wine', s); await pushWines(s);
  }

  async function pullMonth(kind, s, month) {
    if (!CLOUD_URL || !key() || !month || month >= (fetchedMonths[kind + s] || '9999-99')) return false;
    const done = 'm:' + kind + s + month;
    if (fetchedMonths[done]) return false;
    try {
      const r = await api({ action: 'history', store: s, kind, from: month, to: month });
      merge(kind, s, r.orders || [], month, month); fetchedMonths[done] = true; return true;
    } catch (e) { lastErr = e.message; setBadge(); return false; }
  }

  function refreshView(s) {
    if (!isCurrent(s)) return;
    syncMemory(s);
    const h = (document.getElementById('heading') || {}).textContent || '';
    if (h.includes('叫貨管理') && typeof mode !== 'undefined' && mode !== 'order') drawOrder();
    else if (h.includes('叫貨管理') && document.getElementById('oi')) drawItems();
    if (h.includes('酒類叫貨紀錄') && document.getElementById('whl')) drawWineHist();
    const w = document.getElementById('wine');
    if (w && w.style.display !== 'none' && typeof render === 'function') { try { render(); } catch (e) { } }
  }

  /* ---------- 加入另一店的共用品項／酒款 ---------- */
  function adoptFoodPanel() {
    const ob = document.getElementById('ob'); if (!ob) return;
    const others = get('cloud:others:' + current) || [];
    const vendors = get('cloud:vendors') || [];
    const vn = id => (vendors.find(v => v.id === id) || {}).name || '';
    const box = document.createElement('div');
    box.innerHTML = '<h2 style="margin-top:24px">共用品項（本店未使用）</h2><p class="muted">另一店在用、或試算表裡本店未勾選的品項。點一下可勾選使用台、填安全量後加入本店。</p><input id="adoptQ" placeholder="搜尋品名或廠商"><div id="adoptL"></div>';
    ob.appendChild(box);
    const draw = () => {
      const q = norm(document.getElementById('adoptQ').value), L = document.getElementById('adoptL'); L.replaceChildren();
      const list = others.filter(o => !q || norm(o.name + vn(o.vendor)).includes(q));
      if (!list.length) { L.innerHTML = '<p class="muted">' + (others.length ? '沒有符合的品項' : '目前沒有其他可加入的品項') + '</p>'; return; }
      list.slice(0, 80).forEach(o => {
        const d = document.createElement('div'); d.className = 'item';
        d.textContent = vn(o.vendor) + '｜' + o.name + '｜' + o.price + '/' + o.unit;
        d.onclick = () => {
          if (!od.vendors.some(v => v.id === o.vendor)) { const v = vendors.find(v => v.id === o.vendor); if (v) od.vendors.push(Object.assign({}, v)); }
          editItem(o.id, Object.assign({}, o, { cat: '' }));
        };
        L.appendChild(d);
      });
      if (list.length > 80) L.insertAdjacentHTML('beforeend', '<p class="muted">還有 ' + (list.length - 80) + ' 筆，請用搜尋縮小範圍</p>');
    };
    document.getElementById('adoptQ').oninput = draw; draw();
  }
  function adoptWinePage() {
    show('landing');
    document.getElementById('heading').textContent = current + '居酒屋｜加入共用酒款';
    const others = get('cloud:wothers:' + current) || [];
    const L = document.getElementById('landing');
    L.innerHTML = '<button class="alt" onclick="wineHub()">返回酒類管理</button><h2 style="margin-top:14px">共用酒款（本店未使用）</h2><p class="muted">另一店有賣、本店還沒上架的酒款。加入後售價、杯價、介紹與另一店共用。</p><input id="wq" placeholder="搜尋酒名或代理商"><div id="wal"></div>';
    const draw = () => {
      const q = norm(document.getElementById('wq').value), box = document.getElementById('wal'); box.replaceChildren();
      const list = others.filter(w => !q || norm(w.name + w.supplier).includes(q));
      if (!list.length) { box.innerHTML = '<p class="muted">' + (others.length ? '沒有符合的酒款' : '目前沒有其他可加入的酒款') + '</p>'; return; }
      list.slice(0, 80).forEach(w => {
        const d = document.createElement('div'); d.className = 'item';
        const b = document.createElement('button'); b.textContent = '加入本店'; b.style.marginTop = '6px';
        d.textContent = w.name.replace(/\n/g, ' ') + '｜' + (w.ml || '') + 'ml｜' + (w.supplier || '未填代理商') + '｜售價 ' + (w.price || '—');
        d.appendChild(document.createElement('br')); d.appendChild(b);
        b.onclick = () => {
          const dbx = wineDb(); (dbx[current] = dbx[current] || []).push(Object.assign({}, w));
          others.splice(others.indexOf(w), 1); put('cloud:wothers:' + current, others);
          persist(); draw();
        };
        box.appendChild(d);
      });
    };
    document.getElementById('wq').oninput = draw; draw();
  }

  /* ---------- 同步密碼與狀態標示 ---------- */
  function askKey(force) {
    if (!CLOUD_URL || (needKeyAsked && !force)) return;
    needKeyAsked = true;
    const k = prompt('請輸入雲端同步密碼（向店長索取）。\n輸入一次後這支手機會記住。');
    if (k && k.trim()) putRaw('cloud:key', k.trim());
  }
  function pendingCount(s) {
    if (!s) return 0;
    let n = 0;
    for (const kind of ['food', 'wine']) { const S = syncedSet(kind, s); n += readList(kind, s).filter(h => !S.has(String(h.id))).length; }
    return n;
  }
  function setBadge(state) {
    let b = document.getElementById('cloudBadge');
    const top = document.getElementById('top');
    if (!b && top) {
      b = document.createElement('button'); b.id = 'cloudBadge'; b.type = 'button';
      b.style.cssText = 'margin-top:8px;font-size:12px;padding:4px 10px;border-radius:999px;border:1px solid #666;background:transparent;color:#ddd;cursor:pointer';
      b.onclick = () => { if (!CLOUD_URL) return alert('尚未設定雲端同步網址，資料只存在這支手機。'); if (!key() || lastErr === 'auth') askKey(true); const s = typeof current !== 'undefined' ? current : ''; if (s) pull(s); };
      top.appendChild(document.createElement('br')); top.appendChild(b);
    }
    if (!b) return;
    const s = typeof current !== 'undefined' ? current : '';
    const p = pendingCount(s);
    let t;
    if (!CLOUD_URL) t = '本機模式（未連雲端）';
    else if (!key()) t = '☁ 點此輸入同步密碼';
    else if (state === 'sync') t = '☁ 同步中…';
    else if (lastErr === 'auth') t = '☁ 同步密碼錯誤，點此重新輸入';
    else if (lastErr === 'old') t = '☁ 試算表程式需要更新（請店長更新 Apps Script）';
    else if (lastErr) t = '☁ 暫時無法同步' + (p ? '・' + p + ' 筆待上傳' : '') + '（點此重試）';
    else if (p) t = '☁ ' + p + ' 筆待上傳';
    else t = '☁ 已同步' + (lastOk ? ' ' + lastOk.toTimeString().slice(0, 5) : '');
    b.textContent = t;
  }

  /* ---------- 接上原本的功能 ---------- */
  Storage.prototype.setItem = function (k, v) {
    rawSet.call(this, k, v);
    if (applying || this !== LS) return;
    const m = /^(ordersV2|wineOrdersV3):(.+)$/.exec(k);
    if (m) { const kind = m[1] === 'ordersV2' ? 'food' : 'wine', s = m[2]; pushSoon(kind + s, () => pushOrders(kind, s)); }
    // 酒款本機編輯不自動上傳，以免另一台電腦的舊介紹文覆蓋雲端。
  };
  if (typeof enter === 'function') {
    const _enter = enter;
    enter = function (s) { const r = _enter.apply(this, arguments); setBadge(); pull(s); return r; };
  }
  if (typeof home === 'function') {
    const _home = home;
    home = function () { const r = _home.apply(this, arguments); setBadge(); return r; };
  }
  if (typeof drawOrder === 'function') {
    const _do = drawOrder;
    drawOrder = function () { const r = _do.apply(this, arguments); if (typeof mode !== 'undefined' && mode === 'settings' && CLOUD_URL) adoptFoodPanel(); return r; };
  }
  if (typeof wineHub === 'function') {
    const _wh = wineHub;
    wineHub = function () {
      const r = _wh.apply(this, arguments);
      if (CLOUD_URL) {
        const row = document.createElement('div'); row.className = 'row'; row.style.marginTop = '12px';
        const b = document.createElement('button'); b.textContent = '從共用酒款加入'; b.onclick = adoptWinePage;
        row.appendChild(b); document.getElementById('landing').appendChild(row);
      }
      return r;
    };
  }
  if (typeof wineMessage === 'function') {
    const _wm = wineMessage;
    wineMessage = function () { const h = _wm.apply(this, arguments); if (h && typeof wWho !== 'undefined') h.who = wWho; return h; };
  }
  if (typeof historyDraw === 'function') {
    const _hd = historyDraw;
    historyDraw = function () {
      const r = _hd.apply(this, arguments), mo = (document.getElementById('month') || {}).value;
      pullMonth('food', current, mo).then(ok => { if (ok && document.getElementById('hist')) { syncMemory(current); _hd(); } });
      return r;
    };
  }
  if (typeof drawWineHist === 'function') {
    const _dw = drawWineHist;
    drawWineHist = function () {
      const r = _dw.apply(this, arguments), mo = (document.getElementById('whm') || {}).value;
      pullMonth('wine', current, mo).then(ok => { if (ok && document.getElementById('whl')) _dw(); });
      return r;
    };
  }
  // 報價單匯入：新增／更新酒款並標記兩店；失敗時保留，下次同步重送
  window.cloudAddWines = function (list) {
    const box = (get('cloud:pendingAddWines') || []).concat(list || []);
    put('cloud:pendingAddWines', box);
    return flushAddWines();
  };
  function flushAddWines() {
    return serial('addWines', async () => {
      const box = get('cloud:pendingAddWines') || [];
      if (!box.length || !CLOUD_URL || !key()) return;
      try { await api({ action: 'addWines', store: STORES[0], stores: STORES, rows: box }, true); put('cloud:pendingAddWines', []); lastErr = ''; }
      catch (e) { lastErr = e.message; }
      setBadge();
    });
  }
  /* 使用者確認酒款 Excel 更新後，明確同步已存在的兩店酒單 */
  /* 舊的主檔局部補丁可能不完整；禁止背景更新覆蓋酒款雲端。 */
  window.cloudSyncImportedWines = async function (shops) {
    return {state:'protected',message:'酒款雲端已啟用防覆蓋保護。一般更新暫存本機；完整匯入請使用「酒款全量替換」並驗證介紹文。'};
  };

  /* 增量匯入：下載雲端既有酒單作備份；新酒款依唯一 ID 合併，不修改任何既有酒款。 */
  window.cloudWineIncrementSnapshot=async function(){
    if(!key())throw Error('尚未登入雲端同步');
    const wines={};
    for(const shop of ['鳥久','隼']){
      const result=await api({action:'wines',store:shop});
      if(!Array.isArray(result.items))throw Error(shop+' 雲端資料讀取失敗');
      wines[shop]=result.items;
    }
    return {format:'toriq-wine-cloud-backup-v1',created:new Date().toISOString(),wines};
  };
  window.cloudAppendWineItems=async function(additions){
    if(!key())return {state:'error',message:'請先登入雲端同步'};
    if(!Array.isArray(additions)||additions.length!==331)return {state:'error',message:'增量品項須為 331 筆'};
    const ids=additions.map(x=>String(x.id));
    if(new Set(ids).size!==331)return {state:'error',message:'新酒款 ID 重複'};
    wineFullReplaceRunning=true;wineWriteAuthorized=true;
    const done=[];
    try{
      for(const shop of ['鳥久','隼']){
        await serial('wines:'+shop,async()=>{
          const r=await api({action:'wines',store:shop});
          if(!Array.isArray(r.items)||r.items.length!==3352)throw Error(shop+' 雲端現有 '+(r.items?.length??'未知')+' 筆，非預期 3352 筆；為避免覆蓋資料已停止');
          const currentIds=new Set(r.items.map(x=>String(x.id)));
          const existingNew=additions.filter(x=>currentIds.has(String(x.id)));
          if(existingNew.length)throw Error(shop+' 有 '+existingNew.length+' 筆新酒款 ID 已存在，避免重複匯入');
          const merged=r.items.concat(additions.map(x=>({...x})));
          await api({action:'saveWines',store:shop,rows:merged},true);
          const verified=await api({action:'wines',store:shop});
          if(!Array.isArray(verified.items)||verified.items.length!==3683)throw Error(shop+' 回讀筆數不符，應為3683筆');
          const byId=new Map(verified.items.map(x=>[String(x.id),x]));
          for(const item of additions){
            const found=byId.get(String(item.id));
            if(!found||String(found.name)!==String(item.name)||Number(found.ml)!==Number(item.ml)||String(found.desc||'')!==String(item.desc||''))
              throw Error(shop+' 新增品項驗證失敗：'+item.id);
          }
          const original=new Map(r.items.map(x=>[String(x.id),x]));
          for(const old of r.items){
            const current=byId.get(String(old.id));
            if(!current||String(current.name)!==String(old.name)||Number(current.ml)!==Number(old.ml)||Number(current.cost)!==Number(old.cost)||String(current.desc||'')!==String(old.desc||''))
              throw Error(shop+' 原有品項被修改：'+old.id);
          }
          const database=wineDb();database[shop]=verified.items;saveWineDb();
          putRaw('cloud:wine:'+shop,wineHash(verified.items));
        });
        done.push(shop);
      }
      if(typeof sharedDB!=='undefined'){
        const seen=new Set((sharedDB.products||[]).map(p=>String(p.name).trim().toLowerCase()+'|'+Number(p.ml)));
        for(const x of additions){
          const identity=String(x.name).trim().toLowerCase()+'|'+Number(x.ml);
          if(seen.has(identity))continue;
          sharedDB.products.push({key:'import:'+String(x.id),name:x.name,ml:Number(x.ml),type:x.type,
            suppliers:x.supplier?[x.supplier]:[],stores:{'鳥久':true,'隼':true}});
          seen.add(identity);
        }
        try{localStorage.setItem('toriqSharedWineLocalV1',JSON.stringify(sharedDB))}catch(e){console.warn(e)}
      }
      lastErr='';lastOk=new Date();setBadge();
      return {state:'ok',message:'兩店各新增331筆，雲端各3683筆；原有3352筆未變動'};
    }catch(e){lastErr=e.message;setBadge();return {state:'error',message:'已完成 '+(done.join('、')||'0店')+'；'+e.message+'。請勿重複匯入，先確認兩店狀態'};}
    finally{wineFullReplaceRunning=false;wineWriteAuthorized=false}
  };
  /* V6.62 客人酒單：設定本店「在店現貨」，立即寫入雲端並更新本機 */
  window.cloudSetWineStock=async function(shop,ids,on){
    if(!CLOUD_URL||!key())throw Error('尚未登入雲端');
    const r=await api({action:'setWineStock',store:shop,ids,on},true);
    if(!r.ok)throw Error(r.error||'雲端更新失敗');
    const set=new Set(ids.map(String)),d=wineDb();
    for(const w of (d[shop]||[]))if(set.has(String(w.id))){w.stock=Object.assign({},w.stock,{[shop]:!!on})}
    saveWineDb();putRaw('cloud:wine:'+shop,wineHash(d[shop]||[]));
    return r;
  };
  window.cloudUploadWinePhoto=async function(id,dataUrl,remove){
    if(!CLOUD_URL||!key())throw Error('尚未登入雲端');
    const r=remove?await api({action:'removeWinePhoto',store:STORES[0],id},true):await api({action:'uploadWinePhoto',store:STORES[0],id,data:dataUrl,mime:'image/jpeg'},true);
    if(!r.ok)throw Error(r.error||'上傳失敗');
    const d=wineDb();
    for(const shop of STORES){for(const w of (d[shop]||[]))if(String(w.id)===String(id))w.photo=remove?'':r.photo;putRaw('cloud:wine:'+shop,wineHash(d[shop]||[]))}
    saveWineDb();
    return remove?'':r.photo;
  };
  // V6.66：自動上架前先重新下載雲端酒單，避免用到本機舊資料（舊分頁、手動改過的酒款）對錯酒款編號
  window.cloudRefreshWines=function(shop){return serial('wines:'+shop,()=>pullWines(shop))};
  window.cloudMenuUrl=function(shop){return new URL('menu.html?store='+encodeURIComponent(shop),location.href).href};
  /* 唯讀：讀兩店雲端酒單，給 Excel 上傳預覽用（以雲端為準，不看本機）。 */
  window.cloudWineSnapshot=async function(){
    if(!CLOUD_URL||!key())return null;
    const out={};
    for(const shop of STORES){const r=await api({action:'wines',store:shop});out[shop]=Array.isArray(r.items)?r.items:[];out.schema=Number(r.wineSchema)||0}
    return out;
  };
  /* 酒款 Excel 主檔匯入（V6.54）：一次上傳兩店，依酒款ID新增／更新，再逐店讀回核對並更新本機。 */
  window.cloudImportWineMaster = async function (rows, opts) {
    const exclusive=!!(opts&&opts.exclusive);
    if (!CLOUD_URL) return {state:'error',message:'尚未設定雲端'};
    if (!key()) return {state:'error',message:'請先登入雲端同步'};
    if (!Array.isArray(rows)||!rows.length) return {state:'error',message:'沒有可匯入的酒款'};
    wineFullReplaceRunning=true;
    setBadge('sync');
    try {
      const probe=await api({action:'wines',store:STORES[0]});
      if(!(Number(probe.wineSchema)>=5))throw Error('雲端 Apps Script 尚未更新到 v3.9。請先貼上新版 Code.gs 並「部署新版本」，再重新上傳');
      const r=await api({action:'importWineMaster',store:STORES[0],rows,exclusive},true);
      const same=(a,b)=>String(a??'').trim()===String(b??'').trim();
      const summary=[];
      for (const shop of STORES) {
        await serial('wines:'+shop,async()=>{
          const check=await api({action:'wines',store:shop});
          const items=Array.isArray(check.items)?check.items:null;
          if(!items)throw Error(shop+' 雲端讀回失敗');
          const byId=new Map(items.map(x=>[String(x.id),x]));
          const bad=[];
          for(const w of rows){
            const want=w.stores&&w.stores[shop];
            if(want===undefined)continue;
            const got=byId.get(String(w.id));
            if(!want){if(got)bad.push(w.id);continue}
            if(!got||!['name','desc','region','rice','material'].every(k=>same(got[k],w[k])))bad.push(w.id);
          }
          if(bad.length)throw Error(shop+' 雲端核對不符 '+bad.length+' 筆（例：'+bad.slice(0,3).join('、')+'）');
          if(exclusive){const want=rows.filter(w=>w.stores&&w.stores[shop]).length;if(items.length!==want)throw Error(shop+' 雲端 '+items.length+' 款，應為 '+want+' 款');}
          const d=wineDb();d[shop]=items;saveWineDb();
          put('cloud:wothers:'+shop,Array.isArray(check.others)?check.others:[]);
          put('cloud:wine:warning:'+shop,null);
          putRaw('cloud:wine:'+shop,wineHash(items));
          summary.push(shop+' '+items.length+' 款');
        });
      }
      lastErr='';lastOk=new Date();
      return {state:'ok',message:'酒款已更新：新增 '+(r.added||0)+'、更新 '+(r.updated||0)+' 款'+(exclusive?'、Excel 未列取消使用 '+(r.unlisted||0)+' 款':'')+'。\n雲端核對完成（'+summary.join('、')+'），其他手機／電腦下次開啟會自動同步。'};
    } catch(e) {
      lastErr=e.message;
      return {state:'error',message:e.message+'（本機酒單未變更；如雲端已部分寫入，重新上傳同一份 Excel 即可）'};
    } finally { wineFullReplaceRunning=false;setBadge(); }
  };
  /* 明確覆蓋：僅由酒款全量替換按鈕呼叫。兩店寫入後逐店讀回驗證。 */
  window.cloudReplaceWinesExplicitly = async function (replacement) {
    if (!CLOUD_URL) return {state:'error',message:'尚未設定雲端'};
    if (!key()) return {state:'error',message:'請先登入雲端同步'};
    const done=[];
    wineFullReplaceRunning=true;
    wineWriteAuthorized=true;
    try {
      for (const shop of ['鳥久','隼']) {
        const rows=replacement[shop];
        if (!Array.isArray(rows)||rows.length!==3352) throw Error(shop+' 上傳筆數不正確（預期 3,352）');
        await serial('wines:'+shop,async()=>{
          await api({action:'saveWines',store:shop,rows},true);
          const check=await api({action:'wines',store:shop});
          if (!Array.isArray(check.items)||check.items.length!==rows.length) throw Error(shop+' 雲端讀回 '+(check.items?.length||0)+' 筆，預期 '+rows.length);
          const expectedDescriptions=rows.filter(x=>String(x.desc||'').trim()).length;
          const actualDescriptions=check.items.filter(x=>String(x.desc||'').trim()).length;
          if(actualDescriptions!==expectedDescriptions)throw Error(shop+' 酒款介紹文讀回不完整：預期 '+expectedDescriptions+' 筆，實際 '+actualDescriptions+' 筆');
          putRaw('cloud:wine:'+shop,wineHash(rows));
        });
        done.push(shop);
      }
      lastErr='';lastOk=new Date();setBadge();
      return {state:'ok',message:'鳥久、隼雲端各已核對 3,352 筆（介紹文以來源檔為準）'};
    } catch(e) {
      lastErr=e.message;setBadge();
      return {state:'error',message:'已完成 '+(done.join('、')||'0店')+'；'+e.message};
    } finally { wineFullReplaceRunning=false;wineWriteAuthorized=false; }
  };
  // 酒類管理專用：只讀雲端比對，不觸發任何酒款寫入。
  window.cloudWineCheckAndRefresh = async function(){
    if(!key())return {state:'login',message:'請先完成雲端同步登入'};
    const result=[];
    for(const shop of STORES){
      try{
        const remote=await api({action:'wines',store:shop});
        const rows=remote.items||[];
        const desc=rows.filter(x=>String(x.desc||'').trim()).length;
        const local=(wineDb()[shop]||[]);
        const ldesc=local.filter(x=>String(x.desc||'').trim()).length;
        result.push(shop+'：雲端 '+rows.length+' 筆／介紹文 '+desc+' 筆；本機 '+local.length+' 筆／介紹文 '+ldesc+' 筆');
        if(rows.length && desc/rows.length>=.95 && (desc>=ldesc || (rows.length===3352&&desc>=3348))) await serial('wines:'+shop,()=>pullWines(shop));
      }catch(e){result.push(shop+'：讀取失敗 '+e.message)}
    }
    if(typeof current!=='undefined'&&current)refreshView(current);
    return {state:'checked',message:result.join('\n')+'\n目前酒款只允許手動完整匯入寫回雲端。'};
  };
  /* 管理者主動操作：兩店叫貨主檔覆蓋，保留所有既有叫貨紀錄。 */
  window.cloudFoodMasterSnapshot=async function(){
    if(!key())throw Error('請先完成雲端同步登入');
    const stores={};
    for(const s of STORES){
      const r=await api({action:'master',store:s});
      if(!Array.isArray(r.items)||!Array.isArray(r.vendors))throw Error(s+' 雲端主檔讀取失敗');
      stores[s]={items:r.items,vendors:r.vendors,others:r.others||[],stockTextSchema:r.stockTextSchema};
    }
    return {format:'toriq-cloud-food-before-replace-v1',savedAt:new Date().toISOString(),stores};
  };
  window.cloudReplaceFoodExplicitly=async function(payload){
    if(!key())return {state:'error',message:'尚未登入雲端'};
    const expect={vendors:payload.vendors.length,products:payload.products.length,'鳥久':payload.stores['鳥久'].length,'隼':payload.stores['隼'].length};
    try{
      const cap=await api({action:'master',store:'鳥久'});
      if(cap.foodReplaceSchema!==2)return {state:'error',message:'雲端 Apps Script 尚未更新到 v3.7。請先貼上新版 Code.gs 並「部署新版本」，再重新上傳。'};
      const response=await api({action:'replaceFoodCatalog',store:'鳥久',
        vendors:payload.vendors,products:payload.products,stores:payload.stores,expect},true);
      if(response.productCount!==expect.products||response.vendorCount!==expect.vendors||
         response.storeCounts?.['鳥久']!==expect['鳥久']||response.storeCounts?.['隼']!==expect['隼'])
        throw Error('雲端替換結果筆數不符');
      for(const shop of ['鳥久','隼']){
        const r=await api({action:'master',store:shop});
        const want=new Map(payload.stores[shop].map(x=>['master-i:'+String(x.sourceId),x]));
        const ids=new Set((r.items||[]).map(x=>String(x.id)));
        if(r.items?.length!==expect[shop]||ids.size!==r.items.length||[...want.keys()].some(id=>!ids.has(id)))
          throw Error(shop+' 雲端回讀筆數或品項代碼不符');
        if((r.items||[]).some(x=>String(x.frequency??'')!==String(want.get(String(x.id)).frequency??'')))throw Error(shop+' 雲端叫貨頻率讀回不一致');
        const keep=readFood(shop);
        const merged={...keep,items:r.items,vendors:r.vendors,history:keep.history||[]};
        put(KEYS.food+shop,merged);
        putRaw('cloud:master:'+shop,masterHash(merged));
        put('cloud:others:'+shop,r.others||[]);
      }
      if(typeof current!=='undefined'&&current)refreshView(current);
      lastOk=new Date();lastErr='';setBadge();
      return {state:'ok',message:'雲端叫貨主檔已更新：共用 '+expect.products+' 筆、'+expect.vendors+' 家廠商；鳥久 '+expect['鳥久']+' 筆、隼 '+expect['隼']+' 筆。舊品項已移除，歷史叫貨紀錄保留。'};
    }catch(e){lastErr=e.message;setBadge();return {state:'error',message:'雲端更新未通過驗證：'+e.message+'（更新前已下載雲端備份，可用來還原）'};}
  };
  /* 匯入 Excel 後立即同步店別主檔，避免尚未建立 cloud:master 標記時跳過資料 */
  window.cloudSyncImportedFood = async function (shops) {
    if (!CLOUD_URL) return { state: 'local', message: '此網站尚未設定雲端網址，資料目前只保存在本機' };
    if (!key()) return { state: 'login', message: '尚未輸入雲端同步密碼，請點擊雲端狀態按鈕登入後再同步' };
    const done = [];
    try {
      for (const s of shops) {
        if (!STORES.includes(s)) continue;
        await serial('food:' + s, () => pushMasterNow(s, true));
        done.push(s);
      }
      lastOk = new Date();
      lastErr = '';
      setBadge();
      return { state: 'ok', stores: done, message: done.join('、') + ' 的品項及安全庫存已送交雲端主檔' };
    } catch (e) {
      lastErr = e.message;
      setBadge();
      return { state: 'error', stores: done, message: '雲端更新失敗：' + e.message + '。本機匯入資料仍保留，請稍後重試同步' };
    }
  };
  // V6.66：分頁長時間開著時，回到畫面超過 10 分鐘就重新同步，避免一直用舊資料
  let lastVisiblePull=Date.now();
  document.addEventListener('visibilitychange',()=>{
    if(document.visibilityState!=='visible'||typeof current==='undefined'||!current)return;
    if(Date.now()-lastVisiblePull<10*60*1000)return;
    lastVisiblePull=Date.now();pull(current);
  });
  window.addEventListener('online', () => { if (typeof current !== 'undefined' && current) { pushOrders('food', current); pushOrders('wine', current); pull(current); } });
  setBadge();
})();
