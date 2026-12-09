/* 2026-12-09 Food full replacement UI: NEVER auto-delete on load */
(function(){
 function download(name,obj){
  const url=URL.createObjectURL(new Blob([JSON.stringify(obj,null,2)],{type:'application/json;charset=utf-8'}));
  const a=document.createElement('a');a.href=url;a.download=name;document.body.append(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),3000);
 }
 function codeKey(s){return String(s||'').trim();}
 function validate(d){
  if(!d||d.format!=='toriq-food-master-v1'||d.replaceMode!=='replace-all-preserve-history')throw Error('請選擇 12/9 的「叫貨主檔全量替換」專用 JSON');
  if(!Array.isArray(d.products)||d.products.length!==489||!Array.isArray(d.vendors)||d.vendors.length!==31)throw Error('主檔必須有489筆商品、31家廠商');
  const ids=new Set();
  for(const p of d.products){if(!codeKey(p.id)||!p.vendor||!p.name)throw Error('商品代碼、廠商或名稱空白');if(ids.has(codeKey(p.id)))throw Error('重複品項代碼 '+p.id);ids.add(codeKey(p.id))}
  for(const [name,count] of [['鳥久',225],['隼',209]]){
   const list=d.stores?.[name];if(!Array.isArray(list)||list.length!==count)throw Error(name+' 應有 '+count+' 筆啟用品項');
   const used=new Set();
   for(const item of list){const id=codeKey(item.sourceId);if(!ids.has(id)||used.has(id))throw Error(name+' 無效或重複品項代碼 '+id);used.add(id)}
  }
  return d;
 }
 window.foodReplacePanel=function(){
  const el=document.createElement('section');el.className='importer';el.style.cssText='border:2px solid #53643c;margin-bottom:18px';
  el.innerHTML='<h2>12/9 叫貨品項主檔｜全量替換（不合併舊品項）</h2><p class="muted">以新Excel的489筆代碼為準：鳥久225筆、隼209筆使用中，其他182筆留在共用主檔且兩店停用。只更換品項／供應商／價格／安全庫存，不刪除歷史叫貨紀錄。操作前必須備份雲端。</p><button type="button" class="alt" id="foodReplaceBackup">① 下載兩店雲端舊資料備份</button><p id="foodReplaceBackupMsg" class="muted">尚未備份</p><label>② 選擇 12/9 的全量替換 JSON</label><input id="foodReplaceFile" type="file" accept=".json,application/json"><p id="foodReplaceStatus" class="muted" role="status">尚未選擇檔案</p><button type="button" id="foodReplaceGo" disabled>③ 替換兩店舊品項（保留歷史紀錄）</button>';
  const bk=el.querySelector('#foodReplaceBackup'),msg=el.querySelector('#foodReplaceBackupMsg');
  const input=el.querySelector('#foodReplaceFile'),status=el.querySelector('#foodReplaceStatus'),go=el.querySelector('#foodReplaceGo');
  let data=null,snapshot=null;
  bk.onclick=async()=>{
   bk.disabled=true;msg.textContent='讀取兩店雲端原始資料中…';
   try{
    if(typeof window.cloudFoodMasterSnapshot!=='function')throw Error('雲端同步模組未載入新版');
    snapshot=await window.cloudFoodMasterSnapshot();
    download('鳥久隼_舊叫貨品項_雲端備份_'+new Date().toISOString().slice(0,10)+'.json',snapshot);
    msg.textContent='雲端已備份：鳥久 '+snapshot.stores['鳥久'].items.length+' 筆、隼 '+snapshot.stores['隼'].items.length+' 筆。確認檔案已下載。';
   }catch(e){snapshot=null;msg.textContent='備份失敗：'+e.message}
   finally{bk.disabled=false}
  };
  input.onchange=async()=>{
   data=null;go.disabled=true;
   try{
    if(!input.files?.[0])return;
    data=validate(JSON.parse(await input.files[0].text()));
    const missing=data.products.filter(p=>p.price===null).length;
    const zero=data.products.filter(p=>p.price===0).length;
    status.textContent='確認：共用主檔 489 筆、31 家廠商；鳥久 225 筆、隼 209 筆。空白進價 '+missing+' 筆、零元 '+zero+' 筆（以原檔為準）。不保留舊未列品項。';
    go.disabled=false;
   }catch(e){status.textContent='檔案驗證失敗：'+e.message}
  };
  go.onclick=async()=>{
   if(!data)return;
   if(!snapshot){alert('請先成功下載兩店雲端備份，再進行全量替換。');return}
   if(!confirm('確定用12/9 Excel全量取代鳥久與隼的叫貨品項？舊品項刪除，歷史紀錄保留。'))return;
   if(prompt('最後確認：請輸入「替換489」')!=='替換489')return;
   go.disabled=true;input.disabled=true;status.textContent='正在核對代碼、備份與雲端主檔…';
   try{
    if(typeof window.cloudReplaceFoodExplicitly!=='function')throw Error('雲端替換功能尚未載入');
    const vendorId=name=>'master-v:'+String(name).trim();
    const vendorList=data.vendors.map(v=>({id:vendorId(v.name),name:v.name,days:v.days||'',note:v.note||''}));
    const results={};
    for(const shop of ['鳥久','隼']){
     results[shop]={vendors:vendorList.map(v=>({...v})),items:data.stores[shop].map(p=>({
      id:'master-i:'+shop+':'+codeKey(p.sourceId),sourceId:codeKey(p.sourceId),
      vendor:vendorId(p.vendor),name:p.name,cat:p.cat||'備品',price:Number(p.price)||0,unit:p.unit||'',
      week:String(p.week||''),holiday:String(p.holiday||''),note:String(p.note||''),frequency:p.frequency||'',
      needsStationReview:!!p.needsStationReview,sourceCategory:p.sourceCategory||''
     }))};
    }
    const result=await window.cloudReplaceFoodExplicitly(results);
    status.textContent=result.message;
    if(result.state==='ok'){
     if(typeof current!=='undefined'&&current){od=getOrder();vendor='';amounts={};drawOrder()}
     alert('兩店全量替換成功。'+result.message);
    }else alert('未通過雲端驗證：'+result.message);
   }catch(e){status.textContent='未完成：'+e.message;alert(status.textContent)}
   finally{go.disabled=false;input.disabled=false}
  };
  return el;
 };
})();