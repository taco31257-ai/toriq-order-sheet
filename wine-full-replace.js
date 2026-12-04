/* 酒款全量替換：必須使用者手動確認，絕不在載入頁面時清空資料。 */
(function(){
function downloadJson(name,data){
 const a=document.createElement('a'),u=URL.createObjectURL(new Blob([JSON.stringify(data,null,2)],{type:'application/json'}));
 a.href=u;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),1500);
}
function validRows(payload){
 if(!payload||payload.format!=='toriq-wine-local-backup-v1')throw Error('請選擇最新 2026-12-04 Excel 產生的「兩店 3352 筆」JSON');
 const w=payload.wines;
 if(!w||!Array.isArray(w['鳥久'])||!Array.isArray(w['隼']))throw Error('沒有兩家店的完整酒單');
 for(const s of ['鳥久','隼']){
  if(w[s].length!==3352)throw Error(s+' 檔案筆數為 '+w[s].length+'，預期 3,352');
  for(let i=0;i<w[s].length;i++){
   const x=w[s][i];
   if(!x||!String(x.name||'').trim()||!Number.isFinite(Number(x.ml))||Number(x.ml)<=0)throw Error(s+' 第'+(i+1)+'筆酒名或容量不正確');
   if(!Number.isFinite(Number(x.cost))||Number(x.cost)<=0)throw Error(s+' 第'+(i+1)+'筆沒有有效進價，停止匯入');
  }
 }
 for(let i=0;i<3352;i++)if(String(w['鳥久'][i].id)!==String(w['隼'][i].id))throw Error('兩店第'+(i+1)+'筆 ID 不一致');
 for(const shop of ['鳥久','隼']){
  const ids=w[shop].map(x=>String(x.id||''));
  if(new Set(ids).size!==3352)throw Error(shop+' 有重複或缺少酒款編號，禁止全量取代');
 }
 return w;
}
window.wineFullReplacePanel=function(){
 const el=document.createElement('section');el.className='importer';
 el.innerHTML='<h2>酒款全量替換｜兩店全部上架</h2><p class="muted">此功能會取代鳥久與隼目前全部酒款，並重新建立共用酒品目錄；不刪除歷史叫貨紀錄。正式操作前先下載備份。兩店獨立使用開關仍保留。</p><div class="row"><button type="button" class="alt" id="fullWineBackup">① 下載舊酒單備份</button></div><label>② 選擇 2026-12-04 最新 Excel 產生的兩店各 3,352 筆 JSON</label><input id="fullWineFile" type="file" accept=".json,application/json"><p id="fullWineStatus" role="status" class="muted">尚未讀取新資料</p><button id="fullWineApply" type="button" disabled>③ 確認清空舊酒單並匯入兩店</button>';
 const file=el.querySelector('#fullWineFile'),status=el.querySelector('#fullWineStatus'),btn=el.querySelector('#fullWineApply');
 let rows=null,backed=false;
 el.querySelector('#fullWineBackup').onclick=()=>{
  downloadJson('鳥久隼_覆蓋前備份_'+new Date().toISOString().slice(0,10)+'.json',{
   format:'toriq-wine-local-backup-v1',saved:new Date().toISOString(),wines:db,
   sharedWineDb:sharedDB
  });
  backed=true;status.textContent='已產生下載備份；請確認瀏覽器已儲存檔案。';
 };
 file.onchange=async()=>{
  rows=null;btn.disabled=true;
  try{
   if(!file.files?.[0])return;
   const data=JSON.parse(await file.files[0].text());rows=validRows(data);
   const distinct=new Set(rows['鳥久'].map(w=>String(w.id))).size;
   status.textContent='驗證通過：鳥久 '+rows['鳥久'].length+' 筆、隼 '+rows['隼'].length+' 筆；不同 ID '+distinct+'；有介紹文 '+rows['鳥久'].filter(w=>String(w.desc||'').trim()).length+' 筆（每店）。請先下載備份。';
   const missingText=rows['鳥久'].filter(w=>!String(w.desc||'').trim()).length;
   const missingPrice=rows['鳥久'].filter(w=>!(Number(w.price)>0)).length;
   status.textContent+=' 注意：介紹文空白 '+missingText+' 筆、整瓶售價空白 '+missingPrice+' 筆；尚待人工補齊。';
   btn.disabled=false;
  }catch(e){status.textContent='匯入檔驗證失敗：'+e.message}
 };
 btn.onclick=async()=>{
  if(!rows)return;
  if(!backed){alert('請先按「下載舊酒單備份」，確認檔案已下載後再進行。');return}
  if(!confirm('這將取代鳥久與隼所有舊酒款，各匯入 3,352 筆；歷史叫貨紀錄不刪除。確定繼續？'))return;
  if(prompt('最後確認：請輸入「替換3352」')!=='替換3352')return;
  btn.disabled=true;file.disabled=true;
  if(typeof window.cloudReplaceWinesExplicitly!=='function'){
   alert('雲端同步模組尚未載入新版，沒有更動酒單。請重新整理後再試。');
   btn.disabled=false;file.disabled=false;
   return;
  }
  const oldWine=localStorage.getItem('wineLabelV1'),oldShared=localStorage.getItem(SHARED_KEY);
  const oldDb=db,oldSharedDb=sharedDB;
  let cloudStarted=false;
  try{
   const fresh={'鳥久':rows['鳥久'].map(w=>({...w})), '隼':rows['隼'].map(w=>({...w}))};
   const products=rows['鳥久'].map((w,i)=>({key:'import:'+String(w.id||i),name:w.name,ml:Number(w.ml),type:w.type||'清酒',suppliers:w.supplier?[String(w.supplier)]:[],stores:{'鳥久':true,'隼':true}}));
   const nextShared={products,quotes:[]};
   status.textContent='正在儲存本機新酒單…';
   // 先寫入後才更新頁面資料，任何寫入失敗都回復原始資料。
   localStorage.setItem('wineLabelV1',JSON.stringify(fresh));
   localStorage.setItem(SHARED_KEY,JSON.stringify(nextShared));
   db=fresh;sharedDB=nextShared;
   let cloud='未同步雲端';
   if(typeof window.cloudReplaceWinesExplicitly==='function'){
    status.textContent='本機已更新。正在上傳並核對兩店雲端酒單…';
    cloudStarted=true;
    const sync=await window.cloudReplaceWinesExplicitly(fresh);
    cloud=sync.message;
    if(sync.state!=='ok')throw Error(cloud+'。本機已套用資料，但雲端可能尚未完成，請勿在其他裝置修改酒單。');
   }else throw Error('目前沒有完整覆蓋的雲端同步功能，請勿在其他裝置編輯酒單');
   const a=db['鳥久'].length,b=db['隼'].length;
   if(a!==3352||b!==3352)throw Error('本機筆數驗證失敗');
   status.textContent='更新完成：鳥久 '+a+' 筆，隼 '+b+' 筆；'+cloud+'。歷史叫貨紀錄保留。';
   alert(status.textContent);
  }catch(e){
   if(!cloudStarted){
    try{if(oldWine===null)localStorage.removeItem('wineLabelV1');else localStorage.setItem('wineLabelV1',oldWine);
        if(oldShared===null)localStorage.removeItem(SHARED_KEY);else localStorage.setItem(SHARED_KEY,oldShared);
        db=oldDb;sharedDB=oldSharedDb;}catch(restoreError){console.error('無法復原本機酒單',restoreError)}
   }
   // 若遠端部分成功，不自動恢復本機舊酒單，以免下次同步把舊資料覆蓋回去。
   status.textContent='匯入未完全成功：'+e.message+'。請保留備份，核對雲端後再操作。';
   alert(status.textContent);
  }finally{file.disabled=false;btn.disabled=false}
 };
 return el;
};
})();