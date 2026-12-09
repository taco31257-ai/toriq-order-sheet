/* 2026-12-09 增量匯入：只新增 331 筆、不覆蓋 3352 筆舊酒單。 */
(function(){
function saveJson(filename,data){
 const url=URL.createObjectURL(new Blob([JSON.stringify(data,null,2)],{type:'application/json'}));
 const a=document.createElement('a');a.href=url;a.download=filename;document.body.append(a);a.click();a.remove();
 setTimeout(()=>URL.revokeObjectURL(url),1500);
}
function verify(data){
 if(data?.format!=='toriq-wine-additions-v1'||data.expectedNewCount!==331||data.baselineCount!==3352||!Array.isArray(data.items)||data.items.length!==331)
  throw Error('請使用 2026-12-09 新增331筆專用 JSON，不要使用全量替換檔');
 const ids=new Set();
 for(let i=0;i<data.items.length;i++){
  const x=data.items[i];
  if(!x||!String(x.id||'').trim()||!String(x.name||'').trim()||!(Number(x.ml)>0)||!(Number(x.cost)>0)||!String(x.desc||'').trim())
   throw Error('第'+(i+1)+'筆欠缺必要欄位（ID、酒名、容量、進價或介紹文）');
  if(ids.has(String(x.id)))throw Error('新酒款 ID 重複：'+x.id);
  ids.add(String(x.id));
 }
 return data.items;
}
window.wineIncrementPanel=function(){
 const el=document.createElement('section');el.className='importer';el.style.cssText='border:2px solid #53643c;margin-top:14px';
 el.innerHTML='<h2>2026/12/09｜新增酒款 331 筆（不清空舊酒單）</h2><p class="muted">保留原有 3,352 筆酒款、價格、介紹與叫貨紀錄。這次只新增 331 筆，兩店同時啟用。舊有 33 筆調價本次不套用。</p><button type="button" id="wineIncrBackup" class="alt">① 下載兩店雲端酒單備份</button><p id="wineIncrBackupStatus" class="muted">尚未備份</p><label>② 選擇新增 331 筆的 JSON 檔案</label><input id="wineIncrFile" type="file" accept=".json,application/json"><p id="wineIncrStatus" class="muted" role="status">尚未選取檔案</p><button type="button" id="wineIncrApply" disabled>③ 新增酒款至鳥久與隼（保留舊酒款）</button>';
 const backupBtn=el.querySelector('#wineIncrBackup'),bk=el.querySelector('#wineIncrBackupStatus');
 const upload=el.querySelector('#wineIncrFile'),msg=el.querySelector('#wineIncrStatus'),apply=el.querySelector('#wineIncrApply');
 let fresh=null,snapshot=null;
 backupBtn.onclick=async()=>{
  backupBtn.disabled=true;bk.textContent='正在讀取兩店雲端酒款…';
  try{
   if(typeof window.cloudWineIncrementSnapshot!=='function')throw Error('新版同步模組未載入，請重新整理');
   snapshot=await window.cloudWineIncrementSnapshot();
   const counts=['鳥久','隼'].map(s=>s+' '+snapshot.wines[s].length+' 筆');
   saveJson('鳥久隼_新增前雲端酒款備份_'+new Date().toISOString().slice(0,10)+'.json',snapshot);
   bk.textContent='已下載雲端備份：'+counts.join('、')+'。請確認檔案已保存。';
  }catch(e){snapshot=null;bk.textContent='備份失敗：'+e.message}
  finally{backupBtn.disabled=false}
 };
 upload.onchange=async()=>{
  apply.disabled=true;fresh=null;
  try{
   if(!upload.files?.[0])return;
   fresh=verify(JSON.parse(await upload.files[0].text()));
   msg.textContent='驗證通過：331 筆新酒款；兩店全部上架；原有 3352 筆保留。';
   apply.disabled=false;
  }catch(e){msg.textContent='檔案錯誤：'+e.message}
 };
 apply.onclick=async()=>{
  if(!fresh||!snapshot){alert('請先成功下載雲端備份，再匯入。');return}
  if(snapshot.wines['鳥久'].length!==3352||snapshot.wines['隼'].length!==3352){
    alert('雲端並非兩店各3352筆。請先核對雲端資料，本次停止新增以免資料重複。');return;
  }
  if(!confirm('確定只新增331筆至鳥久、隼，保留原有全部3352筆及叫貨紀錄？'))return;
  apply.disabled=true;upload.disabled=true;msg.textContent='正在寫入雲端並核對新舊資料…';
  try{
   const out=await window.cloudAppendWineItems(fresh);
   msg.textContent=out.message;
   if(out.state==='ok')alert('新增完成：'+out.message);
   else alert('匯入未全部完成：'+out.message);
  }catch(e){msg.textContent='匯入失敗：'+e.message;alert(msg.textContent)}
  finally{apply.disabled=false;upload.disabled=false}
 };
 return el;
};
})();