/* V6.57 叫貨品項 Excel 主檔更新：上傳「成本主表＋廠商分類選單資料」，以 Excel 整份取代兩店叫貨品項。
   - 品項以 A 欄「品項代碼」為準；廠商以「廠商分類選單資料」為準
   - 店別使用：該店「使用台」有填，或「叫貨頻率」為 1／2／3（依 Excel 使用說明第 3 點）
   - 更新前自動下載雲端備份；歷史叫貨紀錄保留 */
(function(){
 const STATION={'炒台':'炒','炒':'炒','炸台':'炸','炸':'炸','烤台':'烤','烤':'烤','冷台':'冷','冷':'冷','外場':'備品','備品':'備品','調味':'調味'};
 function download(name,obj){
  const url=URL.createObjectURL(new Blob([JSON.stringify(obj,null,2)],{type:'application/json;charset=utf-8'}));
  const a=document.createElement('a');a.href=url;a.download=name;document.body.append(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),3000);
 }
 const s=v=>String(v??'').trim();
 const esc=v=>String(v??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
 function station(text){
  const parts=s(text).split(/[\s、，,／/]+/).filter(Boolean).map(x=>STATION[x]||x.replace(/台$/,''));
  return [...new Set(parts)].join('、');
 }
 function sheetRows(wb,name,need){
  const ws=wb.Sheets[name];if(!ws)throw Error('找不到工作表「'+name+'」');
  const grid=XLSX.utils.sheet_to_json(ws,{header:1,defval:'',raw:true});
  const head=(grid[0]||[]).map(s);
  for(const h of need)if(!head.includes(h))throw Error('「'+name+'」缺少欄位：'+h);
  return grid.slice(1).filter(r=>r.some(x=>s(x)!=='')).map(r=>Object.fromEntries(head.map((h,i)=>[h,r[i]])));
 }
 function parse(buf){
  const wb=XLSX.read(buf,{type:'array'});
  const vrows=sheetRows(wb,'廠商分類選單資料',['廠商名稱']);
  const irows=sheetRows(wb,'成本主表',['品項代碼','廠商名稱','食材品名','進貨單價','單位','鳥久使用台','隼使用台']);
  const errors=[],vendors=[],vnames=new Set();
  const noteKey=Object.keys(vrows[0]||{}).find(k=>/送貨|注意/.test(k)),freqKey=Object.keys(vrows[0]||{}).find(k=>/叫貨頻率/.test(k));
  for(const v of vrows){
   const name=s(v['廠商名稱']);if(!name)continue;
   if(vnames.has(name)){errors.push('廠商名稱重複：'+name);continue}
   vnames.add(name);vendors.push({name,days:noteKey?s(v[noteKey]):'',note:'',frequency:freqKey?s(v[freqKey]):''});
  }
  const products=[],stores={'鳥久':[],'隼':[]},codes=new Set();
  irows.forEach((r,i)=>{
   const id=s(r['品項代碼']),vendor=s(r['廠商名稱']),name=s(r['食材品名']);
   if(!id&&!name)return;
   if(!id||!name||!vendor){errors.push('第'+(i+2)+'列缺少品項代碼、廠商或品名');return}
   if(codes.has(id)){errors.push('品項代碼重複：'+id);return}
   if(!vnames.has(vendor)){errors.push(id+' 的廠商「'+vendor+'」不在廠商清單');return}
   codes.add(id);
   const price=Number(String(r['進貨單價']).replace(/[,\s]/g,''));
   products.push({id,vendor,name,price:s(r['進貨單價'])!==''&&Number.isFinite(price)?price:0,unit:s(r['單位'])});
   for(const shop of ['鳥久','隼']){
    const st=station(r[shop+'使用台']),freq=s(r[shop+'叫貨頻率']);
    if(!st&&!['1','2','3'].includes(freq))continue;
    stores[shop].push({sourceId:id,vendor,cat:st||'備品',week:s(r[shop+'平日安全庫存']),holiday:s(r[shop+'假日安全庫存']),
     note:s(r[shop+'商品備註']),frequency:freq});
   }
  });
  return {vendors,products,stores,errors};
 }
 window.foodReplacePanel=function(){
  const el=document.createElement('section');el.className='importer';el.style.cssText='border:2px solid #53643c;margin-bottom:18px';
  el.innerHTML='<h2>叫貨品項 Excel 主檔更新（整份取代兩店）</h2><p class="muted">上傳「鳥久隼_叫貨系統_共用品項主檔」Excel（工作表：成本主表、廠商分類選單資料）。以 Excel 的品項代碼與廠商為準，整份取代兩店叫貨品項；Excel 沒有的舊品項會移除，歷史叫貨紀錄保留。某店「使用台」有填、或「叫貨頻率」為 1／2／3，該店就會出現這個品項。更新前會自動下載雲端備份。</p><input type="file" id="foodReplaceFile" accept=".xlsx,.xls"><div id="foodReplaceStatus" class="muted" style="margin:8px 0">尚未選取 Excel</div><button id="foodReplaceGo" type="button" disabled>確認更新兩店叫貨品項</button>';
  const input=el.querySelector('#foodReplaceFile'),status=el.querySelector('#foodReplaceStatus'),go=el.querySelector('#foodReplaceGo');
  let data=null;
  input.onchange=async()=>{
   data=null;go.disabled=true;
   const f=input.files?.[0];if(!f)return;
   status.textContent='讀取中…';
   try{
    if(typeof XLSX==='undefined')throw Error('Excel 讀取元件尚未載入，請確認網路後重新整理');
    data=parse(await f.arrayBuffer());
    if(data.errors.length){status.innerHTML='<span style="color:#a33">Excel 有問題，請修正後重新上傳：<br>'+esc(data.errors.slice(0,8).join('；'))+(data.errors.length>8?'…（共 '+data.errors.length+' 項）':'')+'</span>';data=null;return}
    let cmp='';
    try{
     const snap=typeof window.cloudFoodMasterSnapshot==='function'?await window.cloudFoodMasterSnapshot():null;
     if(snap)cmp='<br>目前雲端：鳥久 '+snap.stores['鳥久'].items.length+' 筆、隼 '+snap.stores['隼'].items.length+' 筆、廠商 '+snap.stores['鳥久'].vendors.length+' 家';
    }catch(e){cmp='<br><span style="color:#a33">無法讀取雲端比對：'+esc(e.message)+'</span>'}
    const stop=shop=>data.stores[shop].filter(x=>x.frequency==='9').length;
    const zero=data.products.filter(p=>!p.price).length,hidden=data.vendors.filter(v=>v.frequency==='9').map(v=>v.name);
    status.innerHTML='<b>'+esc(f.name)+'</b><br>Excel：共用品項 <b>'+data.products.length+'</b> 筆、廠商 <b>'+data.vendors.length+'</b> 家｜鳥久使用 <b>'+data.stores['鳥久'].length+'</b> 筆（頻率9停用 '+stop('鳥久')+'）｜隼使用 <b>'+data.stores['隼'].length+'</b> 筆（頻率9停用 '+stop('隼')+'）｜進價空白或 0 元 '+zero+' 筆<br>廠商選單依叫貨頻率 1→2→3 排序；頻率 9 不顯示（'+hidden.length+' 家：'+esc(hidden.join('、'))+'）'+cmp;
    go.disabled=false;
   }catch(e){data=null;status.innerHTML='<span style="color:#a33">無法讀取：'+esc(e.message)+'</span>'}
  };
  go.onclick=async()=>{
   if(!data)return;
   if(!confirm('確定用這份 Excel 整份取代兩店叫貨品項？\n共用 '+data.products.length+' 筆、廠商 '+data.vendors.length+' 家；鳥久 '+data.stores['鳥久'].length+' 筆、隼 '+data.stores['隼'].length+' 筆。\nExcel 沒有的舊品項會移除，歷史紀錄保留。'))return;
   go.disabled=true;input.disabled=true;
   try{
    if(typeof window.cloudFoodMasterSnapshot!=='function'||typeof window.cloudReplaceFoodExplicitly!=='function')throw Error('雲端同步模組尚未載入，請重新整理');
    status.textContent='下載雲端備份中…';
    const snap=await window.cloudFoodMasterSnapshot();
    download('鳥久隼_叫貨品項_雲端備份_'+new Date().toISOString().slice(0,10)+'.json',snap);
    status.textContent='上傳並逐店核對中，約 10～30 秒，請勿關閉頁面…';
    const r=await window.cloudReplaceFoodExplicitly(data);
    status.textContent=r.message;
    if(r.state==='ok'){
     if(typeof current!=='undefined'&&current){od=getOrder();vendor='';amounts={};drawOrder()}
     alert(r.message);
    }else alert(r.message);
   }catch(e){status.textContent='未完成：'+e.message;alert(status.textContent)}
   finally{go.disabled=false;input.disabled=false}
  };
  return el;
 };
})();
