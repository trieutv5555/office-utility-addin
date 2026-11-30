const PageSetup=(()=>{
'use strict';
const margins=['topMargin','bottomMargin','leftMargin','rightMargin'];
const flags=['centerHorizontally','centerVertically','printGridlines','printHeadings','blackAndWhite'];
const props=['paperSize','orientation',...margins,'zoom',...flags,'printOrder'];
const hfKeys=['leftHeader','centerHeader','rightHeader','leftFooter','centerFooter','rightFooter'];
const ranges=['area','titleRows','titleColumns','headerFooter'];
const eq=(a,b)=>typeof a==='number'&&typeof b==='number'?Math.abs(a-b)<.3:JSON.stringify(a)===JSON.stringify(b);
const same=(a,b,keys)=>keys.every(k=>eq(a[k],b[k]));
const sheetKey=['id','name'];
let undo=null,batchUndo=null;
function local(address){return String(address).split('!').pop().replace(/\$/g,'').toUpperCase();}
function titleColumnsAddress(v){
 const m=/^\$?([A-Z]{1,3})(?:\s*:\s*\$?([A-Z]{1,3}))?$/.exec(String(v??'').trim().toUpperCase());
 if(!m)throw Error('Nhập cột tiêu đề, ví dụ A hoặc A:B.');
 const n=s=>[...s].reduce((a,c)=>a*26+c.charCodeAt(0)-64,0);
 if(n(m[1])>16384||n(m[2]||m[1])>16384||n(m[1])>n(m[2]||m[1]))throw Error('Cột tiêu đề không hợp lệ.');
 return m[1]+':'+(m[2]||m[1]);
}
function column(n){let s='';for(n++;n>0;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;}
function titleValue(r,kind){if(r.isNullObject)return null;return kind==='titleRows'?String(r.rowIndex+1)+':'+String(r.rowIndex+r.rowCount):column(r.columnIndex)+':'+column(r.columnIndex+r.columnCount-1);}
function validSnapshot(s){return s.id&&typeof s.paperSize==='string'&&['Portrait','Landscape'].includes(s.orientation)&&margins.every(k=>Number.isFinite(s[k])&&s[k]>=0)&&flags.every(k=>typeof s[k]==='boolean')&&['DownThenOver','OverThenDown'].includes(s.printOrder);}
async function readExcel(c,ws=c.workbook.worksheets.getActiveWorksheet()){
 const p=ws.pageLayout;ws.load('id,name');p.load(props.join(','));
 const area=p.getPrintAreaOrNullObject(),r=p.getPrintTitleRowsOrNullObject(),cl=p.getPrintTitleColumnsOrNullObject();
 area.load('areaCount');r.load('rowIndex,rowCount');cl.load('columnIndex,columnCount');const hf=p.headersFooters;if(hf){hf.load('state');hf.defaultForAllPages.load(hfKeys.join(','));}await c.sync();
 let addresses=null;
 if(!area.isNullObject){const ar=area.areas;ar.load('items/address');await c.sync();addresses=ar.items.map(x=>local(x.address)).sort();if(!addresses.length)throw Error('Không đọc được vùng in hiện tại.');}
 const s={id:ws.id,name:ws.name,...Object.fromEntries(props.map(k=>[k,p[k]])),zoom:PrintHelper.zoom(p.zoom),area:addresses,titleRows:titleValue(r,'titleRows'),titleColumns:titleValue(cl,'titleColumns'),headerFooter:hf?{state:hf.state,...Object.fromEntries(hfKeys.map(k=>[k,hf.defaultForAllPages[k]]))}:null};
 if(!validSnapshot(s))throw Error('Không đọc được đầy đủ thiết lập in.');return {ws,p,s};
}
function titleTarget(mode,value,kind){
 if(mode==='keep'||!mode)return undefined;if(mode==='clear')return null;if(mode!=='set')throw Error('Chế độ tiêu đề không hợp lệ.');
 const v=kind==='titleRows'?PrintTools.titleRowsAddress(value):titleColumnsAddress(value);
 if(!v)throw Error('Nhập địa chỉ tiêu đề hoặc chọn Giữ nguyên.');return v.replace(/\$/g,'');
}
function targetExcel(before,o,area){
 const next={...before};
 if(o.paper!=='keep'){if(!['A4','A3','A5','Letter','Legal'].includes(o.paper))throw Error('Khổ giấy không hợp lệ.');next.paperSize=o.paper;}
 if(o.orientation!=='keep'){if(!['Portrait','Landscape'].includes(o.orientation))throw Error('Hướng giấy không hợp lệ.');next.orientation=o.orientation;}
 if(o.marginPreset!=='keep')Object.assign(next,PrintTools.marginPoints(o.margins));
 let z=null;
 if(o.zoom==='pages'){const parse=v=>{if(!/^\d+$/.test(String(v).trim())||Number(v)>999)throw Error('Số trang từ 0 đến 999; 0 là tự do.');return Number(v);};const w=parse(o.pagesWide),h=parse(o.pagesTall);if(!w&&!h)throw Error('Cần giới hạn ít nhất một chiều.');z={horizontalFitToPages:w,verticalFitToPages:h};}
 else z=PrintTools.zoomOptions(o.zoom,o.scale);
 if(z){if(!before.zoom)throw Error('Không đọc được Scale ban đầu; chọn Giữ nguyên để bảo đảm khôi phục.');next.zoom=z;}
 for(const k of flags)if(typeof o[k]==='boolean')next[k]=o[k];
 if(o.printOrder&&o.printOrder!=='keep'){if(!['DownThenOver','OverThenDown'].includes(o.printOrder))throw Error('Thứ tự in không hợp lệ.');next.printOrder=o.printOrder;}
 if(area!==undefined)next.area=area;
 for(const k of ['titleRows','titleColumns']){const v=titleTarget(o[k+'Mode'],o[k],k);if(v!==undefined)next[k]=v;}
 if(o.hfMode==='set'){const hf=before.headerFooter,k=o.hfField;if(!hf||hf.state!=='Default'||!hfKeys.includes(k)||typeof hf[k]!=='string')throw Error('Chỉ sửa đầu/chân trang dạng mặc định, không sửa cấu hình trang đầu/chẵn/lẻ riêng.');if(/&(?:G|\[Picture\])/i.test(hf[k]))throw Error('Vị trí có ảnh; giữ nguyên để bảo vệ ảnh.');const text=String(o.hfText??'');if(text.length>200||/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(text)||/&(?:G|\[Picture\])/i.test(text))throw Error('Nội dung đầu/chân trang không hợp lệ.');next.headerFooter={...hf,[k]:text};}
 return next;
}
function queue(p,s,keys,previous=null){
 for(const k of props)if(keys.includes(k))p[k]=s[k];
 if(keys.includes('area'))p.setPrintArea(s.area?s.area.join(','):'');
 if(keys.includes('titleRows'))p.setPrintTitleRows(s.titleRows||'');
 if(keys.includes('titleColumns'))p.setPrintTitleColumns(s.titleColumns||'');
 if(keys.includes('headerFooter')){const hf=p.headersFooters.defaultForAllPages;for(const k of hfKeys){if(typeof s.headerFooter[k]!=='string')throw Error('Không đọc được đầu/chân trang.');if(!previous||!eq(previous.headerFooter?.[k],s.headerFooter[k]))hf[k]=s.headerFooter[k];}}
}
const all=[...props,...ranges];
async function applyExcel(c,o,confirm,loaded){
 const {ws,p,s:before}=await readExcel(c);
 if(loaded&&!same(before,loaded,[...sheetKey,...all]))throw Error('Sheet hoặc thiết lập đã thay đổi. Bấm Đọc thiết lập hiện tại.');
 let area;
 if(o.area==='clear')area=null;
 else if(o.area==='manual'||o.area==='used'||o.area==='selection'){
   let range;
   if(o.area==='manual'){if(!o.areaAddress)throw Error('Nhập đủ hai địa chỉ ô hoặc chọn Giữ nguyên.');range=ws.getRange(PrintHelper.normalizeAddress(o.areaAddress));}
   else range=o.area==='used'?ws.getUsedRangeOrNullObject(true):c.workbook.getSelectedRange();
   range.load('address');await c.sync();if(range.isNullObject)throw Error('Không có vùng in hợp lệ.');
   area=[PrintHelper.normalizeAddress(local(range.address))];
 }else if(o.area!=='keep')throw Error('Vùng in không hợp lệ.');
 const next=targetExcel(before,o,area),keys=all.filter(k=>!eq(before[k],next[k]));
 if(!keys.length)return {message:'Không có thay đổi.',state:before};
 if(!await confirm('Áp dụng '+keys.length+' thông số in cho '+before.name+'? Không sửa dữ liệu hoặc kích thước hàng/cột.'))return {message:'Đã hủy.',state:before};
 const fresh=await readExcel(c);if(!same(before,fresh.s,[...sheetKey,...all]))throw Error('Thiết lập đã thay đổi. Đọc lại trước khi áp dụng.');
 let after;
 try{
   queue(fresh.p,next,keys,before);await c.sync();after=(await readExcel(c)).s;
   if(!same(after,before,sheetKey)||!same(after,next,all))throw Error('Thiết lập đọc lại chưa khớp.');
 }catch(e){
   try{const current=await readExcel(c);if(!same(current.s,before,sheetKey))throw Error('Sheet khác');const changed=all.filter(k=>!eq(current.s[k],before[k]));if(changed.includes('zoom')&&!before.zoom)throw Error('Scale cũ không xác định');queue(current.p,before,changed,current.s);await c.sync();const restored=(await readExcel(c)).s;if(!same(restored,before,[...sheetKey,...all]))throw Error('Chưa khớp');}
   catch(_){throw Error('Áp dụng lỗi; chưa xác minh được khôi phục. Kiểm tra Ctrl+P trước khi lưu. '+e.message);}
   throw Error('Áp dụng lỗi; đã khôi phục thiết lập trước đó. '+e.message);
 }
 batchUndo=null;undo={before,after,keys};return {message:'Đã xác minh '+keys.length+' thông số. Kiểm tra Ctrl+P.',state:after};
}
async function restoreExcel(c,confirm){
 if(batchUndo)return restoreBatch(c,confirm);
 if(!undo)throw Error('Chưa có lần áp dụng để khôi phục trong phiên.');
 const u=undo;let current=await readExcel(c);
 if(!same(current.s,u.after,[...sheetKey,...all]))throw Error('Sheet hoặc thiết lập đã thay đổi sau khi áp dụng; không ghi đè.');
 if(!await confirm('Khôi phục thiết lập in trước đó của '+u.before.name+'?'))return {message:'Đã hủy.',state:current.s};
 current=await readExcel(c);if(!same(current.s,u.after,[...sheetKey,...all]))throw Error('Thiết lập đã thay đổi.');
 try{queue(current.p,u.before,u.keys,current.s);await c.sync();const restored=(await readExcel(c)).s;if(!same(restored,u.before,[...sheetKey,...all]))throw Error('Kết quả chưa khớp.');undo=null;return {message:'Đã xác minh khôi phục thiết lập in.',state:restored};}
 catch(e){throw Error('Chưa xác minh được khôi phục. Kiểm tra Ctrl+P. '+e.message);}
}

async function listSheets(c){
 const collection=c.workbook.worksheets;collection.load('items/id,items/name,items/visibility');await c.sync();
 return collection.items.map(ws=>({id:ws.id,name:ws.name,visibility:ws.visibility}));
}
async function resolveTargets(c,scope,ids,expectedList){
 const list=await listSheets(c);
 const visible=list.filter(x=>x.visibility==='Visible');
 if(!['selected','all'].includes(scope))throw Error('Phạm vi nhiều sheet không hợp lệ.');
 const requested=scope==='all'?visible.map(x=>x.id):[...new Set(ids||[])];
 if(scope==='all'&&expectedList&&JSON.stringify(visible.map(x=>x.id).sort())!==JSON.stringify(expectedList.slice().sort()))throw Error('Danh sách sheet đã thay đổi. Đọc lại thiết lập.');
 if(!requested.length)throw Error('Chọn ít nhất một sheet.');
 if(requested.length>100)throw Error('Mỗi lần áp dụng tối đa 100 sheet.');
 if(requested.some(id=>!visible.some(x=>x.id===id)))throw Error('Có sheet đã bị ẩn hoặc xóa. Đọc lại danh sách.');
 return visible.filter(x=>requested.includes(x.id));
}
async function readTarget(c,item){
 const ws=c.workbook.worksheets.getItem(item.id);ws.load('visibility');const data=await readExcel(c,ws);
 if(ws.visibility!=='Visible'||data.s.id!==item.id||data.s.name!==item.name)throw Error('Sheet '+item.name+' đã thay đổi hoặc bị ẩn.');
 return data;
}
async function batchArea(c,ws,o){
 if(o.area==='keep')return undefined;
 if(o.area==='clear')return null;
 if(o.area==='selection')throw Error('Vùng đang chọn chỉ dùng cho sheet hiện tại.');
 if(o.area==='manual'){if(!o.areaAddress)throw Error('Nhập đủ địa chỉ vùng in.');return [PrintHelper.normalizeAddress(o.areaAddress)];}
 if(o.area==='used'){const range=ws.getUsedRangeOrNullObject(true);range.load('address');await c.sync();if(range.isNullObject)throw Error('Sheet không có dữ liệu: '+ws.name+'. Chọn giữ vùng in hoặc bỏ sheet này.');return [PrintHelper.normalizeAddress(local(range.address))];}
 throw Error('Vùng in không hợp lệ.');
}
function batchOptions(o){const next={...o};if(!o.batchAdvanced)next.hfMode='keep';if(!o.batchAdvanced)for(const k of ['printGridlines','printHeadings','blackAndWhite','printOrder'])delete next[k];return next;}
const fullKeys=[...sheetKey,...all];
async function rollbackBatch(c,attempted,restoreTo='before'){
 const failures=[];
 for(const item of attempted.slice().reverse()){
   try{
     const current=await readTarget(c,item.before),target=item[restoreTo];
     const keys=all.filter(k=>!eq(current.s[k],target[k]));
     if(keys.includes('zoom')&&!target.zoom)throw Error('Scale không xác định.');
     queue(current.p,target,keys,current.s);await c.sync();
     const check=await readTarget(c,item.before);if(!same(check.s,target,fullKeys))throw Error('Chưa khớp.');
   }catch(e){failures.push(item.before.name);}
 }
 return failures;
}
async function applyBatch(c,o,confirm,loaded,scope,ids,expectedList){
 const source=(await readExcel(c)).s;if(!loaded||!same(source,loaded,fullKeys))throw Error('Sheet nguồn hoặc thiết lập đã đổi. Đọc lại trước khi áp dụng.');
 const targets=await resolveTargets(c,scope,ids,expectedList),options=batchOptions(o),plans=[];
 for(const item of targets){
   const data=await readTarget(c,item),before=data.s;
   const area=await batchArea(c,data.ws,options),next=targetExcel(before,options,area);
   const keys=all.filter(k=>!eq(before[k],next[k]));
   plans.push({before,next,keys});
 }
 const changed=plans.filter(x=>x.keys.length);
 if(!changed.length)return {message:'Không có thay đổi trên '+targets.length+' sheet.',state:source};
 const names=changed.map(x=>x.before.name).join(', ');
 const areaNote=options.area==='keep'?'Giữ vùng in riêng của từng sheet.':options.area==='used'?'Tự xác định vùng có dữ liệu riêng mỗi sheet.':options.area==='manual'?'Dùng cùng địa chỉ vùng in '+options.areaAddress+' cho tất cả sheet đã chọn.': 'Xóa vùng in của các sheet đã chọn.';
 if(!await confirm('Áp dụng cho '+changed.length+'/'+targets.length+' sheet: '+names+'. '+areaNote+' Không sửa dữ liệu hoặc kích thước hàng/cột.'))return {message:'Đã hủy.',state:source};
 const refreshed=await resolveTargets(c,scope,ids,expectedList);
 if(JSON.stringify(refreshed)!==JSON.stringify(targets))throw Error('Danh sách sheet đã thay đổi.');
 if(!same((await readExcel(c)).s,source,fullKeys))throw Error('Sheet nguồn đã thay đổi.');
 for(const item of plans){
   const fresh=await readTarget(c,item.before);
   if(!same(fresh.s,item.before,fullKeys))throw Error('Thiết lập đã thay đổi: '+item.before.name+'.');
   if(options.area==='used'&&!eq(await batchArea(c,fresh.ws,options),item.next.area))throw Error('Vùng dữ liệu đã đổi: '+item.before.name+'.');
 }
 const attempted=[];
 try{
   for(const item of changed){
     const fresh=await readTarget(c,item.before);
     if(!same(fresh.s,item.before,fullKeys))throw Error('Thiết lập đã đổi: '+item.before.name);
     attempted.push(item);queue(fresh.p,item.next,item.keys,fresh.s);await c.sync();
     item.after=(await readTarget(c,item.before)).s;
     if(!same(item.after,item.next,fullKeys))throw Error('Thiết lập chưa khớp: '+item.before.name);
   }
 }catch(e){
   const failed=await rollbackBatch(c,attempted);
   if(failed.length)throw Error('Chưa xác minh được khôi phục: '+failed.join(', ')+'. Kiểm tra trước khi lưu. '+e.message);
   throw Error('Áp dụng lỗi; đã khôi phục '+attempted.length+' sheet đã thao tác. '+e.message);
 }
 undo=null;batchUndo=changed;
 return {message:'Đã xác minh '+changed.length+'/'+targets.length+' sheet; '+(targets.length-changed.length)+' sheet không cần đổi. Kiểm tra Ctrl+P.',state:(await readExcel(c)).s};
}
async function restoreBatch(c,confirm){
 const saved=batchUndo;
 if(!saved)throw Error('Chưa có thiết lập để khôi phục.');
 for(const item of saved){const current=await readTarget(c,item.before);if(!same(current.s,item.after,fullKeys))throw Error('Sheet '+item.before.name+' đã thay đổi sau áp dụng; không ghi đè.');}
 if(!await confirm('Khôi phục thiết lập in của '+saved.length+' sheet: '+saved.map(x=>x.before.name).join(', ')+'?'))return {message:'Đã hủy.',state:(await readExcel(c)).s};
 for(const item of saved){const current=await readTarget(c,item.before);if(!same(current.s,item.after,fullKeys))throw Error('Thiết lập đã thay đổi: '+item.before.name);}
 const attempted=[];
 try{
   for(const item of saved){
     const current=await readTarget(c,item.before);
     if(!same(current.s,item.after,fullKeys))throw Error('Thiết lập đã thay đổi: '+item.before.name);
     attempted.push(item);queue(current.p,item.before,item.keys,current.s);await c.sync();
     if(!same((await readTarget(c,item.before)).s,item.before,fullKeys))throw Error('Chưa khớp: '+item.before.name);
   }
 }catch(e){
   const failures=await rollbackBatch(c,attempted,'after');
   throw Error((failures.length?'Khôi phục chưa xác minh: '+failures.join(', '):'Khôi phục lỗi; đã trả các sheet về trạng thái sau áp dụng')+'. '+e.message);
 }
 batchUndo=null;return {message:'Đã khôi phục '+saved.length+' sheet.',state:(await readExcel(c)).s};
}

return {readExcel,applyExcel,restoreExcel,titleColumnsAddress,targetExcel,listSheets,applyBatch};
})();