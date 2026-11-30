const PrintHelper=(()=>{
'use strict';
const cm=72/2.54, standard=[2,2,2.5,2].map(x=>x*cm), narrow=[1.27,1.27,1.27,1.27].map(x=>x*cm), economy=[1,1,1,1].map(x=>x*cm), balanced=[1.5,1.5,1.5,1.5].map(x=>x*cm);
const dims={A4:[21,29.7],A3:[29.7,42],Letter:[21.59,27.94],Legal:[21.59,35.56]};
const fit={horizontalFitToPages:1,verticalFitToPages:0};
function printableSize(o){
 const size=dims[o.paperSize];
 if(!size||!['Portrait','Landscape'].includes(o.orientation))return null;
 const l=o.orientation==='Landscape';
 const width=size[l?1:0]*cm-o.margins[2]-o.margins[3];
 const height=size[l?0:1]*cm-o.margins[0]-o.margins[1];
 return width>0&&height>0?{width,height}:null;
}
function estimate(a,o){
 const size=printableSize(o);
 if(!size||!(a.width>0&&a.height>0))return null;
 const {width:w,height:h}=size;
 const z=o.zoom;if(!z)return null;const s=z.scale>=10?z.scale/100:Math.min(1,z.horizontalFitToPages>0?w*z.horizontalFitToPages/a.width:Infinity,z.verticalFitToPages>0?h*z.verticalFitToPages/a.height:Infinity);
 if(!Number.isFinite(s)||s<=0)return null;
 const repeated=(a.titleHeight||0)*s,first=a.height*s+(a.firstExtra||0)*s;
 if(first>h&&repeated>=h)return null;
 const tall=1+Math.max(0,Math.ceil((first-h)/(h-repeated||1)-1e-9));
 return {utilization:Math.min(100,Math.round(a.width*s/w*100)),scale:Math.floor(s*100),wide:Math.ceil(a.width*s/w-1e-9),tall};
}
function recommend(a,mode='balanced',profile='auto',direction='auto'){
 if(!['preserve','balanced','economy'].includes(mode))throw Error('Mục tiêu không hợp lệ.');
 const profiles=[['current','Lề hiện tại',a.margins],['economy','Tiết kiệm 1 cm',economy],['narrow','Lề hẹp 1,27 cm',narrow],['balanced','Cân đối 1,5 cm',balanced],['normal','Thông thường',standard]];
 if(!['auto',...profiles.map(x=>x[0])].includes(profile))throw Error('Phương án lề không hợp lệ.');
 const make=(orientation,margins,id,label,z=fit)=>{const o={paperSize:'A4',orientation,margins,zoom:z};return {...o,id,label,estimate:estimate(a,o)}};
 const candidates=profiles.flatMap(([id,label,m])=>['Portrait','Landscape'].map(o=>make(o,m,id,label))).filter(x=>x.estimate);
 if(!candidates.length)throw Error('Không đủ kích thước vùng in.');
 const current=estimate(a,a),visible=a.visibleColumns??a.columns;
 const sameMargins=x=>x.margins.every((v,i)=>Math.abs(v-a.margins[i])<0.2);
 const minPages=Math.min(...candidates.map(x=>x.estimate.tall));
 const preference={preserve:{current:1,economy:.3,narrow:.5,balanced:.7,normal:.6},balanced:{current:.55,economy:.65,narrow:.9,balanced:1,normal:.75},economy:{current:.6,economy:1,narrow:.7,balanced:.4,normal:.2}}[mode];
 const weights={preserve:[40,30,20,10],balanced:[40,30,20,10],economy:[45,35,15,5]}[mode];
 function score(x){
   const e=x.estimate;
   const area=(29.7*cm-x.margins[2]-x.margins[3])*(21*cm-x.margins[0]-x.margins[1]);
   const portraitArea=(21*cm-x.margins[2]-x.margins[3])*(29.7*cm-x.margins[0]-x.margins[1]);
   const usable=Math.max(0,Math.min(1,(x.orientation==='Landscape'?area:portraitArea)/(29.7*21*cm*cm)));
   const preserve=mode==='preserve'?(sameMargins(x)?1:0):preference[x.id];
   return weights[0]*Math.min(1,e.scale/100)+weights[1]*Math.min(1,minPages/e.tall)+weights[2]*(mode==='economy'?usable:(usable*.5+preference[x.id]*.5))+weights[3]*preserve;
 }
 for(const x of candidates)x.score=score(x);
 function choose(list){
   if(!list.length)return null;
   const max=Math.max(...list.map(x=>x.estimate.scale));
   // Do not sacrifice substantial readability merely to reduce the number of pages.
   let viable=list.filter(x=>x.estimate.scale>=max-(mode==='economy'?2:3));
   if(mode==='preserve'){const existing=viable.filter(x=>sameMargins(x));if(existing.length)viable=existing;}
   if(mode==='economy'&&viable.some(x=>x.id==='economy')){const eco=viable.filter(x=>x.id==='economy');if(Math.min(...eco.map(x=>x.estimate.tall))<=Math.min(...viable.map(x=>x.estimate.tall)))viable=eco;}
   return viable.sort((x,y)=>y.score-x.score||x.estimate.tall-y.estimate.tall||y.estimate.scale-x.estimate.scale||
      (visible>8?(x.orientation==='Landscape'?0:1):(x.orientation==='Portrait'?0:1))-(visible>8?(y.orientation==='Landscape'?0:1):(y.orientation==='Portrait'?0:1))||y.estimate.utilization-x.estimate.utilization)[0];
 }
 const portrait=choose(candidates.filter(x=>x.orientation==='Portrait')),landscape=choose(candidates.filter(x=>x.orientation==='Landscape'));
 const options=profiles.map(([id])=>choose(candidates.filter(x=>x.id===id))).filter(Boolean);
 const allowed=x=>direction==='auto'||x.orientation===direction;
 let best=profile==='auto'?choose(candidates.filter(allowed)):options.find(x=>x.id===profile);
 if(!portrait||!landscape||!best)throw Error('Không đủ kích thước vùng in.');
 // In automatic modes protect a proven existing A4 one-wide setup from
 // a meaningful regression, but never override an explicitly selected profile.
 if(allowed(a)&&profile==='auto'&&a.paperSize==='A4'&&current&&current.wide===1&&current.scale>=best.estimate.scale&&current.tall<=best.estimate.tall){
   best=make(a.orientation,a.margins,'current','Lề hiện tại',a.zoom);best.score=score(best);
 }
 if(allowed(a)&&profile==='auto'&&a.paperSize==='A4'&&!a.zoom){
   const existing=make(a.orientation,a.margins,'current','Lề hiện tại');
   if(existing.estimate&&existing.estimate.scale>best.estimate.scale&&existing.estimate.tall<=best.estimate.tall){best=existing;best.score=score(best);}
 }
 // A current-margin candidate must not lose readability or increase pages.
 // Compare remaining vertical room at actual (not rounded) print scale.
 let keptMargins=false;
 function capacity(x){
   const l=x.orientation==='Landscape',w=(l?29.7:21)*cm-x.margins[2]-x.margins[3],h=(l?21:29.7)*cm-x.margins[0]-x.margins[1];
   const z=x.zoom,s=z.scale>=10?z.scale/100:Math.min(1,z.horizontalFitToPages>0?w*z.horizontalFitToPages/a.width:Infinity,z.verticalFitToPages>0?h*z.verticalFitToPages/a.height:Infinity);
   return {s,room:h/s};
 }
 if(profile==='auto'&&a.margins.every(m=>Number.isFinite(m)&&m>=0)){
   const b=capacity(best);
   const existing=candidates.filter(x=>allowed(x)&&x.id==='current'&&x.estimate.wide===1&&x.estimate.tall<=best.estimate.tall).filter(x=>{const c=capacity(x);return c.s>=b.s-1e-9&&c.room>b.room+1;}).sort((x,y)=>y.estimate.scale-x.estimate.scale||capacity(y).room-capacity(x).room);
   if(existing.length){best=existing[0];keptMargins=true;}
 }
 if(profile==='auto'&&a.zoom&&best.estimate.tall===2&&best.estimate.wide===1){
   const baseline=best.estimate.scale;
   const alternatives=candidates.filter(x=>allowed(x)&&x.orientation===best.orientation).map(x=>{
     const height=(x.orientation==='Landscape'?21:29.7)*cm-x.margins[0]-x.margins[1];
     const scale=Math.min(x.estimate.scale,Math.floor(100*height/(a.height+(a.firstExtra||0))));
     return make(x.orientation,x.margins,x.id,x.label,{scale});
   }).filter(x=>x.zoom.scale>=Math.max(65,baseline-5)&&x.estimate?.wide===1&&x.estimate.tall===1);
   alternatives.sort((x,y)=>y.zoom.scale-x.zoom.scale||Number(sameMargins(y))-Number(sameMargins(x)));
   if(alternatives.length)best=alternatives[0];
 }
 const reason=keptMargins?'Giữ lề hiện tại: không giảm tỷ lệ, tăng khoảng trống theo chiều dọc.':profile!=='auto'?'Theo phương án lề bạn chọn.':mode==='preserve'?'Ưu tiên giữ lề nếu tỷ lệ gần tương đương.':mode==='economy'?'Ưu tiên diện tích in và số trang, không tự giảm lề dưới 1 cm.':'Cân bằng tỷ lệ, số trang, diện tích in và cấu hình lề.';
 return {portrait,landscape,best,current,options,reason};
}
function plan(a,requested=null,mode='balanced',profile='auto',direction='auto'){
 const rec=recommend(a,mode,profile,direction),b=rec.best;
 const pairs=[['paperSize','Khổ giấy','A4'],['orientation','Hướng giấy',b.orientation],['margins','Lề trên/dưới/trái/phải',b.margins],['area','Vùng in',requested||a.area||a.address],['zoom','Co giãn',b.zoom],['centerHorizontally','Căn giữa ngang',true]];
 return {rec,changes:pairs.filter(([k,_,v])=>(k!=='zoom'||a.zoom!==null)&&(k!=='margins'||v.some((x,i)=>Math.abs(x-a.margins[i])>=0.2))&&JSON.stringify(a[k])!==JSON.stringify(v)).map(([id,label,next])=>({id,label,old:a[id],next}))};
}
function target(a,p,ids){const o={...a};for(const x of p.changes)if(ids.includes(x.id))o[x.id]=x.next;return o;}
function zoom(z){
 if(typeof z==='string'){try{z=JSON.parse(z);}catch(_){return null;}}
 if(!z||typeof z!=='object')return null;
 const num=v=>typeof v==='number'&&Number.isFinite(v)?v:typeof v==='string'&&v.trim()!==''&&Number.isFinite(Number(v))?Number(v):null;
 const s=num(z.scale),h=num(z.horizontalFitToPages),v=num(z.verticalFitToPages);
 if(s!==null&&s>=10&&s<=400)return {scale:s};
 if((h!==null&&h>0||v!==null&&v>0)&&(h===null||Number.isInteger(h)&&h>=0)&&(v===null||Number.isInteger(v)&&v>=0))return {horizontalFitToPages:h??0,verticalFitToPages:v??0};
 return null;
}
async function read(c){
 const ws=c.workbook.worksheets.getActiveWorksheet(),p=ws.pageLayout;ws.load('id,name');p.load('paperSize,orientation,topMargin,bottomMargin,leftMargin,rightMargin,zoom,centerHorizontally,centerVertically');
 const pa=p.getPrintAreaOrNullObject();pa.load('address,areaCount');await c.sync();let area=null,range;
 if(!pa.isNullObject){if(pa.areaCount!==1)throw Error('Nhiều vùng in riêng biệt: dùng thiết lập thủ công.');area=pa.address;const areas=pa.areas;areas.load('items');await c.sync();range=areas.items[0];}
 else range=ws.getUsedRangeOrNullObject(true);
 range.load('address,width,height,columnCount,rowCount');await c.sync();if(range.isNullObject||!(range.width>0&&range.height>0))throw Error('Không có vùng dữ liệu in hợp lệ.');
 const a={id:ws.id,name:ws.name,area,address:range.address,width:range.width,height:range.height,columns:range.columnCount,rows:range.rowCount,paperSize:p.paperSize,orientation:p.orientation,margins:[p.topMargin,p.bottomMargin,p.leftMargin,p.rightMargin],zoom:zoom(p.zoom),centerHorizontally:p.centerHorizontally,centerVertically:p.centerVertically};
 if(!a.id||!a.margins.every(Number.isFinite))throw Error('Thiếu thông số in.');return {ws,a,range};
}
function queue(p,o,ids){
 for(const k of ids){if(k==='margins'){[p.topMargin,p.bottomMargin,p.leftMargin,p.rightMargin]=o.margins;}else if(k==='area'){p.setPrintArea(o.area||'');}else p[k]=o[k];}
}
let undo=null;
const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
function normalizeAddress(value){
 const s=String(value||'').trim().toUpperCase().replace(/\$/g,'');
 const m=/^([A-Z]{1,3})([1-9]\d{0,6})(?::([A-Z]{1,3})([1-9]\d{0,6}))?$/.exec(s);
 if(!m)throw Error('Nhập một vùng ô trên sheet hiện tại, ví dụ A1:P50.');
 const col=x=>[...x].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
 const c1=col(m[1]),c2=col(m[3]||m[1]),r1=Number(m[2]),r2=Number(m[4]||m[2]);
 if(c1>16384||c2>16384||r1>1048576||r2>1048576||c2<c1||r2<r1)throw Error('Vùng in không hợp lệ hoặc vượt giới hạn Excel.');
 return s;
}
function joinAddress(from,to){
 const cell=v=>String(v??'').trim().toUpperCase().replace(/\$/g,'');
 const a=cell(from),b=cell(to);
 if(!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(a)||!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(b))throw Error('Nhập đủ hai địa chỉ ô, ví dụ A1 và P51.');
 return normalizeAddress(a===b?a:a+':'+b);
}
function splitAddress(address){
 const s=normalizeAddress(String(address).split('!').pop());
 const [from,to=from]=s.split(':');return {from,to};
}
// Count visible columns using columnHidden, not cell content. Bound Office requests.
async function visibleCount(c,range,total){
 if(total>512)return null;
 try{
   const cols=[];for(let i=0;i<total;i++){const x=range.getColumn(i);x.load('columnHidden');cols.push(x);}
   await c.sync();return cols.every(x=>typeof x.columnHidden==='boolean')?cols.filter(x=>!x.columnHidden).length:null;
 }catch(_){return null;}
}
function bounds(r){return {row:r.rowIndex,col:r.columnIndex,bottom:r.rowIndex+r.rowCount,right:r.columnIndex+r.columnCount};}
function cutsMerge(r,m){return m.row<r.bottom&&m.bottom>r.row&&m.col<r.right&&m.right>r.col&&(m.row<r.row||m.col<r.col||m.bottom>r.bottom||m.right>r.right);}
async function mergeWarnings(c,range){
 // getMergedAreas may fail for >512 areas or unsupported hosts. Never claim no cut if unavailable.
 try{
   if(typeof range.getMergedAreasOrNullObject!=='function')return null;
   range.load('rowIndex,columnIndex,rowCount,columnCount');
   const merged=range.getMergedAreasOrNullObject();merged.load('areaCount');await c.sync();
   if(merged.isNullObject)return [];
   const areas=merged.areas;areas.load('items/address,items/rowIndex,items/columnIndex,items/rowCount,items/columnCount');await c.sync();
   return areas.items.filter(x=>cutsMerge(bounds(range),bounds(x))).map(x=>x.address).sort();
 }catch(_){return null;}
}

// Page reduction is deliberately opt-in; geometry is an estimate, never a print-preview result.
async function analyze(c,manual=null,mode='balanced',profile='auto',areaMode=null,direction='auto'){
 const {ws,a,range}=await read(c);
 areaMode=areaMode||(manual!==null?'manual':a.area?'keep':'auto');
 if(!['keep','auto','manual','selection'].includes(areaMode)||areaMode==='keep'&&!a.area)throw Error('Chế độ vùng in không hợp lệ.');
 let chosen=a,selected=range,requested=null;
 if(areaMode==='manual'||areaMode==='selection'||(areaMode==='auto'&&a.area)){
   if(areaMode==='manual'){requested=normalizeAddress(manual);selected=ws.getRange(requested);}
   else if(areaMode==='selection'){try{selected=c.workbook.getSelectedRange();}catch(_){throw Error('Hãy chọn một vùng hình chữ nhật liên tục trên sheet.');}}
   else selected=ws.getUsedRangeOrNullObject(true);
   selected.load('address,width,height,columnCount,rowCount');try{await c.sync();}catch(e){if(areaMode==='selection')throw Error('Không đọc được vùng đang chọn. Hãy chọn một vùng hình chữ nhật liên tục.');throw e;}
   if(areaMode==='selection')splitAddress(selected.address);
   if(selected.isNullObject||!(selected.width>0&&selected.height>0))throw Error('Vùng in không có kích thước hiển thị.');
   chosen={...a,address:selected.address,width:selected.width,height:selected.height,columns:selected.columnCount,rows:selected.rowCount};
 }
 if(ws.pageLayout.getPrintTitleRowsOrNullObject){
   const titles=ws.pageLayout.getPrintTitleRowsOrNullObject();
   titles.load('height,rowIndex,rowCount');selected.load('rowIndex');await c.sync();
   if(!titles.isNullObject){
     const start=Math.max(titles.rowIndex,selected.rowIndex);
     const end=Math.min(titles.rowIndex+titles.rowCount,selected.rowIndex+chosen.rows);
     let overlap=0;
     if(end>start){const part=ws.getRangeByIndexes(start,0,end-start,1);part.load('height');await c.sync();overlap=part.height;}
     chosen={...chosen,titleHeight:titles.height,firstExtra:Math.max(0,titles.height-overlap)};
   }
 }
 chosen={...chosen,visibleColumns:await visibleCount(c,selected,chosen.columns)};
 const warnings=['manual','selection'].includes(areaMode)?await mergeWarnings(c,selected):[];
 const proposedArea=areaMode==='keep'||(a.area&&chosen.address===a.address)?null:chosen.address;
 return {a:chosen,p:plan(chosen,proposedArea,mode,profile,direction),baseline:a,manual:requested,warnings,mode,profile,direction,areaMode,proposedArea};
}
async function apply(c,analysis,ids){
 const {ws,a}=await read(c);if(!same(a,analysis.baseline||analysis.a))throw Error('Sheet hoặc bố cục đã thay đổi. Hãy phân tích lại.');
 const fresh=await analyze(c,analysis.manual??null,analysis.mode,analysis.profile,analysis.areaMode,analysis.direction);if(!same(fresh.a,analysis.a)||!same(fresh.baseline,a)||!same(fresh.warnings,analysis.warnings))throw Error('Kích thước vùng in đã thay đổi. Hãy phân tích lại.');
 const p=fresh.p,selected=p.changes.filter(x=>ids.includes(x.id)).map(x=>x.id);
 if(fresh.p.changes.some(x=>x.id==='area')&&fresh.a.address!==a.address&&!selected.includes('area'))throw Error('Cần chọn thay đổi vùng in hoặc phân tích lại với vùng hiện tại.');
 if(!selected.length)return 'Không có thay đổi được chọn.';
 const expected=target(a,p,selected);
 undo={before:a,ids:selected,after:null};
 try{
   queue(ws.pageLayout,expected,selected);await c.sync();undo.after=(await read(c)).a;
 }catch(e){throw Error('Có thể một phần thiết lập in đã thay đổi; kiểm tra Ctrl+P. '+e.message);}
 const actual=undo.after,matches=selected.filter(k=>k==='area'?actual.area!==null&&actual.address===fresh.a.address:k==='margins'?actual.margins.every((v,i)=>Math.abs(v-expected.margins[i])<0.2):same(actual[k],expected[k])).length;
 return (matches===selected.length?'':'Một số thiết lập chưa khớp. ')+describe({...actual,titleHeight:fresh.a.titleHeight,firstExtra:fresh.a.firstExtra});
}
function describe(a){
 const e=estimate(a,a);
 return a.address.split('!').pop()+' · '+a.paperSize+' '+(a.orientation==='Landscape'?'ngang':'dọc')+(e?' · '+e.scale+'% · dự kiến '+(e.wide*e.tall)+' trang':' · chưa ước tính được số trang');
}
async function restore(c,confirm){
 if(!undo?.after)throw Error('Không có bản khôi phục đã xác minh trong phiên này.');
 const s=undo,{a}=await read(c);if(!same(a,s.after))throw Error('Sheet hoặc thiết lập đã thay đổi sau tối ưu; không ghi đè.');
 if(!await confirm('Khôi phục '+s.ids.length+' nhóm thiết lập in trên '+a.name+'?'))return 'Đã huỷ.';
 const fresh=await read(c);if(!same(fresh.a,s.after))throw Error('Thiết lập đã thay đổi.');
 queue(fresh.ws.pageLayout,s.before,s.ids);await c.sync();const check=(await read(c)).a;
 if(!same(check,s.before))throw Error('Đã gửi lệnh khôi phục nhưng kết quả chưa khớp hoàn toàn. Kiểm tra Ctrl+P.');
 undo=null;return 'Đã khôi phục thiết lập in.';
}
return {printableSize,estimate,recommend,plan,target,analyze,apply,restore,describe,zoom,normalizeAddress,joinAddress,splitAddress,cutsMerge};
})();
