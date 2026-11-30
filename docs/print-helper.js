const PrintHelper=(()=>{
'use strict';
const cm=72/2.54, standard=[2,2,2.5,2].map(x=>x*cm), narrow=[1.27,1.27,1.27,1.27].map(x=>x*cm), economy=[1,1,1,1].map(x=>x*cm), balanced=[1.5,1.5,1.5,1.5].map(x=>x*cm);
const dims={A4:[21,29.7],A3:[29.7,42],Letter:[21.59,27.94],Legal:[21.59,35.56]};
const fit={horizontalFitToPages:1,verticalFitToPages:0};
function estimate(a,o){
 const size=dims[o.paperSize];if(!size||!['Portrait','Landscape'].includes(o.orientation))return null;
 const l=o.orientation==='Landscape',w=size[l?1:0]*cm-o.margins[2]-o.margins[3],h=size[l?0:1]*cm-o.margins[0]-o.margins[1];
 if(!(w>0&&h>0&&a.width>0&&a.height>0))return null;
 const z=o.zoom;if(!z)return null;const s=z.scale>=10?z.scale/100:Math.min(1,z.horizontalFitToPages>0?w*z.horizontalFitToPages/a.width:Infinity,z.verticalFitToPages>0?h*z.verticalFitToPages/a.height:Infinity);
 if(!Number.isFinite(s)||s<=0)return null;
 return {utilization:Math.min(100,Math.round(a.width*s/w*100)),scale:Math.floor(s*100),wide:Math.ceil(a.width*s/w-1e-9),tall:Math.ceil(a.height*s/h-1e-9)};
}
function recommend(a,mode='balanced',profile='auto'){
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
 let best=profile==='auto'?choose(candidates):options.find(x=>x.id===profile);
 if(!portrait||!landscape||!best)throw Error('Không đủ kích thước vùng in.');
 // In automatic modes protect a proven existing A4 one-wide setup from
 // a meaningful regression, but never override an explicitly selected profile.
 if(profile==='auto'&&a.paperSize==='A4'&&current&&current.wide===1&&current.scale>best.estimate.scale&&current.tall<=best.estimate.tall){
   best=make(a.orientation,a.margins,'current','Lề hiện tại',a.zoom);best.score=score(best);
 }
 if(profile==='auto'&&a.paperSize==='A4'&&!a.zoom){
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
   const existing=candidates.filter(x=>x.id==='current'&&x.estimate.wide===1&&x.estimate.tall<=best.estimate.tall).filter(x=>{const c=capacity(x);return c.s>=b.s-1e-9&&c.room>b.room+1;}).sort((x,y)=>y.estimate.scale-x.estimate.scale||capacity(y).room-capacity(x).room);
   if(existing.length){best=existing[0];keptMargins=true;}
 }
 const reason=keptMargins?'Giữ lề hiện tại: không giảm tỷ lệ, tăng khoảng trống theo chiều dọc.':profile!=='auto'?'Theo phương án lề bạn chọn.':mode==='preserve'?'Ưu tiên giữ lề nếu tỷ lệ gần tương đương.':mode==='economy'?'Ưu tiên diện tích in và số trang, không tự giảm lề dưới 1 cm.':'Cân bằng tỷ lệ, số trang, diện tích in và cấu hình lề.';
 return {portrait,landscape,best,current,options,reason};
}
function plan(a,requested=null,mode='balanced',profile='auto'){
 const rec=recommend(a,mode,profile),b=rec.best;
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
function reductionCheck(a,o,scan,tail=0){
 const fail=reason=>({proposal:null,reason});
 const e=estimate(a,o),size=dims[o.paperSize],z=o.zoom;
 if(!scan||scan.reason||!Array.isArray(scan.rows))return fail(scan?.reason||'Chưa đọc được dữ liệu chiều cao hàng.');
 if(!e||!size||!z)return fail('Không xác định được Scale hoặc kích thước giấy.');
 if(e.wide!==1)return fail('Vùng in còn nhiều trang theo chiều ngang.');
 if(z.verticalFitToPages>0)return fail('Đang ép số trang theo chiều dọc; cần giữ Scale theo chiều ngang hoặc tỷ lệ cố định.');
 if(!tail&&e.tall!==2)return fail('Add-in ước tính '+e.tall+' trang dọc, không phải 2. Nếu Ctrl+P thực tế có 2 trang, có thể nhập số hàng tràn ở dưới.');
 if(tail&&e.tall>2)return fail('Ước tính hơn 2 trang; không áp dụng dồn trang.');
 const landscape=o.orientation==='Landscape',w=size[landscape?1:0]*cm-o.margins[2]-o.margins[3],h=size[landscape?0:1]*cm-o.margins[0]-o.margins[1];
 const scale=z.scale>=10?z.scale/100:Math.min(1,w*z.horizontalFitToPages/a.width);
 if(!(scale>=.65&&w>0&&h>0))return fail('Scale dưới 65% hoặc vùng giấy không hợp lệ.');
 const capacity=h/scale,overflow=a.height-capacity;
 if(!tail&&!(overflow>0&&overflow<=capacity*.20))return fail('Phần tràn ước tính vượt 20% chiều cao trang.');
 let need=a.height-capacity*.99,over=overflow;
 if(tail){
   if(!Number.isInteger(tail)||tail<1||tail>scan.rows.length)return fail('Nhập số hàng tràn hợp lệ.');
   const actual=scan.rows.slice(-tail).reduce((n,x)=>n+(x.hidden?0:x.old),0);
   if(!(actual>0&&actual<=capacity*.20))return fail('Chiều cao các hàng tràn vượt 20% trang hoặc không hợp lệ.');
   over=Math.max(actual,overflow);if(over>capacity*.20)return fail('Phần tràn vượt giới hạn an toàn 20%.');
   need=Math.max(need,actual+capacity*.01);
 }
 const eligible=scan.rows.filter(x=>x.eligible),potential=eligible.reduce((n,x)=>n+Math.max(0,x.old-2),0);
 if(potential+1e-6<need)return fail('Cần giảm khoảng '+Math.ceil(need)+' pt nhưng '+eligible.length+' hàng đủ điều kiện chỉ có tối đa '+Math.floor(potential)+' pt chiều cao lý thuyết (chưa đo AutoFit).');
 return {proposal:{need,capacity,scale:Math.floor(scale*100),overflow:Math.ceil(over/capacity*100),rows:eligible.length,max:potential,manual:!!tail},reason:''};
}
function pageReduction(a,o,scan,tail=0){return reductionCheck(a,o,scan,tail).proposal;}
function reductionTargets(rows,measured,need,scale){
 const padding=scale>=95?.03:scale>=85?.05:scale>=75?.08:scale>=65?.10:.12;
 const step=.75;
 const candidates=rows.map((r,i)=>{
   const fit=measured[i];
   if(!Number.isFinite(fit)||fit<=0)throw Error('Không đo được AutoFit hàng '+(r.index+1)+'.');
   const min=Math.min(r.old,Math.ceil((fit*(1+padding)+1.5)/step)*step);
   return {...r,min,room:Math.max(0,r.old-min)};
 });
 const room=candidates.reduce((n,r)=>n+r.room,0);
 if(room+1e-6<need)return null;
 // Distribute only the required reduction across rows in proportion to their measured slack.
 const result=candidates.map(r=>({...r,next:Math.min(r.old,Math.max(r.min,Math.ceil((r.old-r.room*need/room)/step-1e-9)*step))}));
 let remaining=need-result.reduce((n,r)=>n+r.old-r.next,0);
 for(const r of result.sort((a,b)=>(b.next-b.min)-(a.next-a.min))){
   if(remaining<=1e-6)break;
   const reduce=Math.min(r.next-r.min,Math.ceil(remaining/step)*step);
   r.next-=reduce;remaining-=reduce;
 }
 return remaining>1e-6?null:result.sort((a,b)=>a.index-b.index);
}
function rowReason(text,i,total,hidden,merged,bold,orientation,old){
 if(hidden!==false)return 'Hàng ẩn';
 if(merged)return 'Có ô gộp';
 if(!Number.isFinite(old)||old<=0)return 'Chiều cao chưa xác định';
 const cells=text.filter(x=>String(x).trim()!=='');
 if(cells.length<2)return 'Ít hơn 2 ô có nội dung';
 if(bold===true)return 'Có chữ đậm trong bảng';
 if(orientation!==0)return 'Chữ xoay hoặc chưa xác định';
 return '';
}
function safeRow(...args){return rowReason(...args)==='';}
function borderRow(cells){
 // Printed nonempty cells only. Blank formatting and gridlines do not count.
 if(cells.length<2)return 'Ít hơn 2 ô có nội dung';
 if(cells.some(x=>x.bold!==false))return 'Có chữ đậm hoặc chưa xác định chữ đậm';
 const bordered=cells.filter(x=>x.borders.some(s=>typeof s==='string'&&s!=='None'&&s!=='')).length;
 if(bordered<2||bordered<Math.ceil(cells.length/2))return 'Không đủ đường viền bảng';
 return '';
}
function reductionStats(scan){
 if(!Array.isArray(scan?.rows))return '';
 const counts={};let eligible=0;
 for(const r of scan.rows){if(r.eligible)eligible++;else{const k=r.reason||'Không đủ điều kiện';counts[k]=(counts[k]||0)+1;}}
 return eligible+' / '+scan.rows.length+' hàng có thể đo AutoFit'+(Object.keys(counts).length?'. Bỏ qua: '+Object.entries(counts).map(([k,v])=>k+' '+v).join('; '):'')+'.';
}
async function scanReduction(c,ws,selected,chosen){
 // If any required layout metadata is unavailable, keep normal Fix Print Layout working.
 try{
   if(chosen.rows<12||chosen.rows>300||chosen.columns>100)return {reason:'Vùng in ngoài giới hạn 12–300 hàng, tối đa 100 cột.'};
   if(!ws.shapes||!ws.horizontalPageBreaks||!ws.verticalPageBreaks)return {reason:'Excel chưa hỗ trợ đọc hình ảnh hoặc ngắt trang.'};
   const used=ws.getUsedRangeOrNullObject();used.load('rowIndex,columnIndex,rowCount,columnCount,address');
   selected.load('rowIndex,columnIndex,rowCount,columnCount');
   const title=ws.pageLayout.getPrintTitleRowsOrNullObject(),titleCols=ws.pageLayout.getPrintTitleColumnsOrNullObject();
   title.load('address');titleCols.load('address');
   ws.horizontalPageBreaks.load('items');ws.verticalPageBreaks.load('items');ws.shapes.load('items');
   ws.pageLayout.load('printHeadings');
   await c.sync();
   if(used.isNullObject)return {reason:'Sheet không có vùng sử dụng.'};
   if(!title.isNullObject||!titleCols.isNullObject)return {reason:'Có tiêu đề hàng/cột lặp khi in.'};
   if(ws.horizontalPageBreaks.items.length||ws.verticalPageBreaks.items.length)return {reason:'Có ngắt trang thủ công.'};
   if(ws.shapes.items.length)return {reason:'Sheet có '+ws.shapes.items.length+' hình hoặc đối tượng; giữ chiều cao để bảo vệ bố cục.'};
   if(ws.pageLayout.printHeadings)return {reason:'Đang in tiêu đề số hàng/chữ cột.'};
   const left=Math.min(used.columnIndex,selected.columnIndex),right=Math.max(used.columnIndex+used.columnCount,selected.columnIndex+selected.columnCount);
   if(right-left>150||chosen.rows*(right-left)>45000)return {reason:'Vùng dữ liệu toàn hàng quá lớn; không thể đo an toàn.'};
   const full=ws.getRangeByIndexes(selected.rowIndex,left,chosen.rows,right-left);full.load('text,formulas');
   if(typeof full.getMergedAreasOrNullObject!=='function')return {reason:'Excel chưa hỗ trợ kiểm tra ô gộp.'};
   const merged=full.getMergedAreasOrNullObject();merged.load('areaCount');
   const rr=[];
   for(let i=0;i<chosen.rows;i++){const x=full.getRow(i);x.load('rowHidden');x.format.load('rowHeight,textOrientation');rr.push(x);}
   await c.sync();
   let merges=[];
   if(!merged.isNullObject){const ar=merged.areas;ar.load('items/rowIndex,items/rowCount');await c.sync();merges=ar.items.map(x=>[x.rowIndex,x.rowCount]);}
   // Read actual visible print cells for border/bold classification; include all used columns for AutoFit.
   const cols=[];for(let j=0;j<right-left;j++){const x=full.getColumn(j);x.load('columnHidden');cols.push(x);}await c.sync();
   if(cols.some(x=>typeof x.columnHidden!=='boolean'))return {reason:'Không xác định được cột ẩn.'};
   const jobs=[],pre=[];
   for(let i=0;i<rr.length;i++){
     const x=rr[i],index=selected.rowIndex+i,txt=full.text[i],forms=full.formulas[i],old=x.format.rowHeight;
     const inside=j=>left+j>=selected.columnIndex&&left+j<selected.columnIndex+selected.columnCount;
     const occupied=txt.map((v,j)=>j).filter(j=>!cols[j].columnHidden&&String(txt[j]).trim()!=='');
     const printed=occupied.filter(inside),printText=printed.map(j=>txt[j]);
     const reason=rowReason(printText,i,chosen.rows,x.rowHidden,merges.some(m=>index>=m[0]&&index<m[0]+m[1]),false,0,old);
     const entry={index,old,hidden:x.rowHidden,reason,text:txt,formulas:forms,printed:[],visible:[],orientation:x.format.textOrientation};pre.push(entry);
     if(reason)continue;
     for(const j of occupied){
       if(jobs.length>=6000)return {reason:'Quá nhiều ô cần kiểm tra đường viền; giới hạn 6.000 ô.'};
       const cell=full.getCell(i,j),isPrint=inside(j),job={cell,isPrint,borders:isPrint?['EdgeTop','EdgeBottom','EdgeLeft','EdgeRight'].map(k=>cell.format.borders.getItem(k)):[]};
       jobs.push(job);entry.visible.push(job);if(isPrint)entry.printed.push(job);
     }
   }
   for(let i=0;i<jobs.length;i+=150){
     for(const job of jobs.slice(i,i+150)){job.cell.format.load('textOrientation');if(job.isPrint){job.cell.format.font.load('bold');for(const border of job.borders)border.load('style');}}
     await c.sync();
   }
   const rows=pre.map(entry=>{
     const {printed,visible,...rest}=entry;
     let reason=rest.reason;
     if(!reason){
       if(visible.some(j=>j.cell.format.textOrientation!==0))reason='Chữ xoay hoặc chưa xác định';
       else reason=borderRow(printed.map(j=>({bold:j.cell.format.font.bold,borders:j.borders.map(b=>b.style)})));
     }
     return {...rest,reason,eligible:!reason,styles:printed.map(j=>({bold:j.cell.format.font.bold,borders:j.borders.map(b=>b.style)})),orientations:visible.map(j=>j.cell.format.textOrientation)};
   });
   if(rows.some(x=>typeof x.hidden!=='boolean'||(!x.hidden&&(!Number.isFinite(x.old)||x.old<=0))))return {reason:'Không đọc được chiều cao/trạng thái ẩn của hàng.'};
   return {left,width:right-left,rows};
 }catch(e){return {reason:'Không đọc được thông tin hàng: '+(e.code||e.message||'lỗi API')};}
}
const nearRow=(a,b)=>Number.isFinite(a)&&Number.isFinite(b)&&Math.abs(a-b)<.8;
async function rowHeights(c,ws,rows){
 const refs=rows.map(x=>ws.getRange('A'+(x.index+1)));for(const x of refs){x.load('rowHidden');x.format.load('rowHeight');}await c.sync();
 return refs.map((x,i)=>({index:rows[i].index,old:x.format.rowHeight,hidden:x.rowHidden}));
}
function sameRows(a,b){return a.length===b.length&&a.every((x,i)=>x.index===b[i].index&&b[i].hidden===false&&nearRow(x.old,b[i].old));}
async function writeRows(c,ws,rows){for(const x of rows)ws.getRange('A'+(x.index+1)).format.rowHeight=x.old;await c.sync();}
async function compactRows(c,ws,a,o,scan,tail=0){
 const p=pageReduction(a,o,scan,tail);if(!p)return {rows:[],note:' Không đủ điều kiện dồn trang.'};
 const prior=scan.rows.filter(x=>x.eligible).map(x=>({index:x.index,old:x.old}));
 if(!sameRows(prior,await rowHeights(c,ws,prior)))throw Error('Chiều cao hàng đã thay đổi.');
 const refs=prior.map(x=>ws.getRangeByIndexes(x.index,scan.left,1,scan.width));
 async function rollback(){await writeRows(c,ws,prior);if(!sameRows(prior,await rowHeights(c,ws,prior)))throw Error('Không xác minh được khôi phục chiều cao.');}
 try{
   for(const x of refs)x.format.autofitRows();
   await c.sync();
   const measured=(await rowHeights(c,ws,prior)).map(x=>x.old);
   const targets=reductionTargets(prior,measured,p.need,p.scale);
   if(!targets){await rollback();return {rows:[],note:' Không đủ khoảng trống an toàn; đã giữ chiều cao cũ.'};}
   await writeRows(c,ws,targets.map(x=>({index:x.index,old:x.next})));
   const actual=await rowHeights(c,ws,prior);
   if(actual.some((x,i)=>x.hidden||!nearRow(x.old,targets[i].next)||x.old<targets[i].min-.1||x.old>prior[i].old+.1)){await rollback();return {rows:[],note:' Excel làm tròn chiều cao ngoài giới hạn; đã giữ chiều cao cũ.'};}
   const saved=actual.map((x,i)=>({index:x.index,before:prior[i].old,after:x.old})).filter(x=>Math.abs(x.before-x.after)>.01);
   const shrink=saved.reduce((n,x)=>n+x.before-x.after,0);
   if(shrink+0.01<p.need||shrink>p.need+Math.max(2,prior.length*.75)){await rollback();return {rows:[],note:' Chiều cao sau khi đo lại không đạt mức thu gọn vừa đủ; đã giữ chiều cao cũ.'};}
   return {rows:saved,note:' Đã thu gọn '+saved.length+' hàng, '+(tail?'theo số hàng tràn bạn nhập':'dự kiến 2 → 1 trang')+', giảm '+shrink.toFixed(1)+' pt tổng cộng (cần '+p.need.toFixed(1)+' pt), không giảm Scale.'};
 }catch(e){try{await rollback();}catch(_){throw Error('Chưa xác minh được khôi phục hàng. Kiểm tra bảng trước khi lưu. '+e.message);}throw Error('Thu gọn hàng lỗi; đã khôi phục chiều cao. '+e.message);}
}

async function analyze(c,manual=null,mode='balanced',profile='auto',areaMode=null){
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
 chosen={...chosen,visibleColumns:await visibleCount(c,selected,chosen.columns)};
 const warnings=['manual','selection'].includes(areaMode)?await mergeWarnings(c,selected):[];
 const proposedArea=areaMode==='keep'||(a.area&&chosen.address===a.address)?null:chosen.address;
 const reduction=await scanReduction(c,ws,selected,chosen);
 return {a:chosen,p:plan(chosen,proposedArea,mode,profile),baseline:a,manual:requested,warnings,mode,profile,areaMode,proposedArea,reduction};
}
async function apply(c,analysis,ids,tail=0){
 const {ws,a}=await read(c);if(!same(a,analysis.baseline||analysis.a))throw Error('Sheet hoặc bố cục đã thay đổi. Hãy phân tích lại.');
 const fresh=await analyze(c,analysis.manual??null,analysis.mode,analysis.profile,analysis.areaMode);if(!same(fresh.a,analysis.a)||!same(fresh.baseline,a)||!same(fresh.warnings,analysis.warnings))throw Error('Kích thước vùng in đã thay đổi. Hãy phân tích lại.');
 const p=fresh.p,selected=p.changes.filter(x=>ids.includes(x.id)).map(x=>x.id),reduce=ids.includes('reduceRows');
 if(fresh.p.changes.some(x=>x.id==='area')&&fresh.a.address!==a.address&&!selected.includes('area'))throw Error('Cần chọn thay đổi vùng in hoặc phân tích lại với vùng hiện tại.');
 if(!selected.length&&!reduce)return 'Không có thay đổi được chọn.';
 const expected=target(a,p,selected),geometry=selected.includes('area')?fresh.a:a;
 if(tail&&(!reduce||selected.length||geometry.address!==fresh.a.address))throw Error('Dồn theo Print Preview chỉ áp dụng khi giữ nguyên thiết lập in hiện tại.');
 if(reduce&&(!same(fresh.reduction,analysis.reduction)||!pageReduction(geometry,expected,fresh.reduction,tail)||geometry.address!==fresh.a.address))throw Error('Điều kiện dồn trang đã thay đổi. Hãy phân tích lại.');
 const previous=undo;undo={before:a,ids:selected,after:null,rows:[]};
 let note='';
 try{
   queue(ws.pageLayout,expected,selected);await c.sync();undo.after=(await read(c)).a;
   if(reduce){
     const actual=undo.after;
     // Do not resize rows if Word/Excel settings were not accepted or the area changed.
     if(actual.address!==geometry.address||!same(actual.zoom,expected.zoom)||actual.orientation!==expected.orientation||actual.paperSize!==expected.paperSize||actual.margins.some((v,i)=>Math.abs(v-expected.margins[i])>=.2)||Math.abs(actual.width-geometry.width)>.2||Math.abs(actual.height-geometry.height)>.2)note=' Thiết lập in chưa khớp; không thu gọn hàng.';
     else{
       const result=await compactRows(c,ws,actual,actual,fresh.reduction,tail);undo.rows=result.rows;note=result.note;
       undo.after=(await read(c)).a;
     }
   }
 }catch(e){throw Error('Có thể một phần thiết lập in đã thay đổi; kiểm tra Ctrl+P. '+e.message);}
 const actual=undo.after,matches=selected.filter(k=>k==='area'?actual.area!==null&&actual.address===fresh.a.address:k==='margins'?actual.margins.every((v,i)=>Math.abs(v-expected.margins[i])<0.2):same(actual[k],expected[k])).length;
 if(!selected.length&&!undo.rows.length)undo=previous;
 return 'Đã gửi '+selected.length+' nhóm thay đổi; '+matches+' nhóm khớp khi đọc lại. '+describe(actual)+note+' Kiểm tra Ctrl+P.';
}
function describe(a){const e=estimate(a,a);return a.paperSize+' · '+(a.orientation==='Landscape'?'Ngang':'Dọc')+(e?' · tỷ lệ ước tính '+e.scale+'%, '+e.wide+' trang ngang dự kiến.':' · không đủ dữ liệu ước tính.');}
async function restore(c,confirm){
 if(!undo?.after)throw Error('Không có bản khôi phục đã xác minh trong phiên này.');
 const s=undo,{a}=await read(c);if(!same(a,s.after))throw Error('Sheet hoặc thiết lập đã thay đổi sau tối ưu; không ghi đè.');
 if(s.rows?.length&&!sameRows(s.rows.map(x=>({index:x.index,old:x.after})),await rowHeights(c,(await read(c)).ws,s.rows)))throw Error('Chiều cao hàng đã thay đổi; không ghi đè.');
 if(!await confirm('Khôi phục '+s.ids.length+' nhóm thiết lập in và '+(s.rows?.length||0)+' hàng trên '+a.name+'?'))return 'Đã huỷ.';
 const fresh=await read(c);if(!same(fresh.a,s.after))throw Error('Thiết lập đã thay đổi.');
 if(s.rows?.length){if(!sameRows(s.rows.map(x=>({index:x.index,old:x.after})),await rowHeights(c,fresh.ws,s.rows)))throw Error('Chiều cao hàng đã thay đổi.');const prior=s.rows.map(x=>({index:x.index,old:x.before}));await writeRows(c,fresh.ws,prior);if(!sameRows(prior,await rowHeights(c,fresh.ws,prior)))throw Error('Chưa xác minh được khôi phục hàng.');}
 queue(fresh.ws.pageLayout,s.before,s.ids);await c.sync();const check=(await read(c)).a;
 if(!same(check,s.before))throw Error('Đã gửi lệnh khôi phục nhưng kết quả chưa khớp hoàn toàn. Kiểm tra Ctrl+P.');
 undo=null;return 'Đã khôi phục thiết lập in.';
}
return {estimate,recommend,plan,target,analyze,apply,restore,describe,zoom,normalizeAddress,joinAddress,splitAddress,cutsMerge,pageReduction,reductionTargets,safeRow,compactRows,reductionCheck,reductionStats,scanReduction,borderRow};
})();