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
 return {scale:Math.floor(s*100),wide:Math.ceil(a.width*s/w-1e-9),tall:Math.ceil(a.height*s/h-1e-9)};
}
function recommend(a){
 const make=(orientation,margins,label)=>{const o={paperSize:'A4',orientation,margins,zoom:fit};return {...o,label,estimate:estimate(a,o)}};
 const profiles=[['Lề hiện tại',a.margins],['Tiết kiệm 1 cm',economy],['Lề hẹp',narrow],['Cân đối',balanced],['Thông thường',standard]];
 // Existing margins below 1 cm may be retained, never newly introduced.
 const candidates=profiles.flatMap(([label,m])=>['Portrait','Landscape'].map(o=>make(o,m,label))).filter(x=>x.estimate);
 if(!candidates.length)throw Error('Không đủ kích thước vùng in.');
 function choose(list){
   const max=Math.max(...list.map(x=>x.estimate.scale));
   // Prefer preserving the existing margins if within 2 percentage points
   // and no additional estimated pages versus the best-scale alternatives.
   const top=list.filter(x=>x.estimate.scale===max);
   const minPages=Math.min(...top.map(x=>x.estimate.tall));
   const viable=list.filter(x=>x.estimate.scale>=max-2&&x.estimate.tall<=minPages);
   const rank=(x)=> (x.label==='Lề hiện tại'?0:1);
   viable.sort((x,y)=>rank(x)-rank(y)||y.estimate.scale-x.estimate.scale||x.estimate.tall-y.estimate.tall||
     (x.orientation===a.orientation?0:1)-(y.orientation===a.orientation?0:1)||
     (a.columns>8?(x.orientation==='Landscape'?0:1):(x.orientation==='Portrait'?0:1))-(a.columns>8?(y.orientation==='Landscape'?0:1):(y.orientation==='Portrait'?0:1)));
   return viable[0];
 }
 const portrait=choose(candidates.filter(x=>x.orientation==='Portrait')),landscape=choose(candidates.filter(x=>x.orientation==='Landscape'));
 let best=choose(candidates);
 const current=estimate(a,a);
 // Never replace a working A4 one-wide configuration with a smaller scale.
 if(a.paperSize==='A4'&&current&&current.wide===1&&current.scale>=best.estimate.scale&&current.tall<=best.estimate.tall){
   best={paperSize:'A4',orientation:a.orientation,margins:a.margins,zoom:a.zoom,label:'Lề hiện tại',estimate:current};
 }
 // Also protect the existing fit geometry when actual zoom is unreadable.
 if(!a.zoom&&a.paperSize==='A4'){
   const existing=make(a.orientation,a.margins,'Lề hiện tại');
   if(existing.estimate&&existing.estimate.scale>=best.estimate.scale&&existing.estimate.tall<=best.estimate.tall)best=existing;
 }
 return {portrait,landscape,best,current};
}
function plan(a,requested=null){
 const rec=recommend(a),b=rec.best;
 const pairs=[['paperSize','Khổ giấy','A4'],['orientation','Hướng giấy',b.orientation],['margins','Lề trên/dưới/trái/phải',b.margins],['area','Vùng in',a.area||requested||a.address],['zoom','Co giãn',b.zoom],['centerHorizontally','Căn giữa ngang',true]];
 return {rec,changes:pairs.filter(([k,_,v])=>(k!=='zoom'||a.zoom!==null)&&JSON.stringify(a[k])!==JSON.stringify(v)).map(([id,label,next])=>({id,label,old:a[id],next}))};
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
 if(!a.id||!a.margins.every(Number.isFinite))throw Error('Thiếu thông số in.');return {ws,a};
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
async function analyze(c,manual=null){
 const {ws,a}=await read(c);
 if(a.area||manual===null)return {a,p:plan(a),baseline:a,manual:null};
 const requested=normalizeAddress(manual),range=ws.getRange(requested);
 range.load('address,width,height,columnCount,rowCount');await c.sync();
 if(!(range.width>0&&range.height>0))throw Error('Vùng in không có kích thước hiển thị.');
 const chosen={...a,address:range.address,width:range.width,height:range.height,columns:range.columnCount,rows:range.rowCount};
 return {a:chosen,p:plan(chosen,range.address),baseline:a,manual:requested};
}
async function apply(c,analysis,ids){
 const {ws,a}=await read(c);if(!same(a,analysis.baseline||analysis.a))throw Error('Sheet hoặc bố cục đã thay đổi. Hãy phân tích lại.');
 const fresh=await analyze(c,analysis.manual??null);if(!same(fresh.a,analysis.a)||!same(fresh.baseline,a))throw Error('Kích thước vùng in đã thay đổi. Hãy phân tích lại.');
 const p=fresh.p,selected=p.changes.filter(x=>ids.includes(x.id)).map(x=>x.id);
 if(analysis.manual&&!selected.includes('area'))throw Error('Cần chọn đặt vùng in đã nhập hoặc phân tích lại với vùng tự động.');if(!selected.length)return 'Không có thay đổi được chọn.';
 // Preserve previous settings before attempting writes; no cell formatting changes.
 undo={before:a,ids:selected,after:null};queue(ws.pageLayout,target(a,p,selected),selected);
 try{await c.sync();undo.after=(await read(c)).a;}catch(e){throw Error('Có thể một phần thiết lập đã thay đổi; kiểm tra Ctrl+P. '+e.message);}
 const actual=undo.after,expected=target(a,p,selected),matches=selected.filter(k=>k==='area'?actual.area!==null&&actual.address===fresh.a.address:k==='margins'?actual.margins.every((v,i)=>Math.abs(v-expected.margins[i])<0.2):same(actual[k],expected[k])).length;
 return 'Đã gửi '+selected.length+' nhóm thay đổi; '+matches+' nhóm khớp khi đọc lại. '+describe(actual)+' Kiểm tra Ctrl+P.';
}
function describe(a){const e=estimate(a,a);return a.paperSize+' · '+(a.orientation==='Landscape'?'Ngang':'Dọc')+(e?' · tỷ lệ ước tính '+e.scale+'%, '+e.wide+' trang ngang dự kiến.':' · không đủ dữ liệu ước tính.');}
async function restore(c,confirm){
 if(!undo?.after)throw Error('Không có bản khôi phục đã xác minh trong phiên này.');
 const s=undo,{a}=await read(c);if(!same(a,s.after))throw Error('Sheet hoặc thiết lập đã thay đổi sau tối ưu; không ghi đè.');
 if(!await confirm('Khôi phục '+s.ids.length+' nhóm thiết lập in trên '+a.name+'?'))return 'Đã huỷ.';
 const fresh=await read(c);if(!same(fresh.a,s.after))throw Error('Thiết lập đã thay đổi.');
 queue(fresh.ws.pageLayout,s.before,s.ids);await c.sync();const check=(await read(c)).a;
 if(!same(check,s.before))throw Error('Đã gửi lệnh khôi phục nhưng kết quả chưa khớp hoàn toàn. Kiểm tra Ctrl+P.');
 undo=null;return 'Đã khôi phục thiết lập in.';
}
return {estimate,recommend,plan,target,analyze,apply,restore,describe,zoom,normalizeAddress};
})();