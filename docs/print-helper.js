const PrintHelper=(()=>{
'use strict';
const cm=72/2.54, standard=[2,2,2.5,2].map(x=>x*cm), narrow=[1.27,1.27,1.27,1.27].map(x=>x*cm);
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
 const make=(orientation,margins)=>{const o={paperSize:'A4',orientation,margins,zoom:fit};return {...o,estimate:estimate(a,o)}};
 const p=make('Portrait',standard),l=make('Landscape',standard);
 if(!p.estimate||!l.estimate)throw Error('Không đủ kích thước vùng in.');
 function choose(p,l){const x=p.estimate,y=l.estimate;if(x.scale<65&&y.scale>x.scale)return l;if(x.scale>=90&&y.scale>=90)return x.tall<=y.tall?p:l;if(y.scale-x.scale>=15||(a.columns>8&&y.scale-x.scale>=8))return l;return x.scale>=80&&x.tall<=y.tall?p:y.scale>x.scale?l:p;}
 let best=choose(p,l);if(best.estimate.scale<80){const n=choose(make('Portrait',narrow),make('Landscape',narrow));if(n.estimate.scale>best.estimate.scale)best=n;}
 return {portrait:p,landscape:l,best};
}
function plan(a){
 const rec=recommend(a),b=rec.best;
 const pairs=[['paperSize','Khổ giấy','A4'],['orientation','Hướng giấy',b.orientation],['margins','Lề trên/dưới/trái/phải',b.margins],['area','Vùng in',a.area||a.address],['zoom','Co giãn',fit],['centerHorizontally','Căn giữa ngang',true]];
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
async function analyze(c){const {a}=await read(c);return {a,p:plan(a)};}
async function apply(c,analysis,ids){
 const {ws,a}=await read(c);if(!same(a,analysis.a))throw Error('Sheet hoặc bố cục đã thay đổi. Hãy phân tích lại.');
 const p=plan(a),selected=p.changes.filter(x=>ids.includes(x.id)).map(x=>x.id);if(!selected.length)return 'Không có thay đổi được chọn.';
 // Preserve previous settings before attempting writes; no cell formatting changes.
 undo={before:a,ids:selected,after:null};queue(ws.pageLayout,target(a,p,selected),selected);
 try{await c.sync();undo.after=(await read(c)).a;}catch(e){throw Error('Có thể một phần thiết lập đã thay đổi; kiểm tra Ctrl+P. '+e.message);}
 const actual=undo.after,expected=target(a,p,selected),matches=selected.filter(k=>k==='area'?actual.area!==null&&actual.address===a.address:k==='margins'?actual.margins.every((v,i)=>Math.abs(v-expected.margins[i])<0.2):same(actual[k],expected[k])).length;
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
return {estimate,recommend,plan,target,analyze,apply,restore,describe,zoom};
})();