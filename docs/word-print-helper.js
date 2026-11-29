const WordPrintHelper=(()=>{
'use strict';
const cm=72/2.54, sizes={A4:[21,29.7],A3:[29.7,42],Letter:[21.59,27.94],Legal:[21.59,35.56]};
const margins={normal:[2,2,2.5,2],admin:[2,2,3,1.5],narrow:[1.5,1.5,1.5,1.5]};
const keys=['paperSize','orientation','pageWidth','pageHeight','topMargin','bottomMargin','leftMargin','rightMargin','gutter','gutterPosition','mirrorMargins','headerDistance','footerDistance','sectionStart'];
const marginKeys=['topMargin','bottomMargin','leftMargin','rightMargin'];
const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
const equal=(a,b)=>typeof a==='number'&&typeof b==='number'?Math.abs(a-b)<1:same(a,b);
let undo=null;
function width(p){return p.columns===1&&Number.isFinite(p.pageWidth)&&[p.leftMargin,p.rightMargin,p.gutter].every(Number.isFinite)?p.pageWidth-p.leftMargin-p.rightMargin-(p.gutterPosition==='Top'?0:p.gutter):null;}
function safe(p){return p.columns===1&&!p.mirrorMargins&&p.gutter===0&&Object.prototype.hasOwnProperty.call(sizes,p.paperSize)&&['Portrait','Landscape'].includes(p.orientation)&&keys.filter(k=>['pageWidth','pageHeight','topMargin','bottomMargin','leftMargin','rightMargin','headerDistance','footerDistance'].includes(k)).every(k=>Number.isFinite(p[k])&&p[k]>=0)&&p.pageWidth>0&&p.pageHeight>0;}
function paper(p,size,orientation){const dims=sizes[size];if(!dims)return {...p};const l=orientation==='Landscape';return {...p,paperSize:size,orientation,pageWidth:dims[l?1:0]*cm,pageHeight:dims[l?0:1]*cm};}
function validate(o){if(!['keep','A4'].includes(o.paper)||!['auto','keep','Portrait','Landscape'].includes(o.orientation)||!['keep','normal','admin','narrow'].includes(o.margin))throw Error('Tùy chọn không hợp lệ.');}
function plan(snap,o){
 validate(o);const changes=[],warnings=[],sections=[];
 const add=(id,label,old,next,checked=true)=>{if(!equal(old,next))changes.push({id,label,old,next,checked});};
 const warn=(section,message)=>warnings.push({section,message});
 for(const s of snap.sections){
   const n=s.index+1,p=s.page;let next={...p};
   const tableWidths=s.tables.filter(t=>t.nestingLevel===1&&Number.isFinite(t.width)&&t.width>0).map(t=>t.width);
   const widest=tableWidths.length?Math.max(...tableWidths):0;
   const before=width(p);
   if(!safe(p))warn(n,'Section có khổ đặc biệt, nhiều cột, lề đối xứng hoặc lề đóng gáy. Giữ nguyên hình học trang.');
   else{
     if(o.paper==='A4'&&p.paperSize!=='A4')next=paper(next,'A4',p.orientation);
     if(o.margin!=='keep'){
       const v=margins[o.margin].map(x=>x*cm);
       if(v[0]<p.headerDistance+6||v[1]<p.footerDistance+6)warn(n,'Lề đã chọn quá sát đầu/chân trang; giữ nguyên lề.');
       else marginKeys.forEach((k,i)=>next[k]=v[i]);
     }
     if(['Portrait','Landscape'].includes(o.orientation)&&o.orientation!==next.orientation)next=paper(next,next.paperSize,o.orientation);
     if(o.orientation==='auto'&&widest>width(next)+1&&next.orientation==='Portrait'){
       const landscape=paper(next,next.paperSize,'Landscape');
       if(width(landscape)>width(next)+1)next=landscape;
     }
     // Avoid suggesting an invalid printable area.
     if(!(width(next)>36&&next.pageHeight-next.topMargin-next.bottomMargin>36)){warn(n,'Thiết lập mục tiêu không đủ vùng soạn thảo; giữ nguyên.');next={...p};}
     const oldLayout=Object.fromEntries(['paperSize','orientation',...marginKeys].map(k=>[k,p[k]]));
     const newLayout=Object.fromEntries(['paperSize','orientation',...marginKeys].map(k=>[k,next[k]]));
     if(Object.keys(oldLayout).some(k=>!equal(oldLayout[k],newLayout[k])))changes.push({id:'s'+s.index,label:'Section '+n+' — khổ, hướng và lề',old:oldLayout,next:newLayout,checked:true});
   }
   if(p.paperSize!=='A4')warn(n,'Khổ hiện tại '+p.paperSize+'; có thể chọn A4 nếu cần.');
   if(p.sectionStart==='OddPage'||p.sectionStart==='EvenPage')warn(n,'Section bắt đầu ở trang chẵn/lẻ, có thể phát sinh trang trắng theo thiết kế.');
   for(const t of s.tables){
     const name='Bảng '+(t.index+1);
     if(t.nestingLevel!==1){warn(n,name+' là bảng lồng, không xử lý.');continue;}
     if(!Number.isFinite(t.width)||t.width<=0||before===null)warn(n,name+': chưa xác định được chiều rộng vùng soạn thảo.');
     else if(t.width>before+1)warn(n,name+' rộng '+Math.round(t.width)+' pt, vượt vùng soạn thảo '+Math.round(before)+' pt.'+(width(next)!==null&&t.width>width(next)+1?' Sau đề xuất vẫn vượt: kiểm tra AutoFit bảng.':' Đề xuất mở rộng vùng soạn thảo.'));
     else if(width(next)!==null&&t.width>width(next)+1)warn(n,name+' có thể vượt khổ sau khi đổi thiết lập.');
     if(o.headers&&t.uniform===true&&t.rows>1&&t.headers===0)add('h'+s.index+':'+t.index,'Section '+n+' · '+name+' — lặp dòng đầu',0,1,false);
   }
   if(s.paragraphsWide>0)warn(n,s.paragraphsWide+' đoạn có khoảng cách trước/sau trên 18 pt; có thể là chủ ý, chưa tự sửa.');
   sections.push({index:n,old:p,new:next,before,after:width(next),tables:s.tables.length});
 }
 if(snap.sections.length>1&&new Set(snap.sections.map(s=>JSON.stringify([s.page.paperSize,s.page.orientation,...marginKeys.map(k=>Math.round(s.page[k]))]))).size>1)warn(0,'Các section có thiết lập khác nhau. Có thể là chủ ý; không đồng nhất bắt buộc.');
 return {changes,warnings,sections};
}
async function read(c){
 const sc=c.document.sections;sc.load('items');await c.sync();
 if(!sc.items.length||sc.items.length>100)throw Error('Chỉ hỗ trợ tài liệu có từ 1 đến 100 section.');
 const refs=sc.items.map(section=>({section,p:section.pageSetup,body:section.body,tc:section.body.tables,pc:section.body.paragraphs}));
 for(const r of refs){r.p.load(keys.join(','));r.p.textColumns.load('items');r.body.load('text');r.tc.load('items/width,items/nestingLevel,items/headerRowCount,items/rowCount,items/isUniform');r.pc.load('items/spaceBefore,items/spaceAfter');}
 await c.sync();
 if(refs.reduce((n,r)=>n+r.tc.items.length,0)>300)throw Error('Tài liệu có quá nhiều bảng (giới hạn 300).');
 const snap={sections:refs.map((r,index)=>({index,text:r.body.text,page:{...Object.fromEntries(keys.map(k=>[k,r.p[k]])),columns:r.p.textColumns.items.length},tables:r.tc.items.map((t,index)=>({index,width:t.width,nestingLevel:t.nestingLevel,headers:t.headerRowCount,rows:t.rowCount,uniform:t.isUniform})),paragraphsWide:r.pc.items.filter(p=>p.spaceBefore>18||p.spaceAfter>18).length}))};
 return {refs,snap};
}
async function analyze(c,o){const {snap}=await read(c);return {snap,o,p:plan(snap,o)};}
function queue(refs,changes,useOld){
 for(const ch of changes){
   const v=useOld?ch.old:ch.next;
   if(ch.id.startsWith('s')){const p=refs[Number(ch.id.slice(1))].p;p.paperSize=v.paperSize;p.orientation=v.orientation;for(const k of marginKeys)p[k]=v[k];}
   else{const [i,j]=ch.id.slice(1).split(':').map(Number);refs[i].tc.items[j].headerRowCount=v;}
 }
}
function matches(snap,changes,old){return changes.every(ch=>{const v=old?ch.old:ch.next;if(ch.id.startsWith('s')){const p=snap.sections[Number(ch.id.slice(1))].page;return Object.keys(v).every(k=>equal(p[k],v[k]));}const [i,j]=ch.id.slice(1).split(':').map(Number);return snap.sections[i].tables[j].headers===v;});}
function integrity(before,after,changes,old=false){
 if(before.sections.length!==after.sections.length)return false;
 for(let i=0;i<before.sections.length;i++){
   const a=before.sections[i],b=after.sections[i],selected=changes.some(x=>x.id==='s'+i);
   if(a.text!==b.text||a.tables.length!==b.tables.length||a.paragraphsWide!==b.paragraphsWide)return false;
   for(const k of [...keys,'columns'])if(!selected||!['paperSize','orientation','pageWidth','pageHeight',...marginKeys].includes(k))if(!equal(a.page[k],b.page[k]))return false;
   for(let j=0;j<a.tables.length;j++){
     const t=a.tables[j],u=b.tables[j];for(const k of ['rows','nestingLevel','uniform'])if(!equal(t[k],u[k]))return false;
     if(!changes.some(x=>x.id==='h'+i+':'+j)&&t.headers!==u.headers)return false;
   }
 }
 return matches(after,changes,old);
}
async function apply(c,analysis,ids){
 const {refs,snap}=await read(c);
 if(!same(snap,analysis.snap))throw Error('Tài liệu hoặc bố cục đã thay đổi. Hãy phân tích lại.');
 const changes=plan(snap,analysis.o).changes.filter(x=>ids.includes(x.id));
 if(!changes.length)return 'Chưa chọn thay đổi.';
 let after;
 try{queue(refs,changes,false);await c.sync();after=(await read(c)).snap;if(!integrity(snap,after,changes))throw Error('Thiết lập đọc lại chưa khớp hoặc có thay đổi ngoài dự kiến.');}
 catch(e){try{const current=await read(c);queue(current.refs,changes,true);await c.sync();const check=(await read(c)).snap;if(!integrity(snap,check,changes,true))throw Error('Chưa khớp');}catch(_){throw Error('Chưa xác minh được khôi phục sau lỗi. Kiểm tra tài liệu trước khi lưu. '+e.message);}throw Error('Đã khôi phục thiết lập sau lỗi: '+e.message);}
 undo={before:snap,after,changes};return 'Đã xác minh '+changes.length+' nhóm thiết lập. Kiểm tra Ctrl+P trước khi in.';
}
async function restore(c,confirm){
 if(!undo)throw Error('Chưa có thiết lập để khôi phục trong phiên.');
 const u=undo;let current=await read(c);
 if(!same(current.snap,u.after))throw Error('Tài liệu đã thay đổi sau tối ưu. Không ghi đè.');
 if(!await confirm('Khôi phục '+u.changes.length+' nhóm thiết lập Word trước tối ưu?'))return 'Đã hủy.';
 current=await read(c);if(!same(current.snap,u.after))throw Error('Tài liệu đã thay đổi.');
 queue(current.refs,u.changes,true);await c.sync();const check=(await read(c)).snap;
 if(!integrity(u.before,check,u.changes,true))throw Error('Chưa xác minh được khôi phục hoàn toàn. Kiểm tra Ctrl+P.');
 undo=null;return 'Đã khôi phục thiết lập Word.';
}
return {width,plan,analyze,apply,restore};
})();