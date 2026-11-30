const WordSetup=(()=>{
'use strict';
const marginKeys=['topMargin','bottomMargin','leftMargin','rightMargin'];
const edit=['paperSize','orientation',...marginKeys,'headerDistance','footerDistance'];
const all=[...edit,'pageWidth','pageHeight','gutter','gutterPosition','mirrorMargins'];
const sizes={A4:[21,29.7],A3:[29.7,42],A5:[14.8,21],Letter:[21.59,27.94],Legal:[21.59,35.56]};
const cm=72/2.54;
const eq=(a,b)=>typeof a==='number'&&typeof b==='number'?Math.abs(a-b)<1:JSON.stringify(a)===JSON.stringify(b);
let undo=null;
async function read(c){
 const sections=c.document.sections;sections.load('items');await c.sync();
 if(!sections.items.length||sections.items.length>100)throw Error('Hỗ trợ từ 1 đến 100 section.');
 const refs=sections.items.map(s=>({p:s.pageSetup,b:s.body}));for(const r of refs){r.p.load(all.join(','));r.b.load('text');}await c.sync();
 const state=refs.map(r=>({text:r.b.text,...Object.fromEntries(all.map(k=>[k,r.p[k]]))}));
 if(state.some(s=>typeof s.text!=='string'||typeof s.paperSize!=='string'||!['Portrait','Landscape'].includes(s.orientation)||[...marginKeys,'headerDistance','footerDistance','pageWidth','pageHeight','gutter'].some(k=>!Number.isFinite(s[k])||s[k]<0)))throw Error('Không đọc được đầy đủ thiết lập Word.');
 return {refs,state};
}
function same(a,b){return a.length===b.length&&a.every((s,i)=>['text',...all].every(k=>eq(s[k],b[i][k])));}
function dist(v){const t=String(v??'').trim().replace(',','.');if(!/^\d+(?:\.\d+)?$/.test(t)||Number(t)>5)throw Error('Khoảng cách đầu/chân trang từ 0 đến 5 cm.');return Number(t)*cm;}
function plan(state,o){
 if(!['keep',...Object.keys(sizes)].includes(o.paper)||!['keep','Portrait','Landscape'].includes(o.orientation))throw Error('Khổ giấy hoặc hướng giấy không hợp lệ.');
 const m=o.marginPreset==='keep'?{}:PrintTools.marginPoints(o.margins);
 return state.map((s,i)=>{
   const next={...s,...m};
   if(o.paper!=='keep')next.paperSize=o.paper;
   if(o.orientation!=='keep')next.orientation=o.orientation;
   if(next.paperSize!==s.paperSize||next.orientation!==s.orientation){
     if(!sizes[s.paperSize]||!sizes[next.paperSize])throw Error('Section '+(i+1)+' có khổ đặc biệt; giữ nguyên khổ và hướng để bảo đảm khôi phục.');
     const [w,h]=sizes[next.paperSize];next.pageWidth=(next.orientation==='Landscape'?h:w)*cm;next.pageHeight=(next.orientation==='Landscape'?w:h)*cm;
   }
   if(o.wordDistance){next.headerDistance=dist(o.wordHeader);next.footerDistance=dist(o.wordFooter);}
   const keys=edit.filter(k=>!eq(s[k],next[k]));
   if(keys.length&&(next.pageWidth-next.leftMargin-next.rightMargin-(s.gutterPosition==='Top'?0:s.gutter)<36||next.pageHeight-next.topMargin-next.bottomMargin-(s.gutterPosition==='Top'?s.gutter:0)<36||next.headerDistance>next.topMargin||next.footerDistance>next.bottomMargin))throw Error('Section '+(i+1)+': lề hoặc khoảng cách đầu/chân trang không phù hợp.');
   return {i,before:s,next,keys};
 });
}
function queue(refs,plans,which){
 for(const x of plans){const p=refs[x.i].p,t=x[which];
  if(x.keys.includes('paperSize'))p.paperSize=t.paperSize;
  if(x.keys.includes('orientation')||x.keys.includes('paperSize'))p.orientation=t.orientation;
  for(const k of [...marginKeys,'headerDistance','footerDistance'])if(x.keys.includes(k))p[k]=t[k];
 }
}
async function rollback(c,original,plans,which){
 const cur=await read(c);
 if(cur.state.length!==original.length||cur.state.some((s,i)=>s.text!==original[i].text))throw Error('Nội dung hoặc section đã đổi; không ghi đè.');
 // Recompute actual changed geometry, including side effects from paper changes.
 const actual=plans.map(x=>({...x,keys:edit.filter(k=>!eq(cur.state[x.i][k],x[which][k]))}));
 queue(cur.refs,actual,which);await c.sync();const check=(await read(c)).state;
 const expected=original.map((s,i)=>plans.find(x=>x.i===i)?.[which]||s);
 if(!same(check,expected))throw Error('Khôi phục chưa khớp.');
 return check;
}
async function apply(c,o,confirm,loaded){
 const initial=await read(c);if(!loaded||!same(initial.state,loaded))throw Error('Tài liệu hoặc thiết lập đã đổi. Bấm Đọc lại.');
 const plans=plan(initial.state,o).filter(x=>x.keys.length);
 if(!plans.length)return {state:initial.state,message:'Không có thay đổi.'};
 if(!await confirm('Áp dụng thiết lập in cho '+plans.length+'/'+initial.state.length+' section Word? Không sửa nội dung hoặc bảng.'))return {state:initial.state,message:'Đã hủy.'};
 const fresh=await read(c);if(!same(initial.state,fresh.state))throw Error('Thiết lập đã đổi.');
 try{queue(fresh.refs,plans,'next');await c.sync();const after=(await read(c)).state,expected=initial.state.map((s,i)=>plans.find(x=>x.i===i)?.next||s);if(!same(after,expected))throw Error('Thiết lập đọc lại chưa khớp.');undo={before:initial.state,after,plans};return {state:after,message:'Đã xác minh '+plans.length+' section. Kiểm tra Ctrl+P.'};}
 catch(e){try{await rollback(c,initial.state,plans,'before');}catch(re){throw Error('Chưa xác minh được khôi phục Word: '+re.message+'. '+e.message);}throw Error('Đã khôi phục thiết lập Word sau lỗi: '+e.message);}
}
async function restore(c,confirm){
 if(!undo)throw Error('Chưa có lần áp dụng Word để khôi phục.');
 const u=undo,cur=await read(c);if(!same(cur.state,u.after))throw Error('Tài liệu hoặc thiết lập đã đổi; không ghi đè.');
 if(!await confirm('Khôi phục thiết lập '+u.plans.length+' section?'))return {state:cur.state,message:'Đã hủy.'};
 if(!same((await read(c)).state,u.after))throw Error('Thiết lập đã đổi.');
 try{const state=await rollback(c,u.before,u.plans,'before');undo=null;return {state,message:'Đã xác minh khôi phục Word.'};}
 catch(e){throw Error('Chưa xác minh được khôi phục Word. Kiểm tra Ctrl+P. '+e.message);}
}
return {read,apply,restore,plan};
})();