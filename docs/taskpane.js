
/* In-pane confirmation: native browser dialogs are unavailable in Office. */
function officeConfirm(message) {
  return new Promise(resolve => {
    const overlay=document.createElement('div');
    overlay.style.cssText='position:fixed;inset:0;z-index:2147483647;background:rgba(0,0,0,.45);display:flex;align-items:center;justify-content:center;padding:12px;';
    const panel=document.createElement('div');
    panel.style.cssText='background:#fff;color:#222;padding:16px;border-radius:8px;width:100%;max-width:340px;box-shadow:0 4px 24px #0004;';
    panel.setAttribute('role','alertdialog');panel.setAttribute('aria-modal','true');panel.setAttribute('aria-label','Xác nhận thao tác');
    const title=document.createElement('strong');title.textContent='Xác nhận thao tác';
    const p=document.createElement('p');p.textContent=message;
    const buttons=document.createElement('div');buttons.style.cssText='display:flex;gap:8px;justify-content:flex-end;';
    const cancel=document.createElement('button'),ok=document.createElement('button');
    cancel.type=ok.type='button';cancel.textContent='Huỷ';ok.textContent='Tiếp tục';ok.style.cssText='background:#107c41;color:white;';
    const previous=document.activeElement;
    function finish(value){document.removeEventListener('keydown',key,true);overlay.remove();if(previous&&previous.focus&&!previous.disabled)previous.focus();resolve(value);}
    function key(e){if(e.key==='Escape'){e.preventDefault();e.stopPropagation();finish(false);}else if(e.key==='Tab'){e.preventDefault();(document.activeElement===cancel?ok:cancel).focus();}}
    cancel.addEventListener('click',()=>finish(false));ok.addEventListener('click',()=>finish(true));
    buttons.append(cancel,ok);panel.append(title,p,buttons);overlay.append(panel);document.body.append(overlay);document.addEventListener('keydown',key,true);cancel.focus();
  });
}

let HOST=null,busy=false;const $=s=>document.querySelector(s);
function setStatus(msg,error=false){$('#status').textContent=msg||'';$('#status').classList.toggle('error',error);}
const val=id=>document.getElementById(id).value,checked=id=>document.getElementById(id).checked,supports=(set,v)=>Office.context.requirements.isSetSupported(set,v);
function nav(view){
 const views={home:['Excel','Word'],gps:['Excel'],smart:['Excel'],print:['Excel'],wordprint:['Word'],setup:['Excel','Word'],autofit:['Word']};
 if(busy||!HOST||!Object.prototype.hasOwnProperty.call(views,view)||!views[view].includes(HOST))return;
 for(const key of Object.keys(views))document.getElementById(key==='home'?'home':key+'-view').hidden=key!==view;
 setStatus('');window.scrollTo(0,0);
}
const ACTIONS={'xl-gps':()=>GPS.run(),'xl-gps-toggle':()=>GPS.toggleSettings(),'xl-gps-add':()=>GPS.add(),'xl-gps-reset':()=>GPS.resetDefaults(),'xl-gps-save':()=>GPS.save(),'xl-gps-clear':()=>GPS.clear(),
'g-word-autofit':()=>Word.run(c=>PrintTools.autoFitTables(c,val('g-fit-scope'),val('g-fit-mode'),supports,officeConfirm,checked('g-fit-normalize'))),
'print-apply':()=>{const o={paper:val('print-paper'),orientation:val('print-orientation'),margins:Object.fromEntries(['top','bottom','left','right'].map(k=>[k,val('print-'+k)])),zoom:val('print-zoom'),scale:val('print-scale'),area:val('print-area'),areaAddress:val('print-area')==='manual'?quickAddress('setup'):null,titleRows:val('print-title-rows'),horizontal:checked('print-horizontal'),vertical:checked('print-vertical'),fit:checked('print-word-fit')};return HOST==='Excel'?Excel.run(c=>PrintTools.excel(c,o,supports,officeConfirm)):Word.run(c=>PrintTools.word(c,o,supports,officeConfirm));}};

function requirePrint(){if(!supports('ExcelApi','1.9'))throw Error('Cần ExcelApi 1.9.');}
function quickAddress(prefix){
 const from=val(prefix+'-from').trim(),to=val(prefix+'-to').trim();
 return to||(from&&from.toUpperCase()!=='A1')?PrintHelper.joinAddress(from,to):null;
}
ACTIONS['print-quick']=async()=>{
 requirePrint();
 const direction=val('quick-orientation');
 const manual=quickAddress('print');
 return Excel.run(async c=>{
   const preview=await PrintHelper.analyze(c,manual,'balanced','auto',null,direction);
   const ids=preview.p.changes.map(change=>change.id);
   if(!ids.length)return PrintHelper.describe(preview.a);
   if(preview.warnings?.length)throw Error('Vùng in cắt qua ô gộp '+preview.warnings[0]+'. Hãy mở rộng vùng in.');
   const current=PrintHelper.estimate(preview.baseline,preview.baseline);
   const proposed=PrintHelper.estimate(preview.a,PrintHelper.target(preview.a,preview.p,ids));
   if(!proposed||proposed.scale<65||(direction==='auto'&&current&&current.wide===1&&preview.a.address===preview.baseline.address&&proposed.scale<current.scale-(current.tall===2&&proposed.tall===1?5:3))){
     throw Error('Tỷ lệ in chưa phù hợp để áp dụng tự động. Có thể chỉnh trong Thiết lập trang in.');
   }
   return PrintHelper.apply(c,preview,ids);
 });
};
ACTIONS['print-restore']=async()=>{requirePrint();return Excel.run(c=>PrintHelper.restore(c,officeConfirm));};

let smartPreview=null;
function smartOptions(){return {scope:val('smart-scope'),address:val('smart-scope')==='manual'?PrintHelper.joinAddress(val('smart-from'),val('smart-to')):null,safe:val('smart-mode')==='safe',columns:checked('smart-columns'),rows:checked('smart-rows')};}
function invalidateSmart(){smartPreview=null;$('#smart-proposal').hidden=true;$('#smart-result').hidden=true;$('#smart-manual').hidden=val('smart-scope')!=='manual';}
ACTIONS['smart-analyze']=async()=>{if(!supports('ExcelApi','1.13'))throw Error('Cần ExcelApi 1.13.');invalidateSmart();smartPreview=await Excel.run(c=>SmartFit.analyze(c,smartOptions()));const p=smartPreview;$('#smart-summary').textContent=p.snap.address+' · '+p.columns+' cột, '+p.rows+' hàng đủ điều kiện. Bỏ qua '+p.skippedColumns+' cột, '+p.skippedRows+' hàng ẩn hoặc có ô gộp. Tỷ lệ hiện tại: '+(p.snap.scale===null?'chưa xác định':p.snap.scale+'%')+'. Chưa thay đổi kích thước; Excel sẽ đo AutoFit sau khi xác nhận.';$('#smart-proposal').hidden=false;return 'Đã phân tích phạm vi.';};
ACTIONS['smart-apply']=async()=>{if(!smartPreview||JSON.stringify(smartOptions())!==JSON.stringify(smartPreview.snap.opts))throw Error('Hãy phân tích lại.');if(!await officeConfirm('Smart Fit sẽ thay đổi kích thước toàn hàng/cột trên sheet. Tiếp tục?'))return 'Đã hủy.';const p=await Excel.run(c=>SmartFit.apply(c,smartPreview));smartPreview=null;$('#smart-proposal').hidden=true;const root=$('#smart-result');root.replaceChildren();const title=document.createElement('p');title.textContent='Đã thay đổi '+p.columns.length+' cột, '+p.rows.length+' hàng. Scale ước tính: '+(p.before??'?')+'% → '+(p.after??'?')+'%.';root.append(title);for(const [name,items] of [['Cột',p.columns],['Hàng',p.rows]]){if(!items.length)continue;const details=document.createElement('details'),summary=document.createElement('summary');summary.textContent=name+' ('+items.length+')';details.append(summary);for(const item of items){const line=document.createElement('p');line.textContent=item.label+': '+item.before.toFixed(1)+' → '+item.after.toFixed(1)+' pt';details.append(line);}root.append(details);}root.hidden=false;return 'Đã áp dụng. Kiểm tra Ctrl+P để xác nhận nội dung đầy đủ.';};
ACTIONS['smart-restore']=async()=>{const result=await Excel.run(c=>SmartFit.restore(c,officeConfirm));invalidateSmart();return result;};
let wordfix=null;
function wordfixOptions(){return {paper:val('wordfix-paper'),orientation:val('wordfix-orientation'),margin:val('wordfix-margin'),headers:checked('wordfix-headers')};}
function invalidateWordfix(){wordfix=null;$('#wordfix-proposal').hidden=true;}
function requireWordfix(){if(!supports('WordApiDesktop','1.3')||!supports('WordApi','1.3'))throw Error('Cần WordApiDesktop 1.3 và WordApi 1.3.');}
function wordfixValue(v){if(typeof v==='number')return v+' dòng';return v.paperSize+' · '+(v.orientation==='Landscape'?'Ngang':'Dọc')+' · '+['topMargin','bottomMargin','leftMargin','rightMargin'].map(k=>(v[k]*2.54/72).toFixed(2)).join(' / ')+' cm';}
function renderWordfix(){
 const {p}=wordfix;$('#wordfix-summary').textContent=p.sections.length+' section · '+p.changes.length+' đề xuất · '+p.warnings.length+' lưu ý.';
 const sections=$('#wordfix-sections'),warnings=$('#wordfix-warnings'),changes=$('#wordfix-changes');sections.replaceChildren();warnings.replaceChildren();changes.replaceChildren();
 for(const s of p.sections){const line=document.createElement('p');line.textContent='Section '+s.index+' · '+s.tables+' bảng · '+wordfixValue(s.old)+(s.before!==null&&s.after!==null?' · vùng soạn thảo '+Math.round(s.before)+' → '+Math.round(s.after)+' pt':'');sections.append(line);}
 if(p.warnings.length){const details=document.createElement('details'),sum=document.createElement('summary');sum.textContent='Lưu ý ('+p.warnings.length+')';details.append(sum);for(const w of p.warnings){const line=document.createElement('p');line.textContent=(w.section?'Section '+w.section+': ':'')+w.message;details.append(line);}warnings.append(details);}
 for(const x of p.changes){const label=document.createElement('label'),cb=document.createElement('input'),span=document.createElement('span');label.className='check';cb.type='checkbox';cb.value=x.id;cb.checked=x.checked;span.textContent=x.label+': '+wordfixValue(x.old)+' → '+wordfixValue(x.next);label.append(cb,span);changes.append(label);}
 if(!p.changes.length){const msg=document.createElement('p');msg.textContent='Chưa có thay đổi được đề xuất với các tùy chọn hiện tại.';changes.append(msg);}
 $('#wordfix-proposal').hidden=false;
}
ACTIONS['wordfix-analyze']=async()=>{requireWordfix();invalidateWordfix();const opts=wordfixOptions();wordfix=await Word.run(c=>WordPrintHelper.analyze(c,opts));renderWordfix();return 'Đã phân tích, chưa thay đổi tài liệu.';};
ACTIONS['wordfix-cancel']=()=>{invalidateWordfix();return 'Đã hủy.';};
ACTIONS['wordfix-apply']=async()=>{requireWordfix();if(!wordfix||JSON.stringify(wordfixOptions())!==JSON.stringify(wordfix.o))throw Error('Hãy phân tích lại.');const ids=[...document.querySelectorAll('#wordfix-changes input:checked')].map(x=>x.value);if(!ids.length)return 'Chưa chọn thay đổi.';const preview=wordfix;if(!await officeConfirm('Áp dụng '+ids.length+' nhóm thay đổi? Bố cục và số trang có thể thay đổi. Chỉ chọn lặp dòng đầu nếu đó thực sự là tiêu đề bảng.'))return 'Đã hủy.';const result=await Word.run(c=>WordPrintHelper.apply(c,preview,ids));invalidateWordfix();return result;};
ACTIONS['wordfix-restore']=async()=>{requireWordfix();const result=await Word.run(c=>WordPrintHelper.restore(c,officeConfirm));invalidateWordfix();return result;};
async function run(btn){if(busy||!ACTIONS[btn.dataset.action])return;busy=true;const buttons=[...document.querySelectorAll('[data-action],[data-nav]')];buttons.forEach(b=>b.disabled=true);setStatus('Đang xử lý…');try{setStatus(await ACTIONS[btn.dataset.action]());}catch(e){console.error(e);setStatus('Không thực hiện được: '+(e.message||e),true);}finally{busy=false;buttons.forEach(b=>b.disabled=false);}}
Office.onReady(info=>{HOST=info.host===Office.HostType.Excel?'Excel':info.host===Office.HostType.Word?'Word':null;document.querySelectorAll('[data-host]').forEach(el=>el.hidden=el.dataset.host!==HOST);if(!HOST){$('#host-label').textContent='Hãy mở trong Excel hoặc Word.';return;}document.documentElement.dataset.host=HOST;$('#host-label').textContent=HOST==='Excel'?'Microsoft Excel':'Microsoft Word';if(HOST==='Excel'){GPS.init();const preset=$('#print-preset');for(const [v,label] of [['economy','Tiết kiệm giấy (1 cm)'],['balanced','Cân đối (1,5 cm)']]){const opt=document.createElement('option');opt.value=v;opt.textContent=label;preset.insertBefore(opt,preset.lastElementChild);}preset.querySelector('[value=narrow]').textContent='Lề hẹp (1,27 cm)';}document.querySelectorAll('[data-nav]').forEach(b=>b.addEventListener('click',()=>nav(b.dataset.nav)));document.querySelectorAll('[data-action]').forEach(b=>b.addEventListener('click',()=>run(b)));$('#print-preset').addEventListener('change',()=>{const p=PrintTools.presets[val('print-preset')];if(p)['top','bottom','left','right'].forEach((k,i)=>document.getElementById('print-'+k).value=p[i]);});['top','bottom','left','right'].forEach(k=>document.getElementById('print-'+k).addEventListener('input',()=>$('#print-preset').value='custom'));$('#print-area').addEventListener('change',()=>$('#setup-area-wrap').hidden=val('print-area')!=='manual');$('#print-zoom').addEventListener('change',()=>$('#scale-wrap').hidden=val('print-zoom')!=='scale');for(const id of ['print-from','print-to'])document.getElementById(id).addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();run(document.querySelector('[data-action="print-quick"]'));}});for(const id of ['smart-scope','smart-mode','smart-columns','smart-rows','smart-from','smart-to'])document.getElementById(id).addEventListener('change',invalidateSmart);for(const id of ['wordfix-paper','wordfix-orientation','wordfix-margin','wordfix-headers'])document.getElementById(id).addEventListener('change',invalidateWordfix);nav('home');UpdateHelper.init(()=>busy,officeConfirm);});