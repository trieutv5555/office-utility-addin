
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
 const views={home:['Excel','Word'],gps:['Excel'],wordprint:['Word'],setup:['Excel','Word'],autofit:['Word']};
 if(busy||!HOST||!Object.prototype.hasOwnProperty.call(views,view)||!views[view].includes(HOST))return;
 for(const key of Object.keys(views))document.getElementById(key==='home'?'home':key+'-view').hidden=key!==view;
 setStatus('');window.scrollTo(0,0);
}
const ACTIONS={'xl-gps':()=>GPS.run(),'xl-gps-toggle':()=>GPS.toggleSettings(),'xl-gps-add':()=>GPS.add(),'xl-gps-reset':()=>GPS.resetDefaults(),'xl-gps-save':()=>GPS.save(),'xl-gps-clear':()=>GPS.clear(),
'g-word-autofit':()=>Word.run(c=>PrintTools.autoFitTables(c,val('g-fit-scope'),val('g-fit-mode'),supports,officeConfirm,checked('g-fit-normalize'))),
'print-apply':async()=>{const o=setupOptions();if(HOST==='Word')return Word.run(c=>PrintTools.word(c,o,supports,officeConfirm));if(!supports('ExcelApi','1.9'))throw Error('Cần ExcelApi 1.9.');if(!setupLoaded)throw Error('Bấm Đọc thiết lập hiện tại trước khi áp dụng.');const scope=val('setup-scope'),ids=selectedSheetIds();const result=await Excel.run(c=>scope==='current'?PageSetup.applyExcel(c,o,officeConfirm,setupLoaded):PageSetup.applyBatch(c,o,officeConfirm,setupLoaded,scope,ids,setupSheets.filter(x=>x.visibility==='Visible').map(x=>x.id)));renderSetup(result.state);return result.message;}};

function quickAddress(prefix){
 const from=val(prefix+'-from').trim(),to=val(prefix+'-to').trim();
 return to||(from&&from.toUpperCase()!=='A1')?PrintHelper.joinAddress(from,to):null;
}
let setupLoaded=null,setupSheets=[];
function selectedSheetIds(){return [...document.querySelectorAll('#setup-sheet-list input:checked')].map(x=>x.value);}
function sheetCount(){const n=selectedSheetIds().length;$('#setup-selected-count').textContent=n+' sheet';$('#setup-batch-note').textContent=(val('setup-scope')==='all'?setupSheets.filter(x=>x.visibility==='Visible').length+' sheet không ẩn.':n+' sheet được chọn.')+' Dùng thông số trong form; vùng in và tiêu đề lặp được giữ riêng nếu chọn Giữ nguyên.';}
function renderSheets(){const root=$('#setup-sheet-list');root.replaceChildren();for(const s of setupSheets.filter(x=>x.visibility==='Visible')){const label=document.createElement('label'),cb=document.createElement('input'),text=document.createElement('span');label.className='check';cb.type='checkbox';cb.value=s.id;cb.checked=s.id===setupLoaded?.id;text.textContent=s.name;label.append(cb,text);root.append(label);cb.addEventListener('change',sheetCount);}sheetCount();}
function scopeChange(){const mode=val('setup-scope'),batch=mode!=='current';$('#setup-sheet-picker').hidden=mode!=='selected';$('#setup-batch-note').hidden=!batch;$('#setup-advanced-batch-wrap').hidden=!batch;$('#print-area').querySelector('[value=selection]').disabled=batch;if(batch&&val('print-area')==='selection')$('#print-area').value='keep';setupVisibility();sheetCount();}
ACTIONS['setup-select-all']=()=>{document.querySelectorAll('#setup-sheet-list input').forEach(x=>x.checked=true);sheetCount();return '';};
ACTIONS['setup-select-none']=()=>{document.querySelectorAll('#setup-sheet-list input').forEach(x=>x.checked=false);sheetCount();return '';};
function setupOptions(){return {paper:val('print-paper'),orientation:val('print-orientation'),marginPreset:val('print-preset'),margins:Object.fromEntries(['top','bottom','left','right'].map(k=>[k,val('print-'+k)])),zoom:val('print-zoom'),scale:val('print-scale'),pagesWide:val('print-pages-wide'),pagesTall:val('print-pages-tall'),area:val('print-area'),areaAddress:val('print-area')==='manual'?quickAddress('setup'):null,titleRows:val('print-title-rows'),titleRowsMode:val('print-title-rows-mode'),titleColumns:val('print-title-cols'),titleColumnsMode:val('print-title-cols-mode'),centerHorizontally:checked('print-horizontal'),centerVertically:checked('print-vertical'),printGridlines:checked('print-grid'),printHeadings:checked('print-headings'),blackAndWhite:checked('print-bw'),printOrder:val('print-order'),batchAdvanced:checked('setup-advanced-batch'),fit:checked('print-word-fit')};}
function setupVisibility(){
 $('#setup-area-wrap').hidden=val('print-area')!=='manual';$('#scale-wrap').hidden=val('print-zoom')!=='scale';$('#pages-wrap').hidden=val('print-zoom')!=='pages';$('#custom-print-margins').hidden=val('print-preset')!=='custom';$('#title-rows-wrap').hidden=val('print-title-rows-mode')!=='set';$('#title-cols-wrap').hidden=val('print-title-cols-mode')!=='set';
}
function renderSetup(s){
 setupLoaded=s;const set=(id,v)=>document.getElementById(id).value=v;
 set('print-paper',[...$('#print-paper').options].some(x=>x.value===s.paperSize)?s.paperSize:'keep');set('print-orientation',s.orientation);
 const m=['top','bottom','left','right'].map(k=>s[k+'Margin']*2.54/72);const preset=Object.entries(PrintTools.presets).find(([_,v])=>v.every((x,i)=>Math.abs(x-m[i])<.01));set('print-preset',preset?preset[0]:'keep');['top','bottom','left','right'].forEach((k,i)=>set('print-'+k,m[i].toFixed(3)));
 const z=s.zoom;let mode='keep';if(z?.scale){mode='scale';set('print-scale',z.scale);}else if(z){const w=z.horizontalFitToPages,h=z.verticalFitToPages;mode=w===1&&h===0?'wide':w===0&&h===1?'tall':w===1&&h===1?'all':'pages';set('print-pages-wide',w);set('print-pages-tall',h);}
 set('print-zoom',mode);set('print-area','keep');set('setup-from','A1');set('setup-to','');if(s.area?.length===1){try{const a=PrintHelper.splitAddress(s.area[0]);set('setup-from',a.from);set('setup-to',a.to);}catch(_){}}
 set('print-title-rows-mode','keep');set('print-title-cols-mode','keep');set('print-title-rows',s.titleRows||'');set('print-title-cols',s.titleColumns||'');
 for(const [id,k] of [['print-horizontal','centerHorizontally'],['print-vertical','centerVertically'],['print-grid','printGridlines'],['print-headings','printHeadings'],['print-bw','blackAndWhite']])document.getElementById(id).checked=s[k];set('print-order',s.printOrder);
 $('#setup-current').textContent=s.name+' · '+(s.area?.join('; ')||'Chưa đặt vùng in');$('#setup-current').title='Lề: '+m.map(x=>x.toFixed(2)).join(' / ')+' cm';$('#setup-title-summary').textContent=(s.titleRows?'H '+s.titleRows:'')+(s.titleColumns?' · C '+s.titleColumns:'')||'Không';setupVisibility();
}
ACTIONS['setup-read']=async()=>{if(!supports('ExcelApi','1.9'))throw Error('Cần ExcelApi 1.9.');setupLoaded=null;const data=await Excel.run(async c=>({s:(await PageSetup.readExcel(c)).s,sheets:await PageSetup.listSheets(c)}));setupSheets=data.sheets;renderSetup(data.s);$('#setup-scope').value='current';$('#setup-advanced-batch').checked=false;renderSheets();scopeChange();return 'Đã đọc thiết lập in hiện tại.';};
ACTIONS['setup-restore']=async()=>{const result=await Excel.run(c=>PageSetup.restoreExcel(c,officeConfirm));renderSetup(result.state);return result.message;};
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
Office.onReady(info=>{HOST=info.host===Office.HostType.Excel?'Excel':info.host===Office.HostType.Word?'Word':null;document.querySelectorAll('[data-host]').forEach(el=>el.hidden=el.dataset.host!==HOST);if(!HOST){$('#host-label').textContent='Hãy mở trong Excel hoặc Word.';return;}document.documentElement.dataset.host=HOST;if(HOST==='Word'){$('#print-paper').value='A4';$('#print-preset').value='normal';$('#print-paper').querySelector('[value="A5"],option[data-host="Excel"]')?.remove();}$('#host-label').textContent=HOST==='Excel'?'Microsoft Excel':'Microsoft Word';if(HOST==='Excel'){GPS.init();const preset=$('#print-preset');for(const [v,label] of [['economy','Tiết kiệm giấy (1 cm)'],['balanced','Cân đối (1,5 cm)']]){const opt=document.createElement('option');opt.value=v;opt.textContent=label;preset.insertBefore(opt,preset.lastElementChild);}preset.querySelector('[value=narrow]').textContent='Lề hẹp (1,27 cm)';}document.querySelectorAll('[data-nav]').forEach(b=>b.addEventListener('click',()=>{nav(b.dataset.nav);if(HOST==='Excel'&&b.dataset.nav==='setup'&&!busy)run(document.querySelector('[data-action="setup-read"]'));}));document.querySelectorAll('[data-action]').forEach(b=>b.addEventListener('click',()=>run(b)));$('#print-preset').addEventListener('change',()=>{const preset=val('print-preset');$('#custom-print-margins').hidden=preset!=='custom';const p=PrintTools.presets[preset];if(p)['top','bottom','left','right'].forEach((k,i)=>document.getElementById('print-'+k).value=p[i]);});['top','bottom','left','right'].forEach(k=>document.getElementById('print-'+k).addEventListener('input',()=>$('#print-preset').value='custom'));for(const id of ['print-area','print-zoom','print-title-rows-mode','print-title-cols-mode'])document.getElementById(id).addEventListener('change',setupVisibility);$('#setup-scope').addEventListener('change',scopeChange);setupVisibility();for(const id of ['wordfix-paper','wordfix-orientation','wordfix-margin','wordfix-headers'])document.getElementById(id).addEventListener('change',invalidateWordfix);nav('home');UpdateHelper.init(()=>busy,officeConfirm);});