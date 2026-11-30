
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
'print-apply':()=>{const o={paper:val('print-paper'),orientation:val('print-orientation'),margins:Object.fromEntries(['top','bottom','left','right'].map(k=>[k,val('print-'+k)])),zoom:val('print-zoom'),scale:val('print-scale'),area:val('print-area'),horizontal:checked('print-horizontal'),vertical:checked('print-vertical'),fit:checked('print-word-fit')};return HOST==='Excel'?Excel.run(c=>PrintTools.excel(c,o,supports,officeConfirm)):Word.run(c=>PrintTools.word(c,o,supports,officeConfirm));}};

let analysis=null;
function requirePrint(){if(!supports('ExcelApi','1.9'))throw Error('Cần ExcelApi 1.9.');}
function selectedChanges(){return [...document.querySelectorAll('#print-changes input:checked')].map(x=>x.value);}
function showValue(k,v){if(v===null)return 'Chưa đặt';if(k==='margins')return v.map(x=>(x*2.54/72).toFixed(2)).join(' / ')+' cm';if(k==='zoom')return v.scale?v.scale+'%':v.horizontalFitToPages+' ngang / '+(v.verticalFitToPages||'tự do')+' dọc';if(k==='orientation')return v==='Landscape'?'Ngang':'Dọc';if(typeof v==='boolean')return v?'Bật':'Tắt';return String(v);}
function reductionTail(){return checked('print-reduce-manual')?Number(val('print-reduce-tail')):0;}
function refreshEstimate(){
 if(!analysis)return;
 const ids=selectedChanges(),o=PrintHelper.target(analysis.a,analysis.p,ids),geom=ids.includes('area')?analysis.a:analysis.baseline,base=analysis.baseline||analysis.a,before=PrintHelper.estimate(base,base),e=PrintHelper.estimate(geom,o);
 const wrap=$('#print-reduce-wrap'),cb=$('#print-reduce-rows'),manual=$('#print-reduce-manual'),manualWrap=$('#print-reduce-manual-wrap');
 const canManual=!ids.length&&geom.address===analysis.a.address&&Array.isArray(analysis.reduction?.rows)&&e?.wide===1&&e.tall<=2&&!(o.zoom?.verticalFitToPages>0);
 manualWrap.hidden=!canManual;if(!canManual)manual.checked=false;
 $('#print-reduce-tail-wrap').hidden=!manual.checked;
 const tail=reductionTail();
 const result=geom.address!==analysis.a.address?{proposal:null,reason:'Vùng in chưa được chọn để áp dụng.'}:manual.checked&&(!Number.isInteger(tail)||tail<1)?{proposal:null,reason:'Nhập số hàng cuối nằm trên trang 2.'}:PrintHelper.reductionCheck(geom,o,analysis.reduction,tail);
 const reduction=result.proposal;
 wrap.hidden=!reduction;if(!reduction)cb.checked=false;
 $('#print-reduce-status').textContent=reduction?'Có khả năng thu gọn hàng để giảm trang thừa.':'Dồn trang: '+result.reason+(!canManual&&e?.tall===1?' Bỏ chọn các thay đổi thiết lập in để thử theo Ctrl+P hiện tại.':'');
 $('#print-reduce-diagnostics').textContent=PrintHelper.reductionStats(analysis.reduction);
 if(reduction)$('#print-reduce-info').textContent='Phần tràn '+(tail?'theo số hàng đã nhập':'ước tính')+': '+reduction.overflow+'%. '+reduction.rows+' hàng có thể đo AutoFit; cần giảm khoảng '+Math.ceil(reduction.need)+' pt tổng cộng. Chỉ giảm vừa đủ, không thấp hơn AutoFit cộng đệm; không giảm Scale. Nếu không đủ khoảng trống, tự khôi phục hàng.';
 $('#print-estimate').textContent=e?(before?'Hiện tại '+before.scale+'% → ':'')+'Dự kiến '+e.scale+'%, '+e.wide+' trang ngang, '+(reduction&&cb.checked?(tail?'thử dồn 2 → 1 trang theo Ctrl+P':'2 → 1 trang dọc (nếu AutoFit đủ an toàn)'):e.tall+' trang dọc')+'. Tận dụng chiều rộng vùng in: '+e.utilization+'%.'+(before&&e.scale<before.scale?' Cảnh báo: tỷ lệ giảm.':'')+(e.scale<65?' Cảnh báo chữ nhỏ: cân nhắc thu gọn cột thủ công hoặc chia trang ngang.':''):'Không đủ dữ liệu ước tính với tỷ lệ hiện tại; tỷ lệ A4 đề xuất chỉ để tham khảo.';
}
function manualAddress(){return PrintHelper.joinAddress(val('print-from'),val('print-to'));}
function areaPreview(){
 const preview=$('#print-area-preview');
 try{preview.textContent='Vùng in: '+manualAddress();}catch(_){preview.textContent='Nhập đủ hai địa chỉ ô hợp lệ.';}
}
function areaInputMode(){
 const mode=val('print-area-mode');
 $('#print-manual-wrap').hidden=mode!=='manual';
 $('#print-selection-hint').hidden=mode!=='selection';
 areaPreview();
}
function renderPlan(){
 const {a,p}=analysis;
 $('#print-goal').value=analysis.mode||'balanced';const choices=$('#print-margin-choice');choices.replaceChildren();const auto=document.createElement('option');auto.value='auto';auto.textContent='Tự động – '+p.rec.best.label;choices.append(auto);for(const x of p.rec.options){const opt=document.createElement('option');opt.value=x.id;opt.textContent=x.label+' · '+showValue('orientation',x.orientation)+' · '+x.estimate.scale+'% · '+x.estimate.tall+' trang';choices.append(opt);}choices.value=analysis.profile||'auto';$('#print-reason').textContent=p.rec.reason;
 $('#print-area-choice').hidden=false;
 const base=analysis.baseline||a,areaMode=analysis.areaMode;
 $('#print-area-current').textContent='Vùng in hiện tại: '+(base.area?base.address.split('!').pop():'Chưa đặt');
 $('#print-area-mode').querySelector('[value=keep]').disabled=!base.area;
 const ends=PrintHelper.splitAddress(analysis.manual||a.address);$('#print-from').value=ends.from;$('#print-to').value=ends.to;
 $('#print-area-mode').value=areaMode;areaInputMode();
 $('#print-summary').textContent=a.name+' · '+a.address+' · '+a.columns+' cột'+(a.visibleColumns===null?' (chưa xác định cột ẩn)':a.visibleColumns!==a.columns?' ('+a.visibleColumns+' hiển thị)':'')+', '+a.rows+' dòng. A4 dọc '+p.rec.portrait.estimate.scale+'%, ngang '+p.rec.landscape.estimate.scale+'% (lề tốt nhất từng hướng). Đề xuất: '+showValue('orientation',p.rec.best.orientation)+' · '+p.rec.best.label+'.'+(a.zoom===null?' Không đọc được tỷ lệ hiện tại: giữ nguyên co giãn để bảo đảm khả năng khôi phục. Có thể đặt co giãn bằng thiết lập thủ công.':'');
 const root=$('#print-changes');root.replaceChildren();$('#print-reduce-rows').checked=false;$('#print-reduce-manual').checked=false;$('#print-reduce-tail').value='';
 if(['manual','selection'].includes(analysis.areaMode)){const warning=document.createElement('p');warning.className='hint';const w=analysis.warnings;warning.textContent=w===null?'Chưa kiểm tra được ô gộp. Hãy xem trước để tránh cắt nội dung.':w.length?'Cảnh báo: vùng in cắt ngang ô gộp '+w.slice(0,5).join(', ')+(w.length>5?'…':'')+'. Không tự mở rộng vùng.':'Hãy kiểm tra vùng nhập không bỏ sót nội dung báo cáo.';root.append(warning);}
 for(const x of p.changes){const label=document.createElement('label'),cb=document.createElement('input'),span=document.createElement('span');label.className='check';cb.type='checkbox';cb.value=x.id;cb.checked=true;if(analysis.manual&&x.id==='area'){cb.dataset.requiredArea='true';}span.textContent=x.label+': '+showValue(x.id,x.old)+' → '+showValue(x.id,x.next);cb.addEventListener('change',refreshEstimate);label.append(cb,span);root.append(label);}
 if(!p.changes.length){const msg=document.createElement('p');msg.textContent='Không cần thay đổi thiết lập hiện tại theo các tiêu chí ước tính.';root.append(msg);}$('#print-proposal').hidden=false;refreshEstimate();
}
ACTIONS['print-analyze']=async()=>{requirePrint();analysis=null;$('#print-proposal').hidden=true;analysis=await Excel.run(c=>PrintHelper.analyze(c));renderPlan();return 'Đã phân tích; chưa thay đổi tài liệu.';};
ACTIONS['print-reanalyze-area']=async()=>{requirePrint();if(!analysis)throw Error('Hãy phân tích trước.');const previous=analysis.baseline||analysis.a;const manual=val('print-area-mode')==='manual'?manualAddress():null;const areaMode=val('print-area-mode');const next=await Excel.run(c=>PrintHelper.analyze(c,manual,analysis.mode,analysis.profile,areaMode));if(next.a.id!==previous.id||next.a.name!==previous.name)throw Error('Sheet đã thay đổi. Bấm Fix Print Layout lại.');analysis=next;renderPlan();return 'Đã phân tích lại vùng in; chưa thay đổi tài liệu.';};
function changeGoal(reset){
 if(!analysis||busy)return;
 const mode=val('print-goal'),profile=reset?'auto':val('print-margin-choice');
 analysis={...analysis,mode,profile,p:PrintHelper.plan(analysis.a,analysis.proposedArea,mode,profile)};
 // Keep pending manual address edits; do not silently discard them when choosing a profile.
 const areaMode=val('print-area-mode'),from=val('print-from'),to=val('print-to');
 renderPlan();$('#print-area-mode').value=areaMode;$('#print-from').value=from;$('#print-to').value=to;areaInputMode();
 setStatus('Đã tính lại đề xuất; chưa thay đổi tài liệu.');
}
ACTIONS['print-cancel']=()=>{analysis=null;$('#print-proposal').hidden=true;return 'Đã huỷ; không thay đổi.';};
ACTIONS['print-confirm']=async()=>{requirePrint();if(!analysis)throw Error('Hãy phân tích trước.');if(val('print-area-mode')!==analysis.areaMode||(analysis.areaMode==='manual'&&manualAddress()!==analysis.manual))throw Error('Vùng in đã sửa. Bấm Phân tích lại vùng in trước.');const ids=selectedChanges();if(!$('#print-reduce-wrap').hidden&&checked('print-reduce-rows'))ids.push('reduceRows');if(!ids.length)return 'Chưa chọn thay đổi.';if(ids.includes('reduceRows')&&!await officeConfirm('Cho phép đo AutoFit và thu gọn hàng vừa đủ để dồn trang? Chiều cao cả hàng sẽ thay đổi; nếu không đủ khoảng trống an toàn sẽ khôi phục hàng.'))return 'Đã hủy.';const tail=ids.includes('reduceRows')?reductionTail():0;const result=await Excel.run(c=>PrintHelper.apply(c,analysis,ids,tail));analysis=null;$('#print-proposal').hidden=true;return result;};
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
Office.onReady(info=>{HOST=info.host===Office.HostType.Excel?'Excel':info.host===Office.HostType.Word?'Word':null;document.querySelectorAll('[data-host]').forEach(el=>el.hidden=el.dataset.host!==HOST);if(!HOST){$('#host-label').textContent='Hãy mở trong Excel hoặc Word.';return;}document.documentElement.dataset.host=HOST;$('#host-label').textContent=HOST==='Excel'?'Microsoft Excel':'Microsoft Word';if(HOST==='Excel'){GPS.init();const preset=$('#print-preset');for(const [v,label] of [['economy','Tiết kiệm giấy (1 cm)'],['balanced','Cân đối (1,5 cm)']]){const opt=document.createElement('option');opt.value=v;opt.textContent=label;preset.insertBefore(opt,preset.lastElementChild);}preset.querySelector('[value=narrow]').textContent='Lề hẹp (1,27 cm)';}document.querySelectorAll('[data-nav]').forEach(b=>b.addEventListener('click',()=>nav(b.dataset.nav)));document.querySelectorAll('[data-action]').forEach(b=>b.addEventListener('click',()=>run(b)));$('#print-preset').addEventListener('change',()=>{const p=PrintTools.presets[val('print-preset')];if(p)['top','bottom','left','right'].forEach((k,i)=>document.getElementById('print-'+k).value=p[i]);});['top','bottom','left','right'].forEach(k=>document.getElementById('print-'+k).addEventListener('input',()=>$('#print-preset').value='custom'));$('#print-zoom').addEventListener('change',()=>$('#scale-wrap').hidden=val('print-zoom')!=='scale');$('#print-area-mode').addEventListener('change',areaInputMode);for(const id of ['print-from','print-to']){const field=document.getElementById(id);field.addEventListener('input',()=>{const start=field.selectionStart,end=field.selectionEnd;field.value=field.value.toUpperCase();if(start!==null)field.setSelectionRange(start,end);areaPreview();});field.addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();run(document.querySelector('[data-action="print-reanalyze-area"]'));}});}$('#print-reduce-rows').addEventListener('change',refreshEstimate);$('#print-reduce-manual').addEventListener('change',()=>{$('#print-reduce-rows').checked=false;refreshEstimate();});$('#print-reduce-tail').addEventListener('input',()=>{$('#print-reduce-rows').checked=false;refreshEstimate();});$('#print-goal').addEventListener('change',()=>changeGoal(true));$('#print-margin-choice').addEventListener('change',()=>changeGoal(false));for(const id of ['smart-scope','smart-mode','smart-columns','smart-rows','smart-from','smart-to'])document.getElementById(id).addEventListener('change',invalidateSmart);for(const id of ['wordfix-paper','wordfix-orientation','wordfix-margin','wordfix-headers'])document.getElementById(id).addEventListener('change',invalidateWordfix);nav('home');UpdateHelper.init(()=>busy,officeConfirm);});