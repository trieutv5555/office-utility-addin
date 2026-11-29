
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
function nav(view){if(busy||!HOST||(view==='gps'&&HOST!=='Excel'))return;for(const id of ['home','gps-view','print-view'])document.getElementById(id).hidden=id!==(view==='home'?'home':view+'-view');setStatus('');}
const ACTIONS={'xl-gps':()=>GPS.run(),'xl-gps-toggle':()=>GPS.toggleSettings(),'xl-gps-add':()=>GPS.add(),'xl-gps-reset':()=>GPS.resetDefaults(),'xl-gps-save':()=>GPS.save(),'xl-gps-clear':()=>GPS.clear(),
'g-word-autofit':()=>Word.run(c=>PrintTools.autoFitTables(c,val('g-fit-scope'),val('g-fit-mode'),supports,officeConfirm,checked('g-fit-normalize'))),
'print-apply':()=>{const o={paper:val('print-paper'),orientation:val('print-orientation'),margins:Object.fromEntries(['top','bottom','left','right'].map(k=>[k,val('print-'+k)])),zoom:val('print-zoom'),scale:val('print-scale'),area:val('print-area'),horizontal:checked('print-horizontal'),vertical:checked('print-vertical'),fit:checked('print-word-fit')};return HOST==='Excel'?Excel.run(c=>PrintTools.excel(c,o,supports,officeConfirm)):Word.run(c=>PrintTools.word(c,o,supports,officeConfirm));}};
async function run(btn){if(busy||!ACTIONS[btn.dataset.action])return;busy=true;const buttons=[...document.querySelectorAll('[data-action],[data-nav]')];buttons.forEach(b=>b.disabled=true);setStatus('Đang xử lý…');try{setStatus(await ACTIONS[btn.dataset.action]());}catch(e){console.error(e);setStatus('Không thực hiện được: '+(e.message||e),true);}finally{busy=false;buttons.forEach(b=>b.disabled=false);}}
Office.onReady(info=>{HOST=info.host===Office.HostType.Excel?'Excel':info.host===Office.HostType.Word?'Word':null;document.querySelectorAll('[data-host]').forEach(el=>el.hidden=el.dataset.host!==HOST);if(!HOST){$('#host-label').textContent='Hãy mở trong Excel hoặc Word.';return;}document.documentElement.dataset.host=HOST;$('#host-label').textContent=HOST==='Excel'?'Microsoft Excel':'Microsoft Word';if(HOST==='Excel')GPS.init();document.querySelectorAll('[data-nav]').forEach(b=>b.addEventListener('click',()=>nav(b.dataset.nav)));document.querySelectorAll('[data-action]').forEach(b=>b.addEventListener('click',()=>run(b)));$('#print-preset').addEventListener('change',()=>{const p=PrintTools.presets[val('print-preset')];if(p)['top','bottom','left','right'].forEach((k,i)=>document.getElementById('print-'+k).value=p[i]);});['top','bottom','left','right'].forEach(k=>document.getElementById('print-'+k).addEventListener('input',()=>$('#print-preset').value='custom'));$('#print-zoom').addEventListener('change',()=>$('#scale-wrap').hidden=val('print-zoom')!=='scale');nav('home');});