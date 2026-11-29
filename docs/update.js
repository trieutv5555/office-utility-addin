const UpdateHelper=(()=>{
'use strict';
function parts(v){return typeof v==='string'&&/^\d+\.\d+\.\d+$/.test(v)?v.split('.').map(Number):null;}
function newer(remote,local){const a=parts(remote),b=parts(local);if(!a||!b)return false;for(let i=0;i<3;i++){if(a[i]!==b[i])return a[i]>b[i];}return false;}
function freshUrl(base,version,nonce){const u=new URL(base);u.searchParams.set('v',version);u.searchParams.set('_reload',String(nonce));return u.href;}
function init(isBusy,confirm){
 const version=document.getElementById('app-version').textContent.trim().replace(/^Phiên bản\s+/,'');
 const status=document.getElementById('update-status'),check=document.getElementById('update-check'),reload=document.getElementById('update-reload');
 let latest=null,checking=false,last=0;
 async function probe(manual=false){
   if(checking)return;checking=true;last=Date.now();check.disabled=true;
   if(manual)status.textContent='Đang kiểm tra phiên bản…';
   try{
     const url=new URL('version.json',location.href);url.searchParams.set('_',String(Date.now()));
     const response=await fetch(url.href,{cache:'no-store',credentials:'same-origin'});
     if(!response.ok)throw Error('HTTP '+response.status);
     const data=await response.json();if(!parts(data.version))throw Error('Phiên bản không hợp lệ');
     latest=newer(data.version,version)?data.version:null;reload.hidden=!latest;
     status.textContent=latest?'Có phiên bản '+latest+'. Tải lại để cập nhật.':(manual?'Đang dùng phiên bản mới nhất.':'');
   }catch(e){if(manual)status.textContent='Chưa kiểm tra được bản mới. Có thể thử tải lại giao diện.';}
   finally{checking=false;check.disabled=false;}
 }
 async function refresh(){
   if(isBusy()){status.textContent='Hãy hoàn tất thao tác đang chạy trước khi tải lại.';return;}
   if(!await confirm('Tải lại tiện ích'+(latest?' lên '+latest:'')+'? Các đề xuất chưa áp dụng và dữ liệu khôi phục trong phiên sẽ mất; file Office và cài đặt GPS đã lưu không bị xóa.'))return;
   if(isBusy())return;
   location.replace(freshUrl(location.href,latest||version,Date.now()));
 }
 check.addEventListener('click',()=>probe(true));reload.addEventListener('click',refresh);
 document.getElementById('update-force').addEventListener('click',refresh);
 document.addEventListener('visibilitychange',()=>{if(!document.hidden&&Date.now()-last>60000)probe();});
 setInterval(()=>{if(!document.hidden&&!isBusy())probe();},120000);
 probe();
}
return {newer,freshUrl,init};
})();