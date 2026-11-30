const PrintProfiles=(()=>{
'use strict';
const key=host=>'office-utility.print-profiles.v1.'+host;
const common=['paper','orientation','marginPreset','margins'];
const excel=['zoom','scale','pagesWide','pagesTall','centerHorizontally','centerVertically','printGridlines','printHeadings','blackAndWhite','printOrder','batchAdvanced'];
const word=['wordDistance','wordHeader','wordFooter'];
function clean(host,o){if(!['Excel','Word'].includes(host))throw Error('Host không hợp lệ.');return Object.fromEntries([...common,...(host==='Excel'?excel:word)].filter(k=>Object.prototype.hasOwnProperty.call(o,k)).map(k=>[k,o[k]]));}
function list(host,store){const raw=store.getItem(key(host));if(!raw)return [];let a;try{a=JSON.parse(raw)}catch(_){throw Error('Cấu hình in đã lưu không đọc được.');}if(!Array.isArray(a)||a.length>10)throw Error('Cấu hình in không hợp lệ.');return a.filter(x=>typeof x.name==='string'&&x.name.length<=40&&x.options&&typeof x.options==='object').map(x=>({name:x.name,options:clean(host,x.options)}));}
function save(host,name,o,store){name=String(name).trim();if(!name||name.length>40||/[\x00-\x1f]/.test(name))throw Error('Tên cấu hình từ 1 đến 40 ký tự.');let a=list(host,store);const old=a.findIndex(x=>x.name===name);const item={name,options:clean(host,o)};if(old>=0)a[old]=item;else{if(a.length>=10)throw Error('Tối đa 10 cấu hình mỗi ứng dụng.');a.push(item);}store.setItem(key(host),JSON.stringify(a));return a;}
function remove(host,name,store){const a=list(host,store).filter(x=>x.name!==name);store.setItem(key(host),JSON.stringify(a));return a;}
return {clean,list,save,remove};
})();