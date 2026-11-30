const PrintTools=(()=>{'use strict'; function pageFitWidth(p,columnCount){
   if(columnCount!==1||![p.pageWidth,p.leftMargin,p.rightMargin,p.gutter].every(Number.isFinite))return null;
   if(p.gutter<0||p.leftMargin<0||p.rightMargin<0||!['Left','Right','Top'].includes(p.gutterPosition))return null;
   const width=p.pageWidth-p.leftMargin-p.rightMargin-(p.gutterPosition==='Top'?0:p.gutter);
   return width>=36&&width<=2000?width:null;
 }
 async function autoFitTables(c,scope,mode,supports,confirm,normalize=false){
   const labels={Window:'vừa chiều rộng trang',Content:'vừa nội dung',FixedSize:'cố định chiều rộng cột'};
   if(!Object.prototype.hasOwnProperty.call(labels,mode)||!['all','current'].includes(scope))throw Error('Tùy chọn AutoFit không hợp lệ.');
   const desktop=supports('WordApiDesktop','1.4'),geometry=supports('WordApiDesktop','1.3'),base=supports('WordApi','1.3');
   if(!base)throw Error('AutoFit bảng yêu cầu WordApi 1.3.');
   if(mode!=='Window'&&!desktop)throw Error('Chế độ này yêu cầu WordApiDesktop 1.4. Hãy cập nhật Word hoặc chọn Vừa chiều rộng trang.');
   let tables;
   if(scope==='all'){
     const collection=c.document.body.tables;
     collection.load('items/nestingLevel');await c.sync();tables=collection.items.slice();
   }else{
     const parent=c.document.getSelection().parentTableOrNullObject;
     parent.load('nestingLevel');await c.sync();tables=parent.isNullObject?[]:[parent];
   }
   const skipped=tables.filter(t=>t.nestingLevel!==1).length;
   tables=tables.filter(t=>t.nestingLevel===1);
   if(!tables.length)return skipped?'Không xử lý riêng bảng lồng.':scope==='all'?'Không có bảng trong nội dung chính.':'Đặt con trỏ bên trong bảng cần chỉnh.';
   const strict=mode==='Window'&&normalize;
   const plans=tables.map((table,i)=>({table,i:i+1,target:null}));
   if(strict&&geometry){
     // Resolve section for each table; do not assume all pages have identical margins.
     for(const p of plans){p.sections=p.table.getRange('Whole').sections;p.sections.load('items');}
     await c.sync();
     for(const p of plans){
       if(p.sections.items.length!==1)continue;
       p.setup=p.sections.items[0].pageSetup;
       p.setup.load('pageWidth,leftMargin,rightMargin,gutter,gutterPosition');
       p.columns=p.setup.textColumns;p.columns.load('items');
     }
     await c.sync();
     for(const p of plans)if(p.setup)p.target=pageFitWidth(p.setup,p.columns.items.length);
   }
   if(!await confirm('Áp dụng '+labels[mode]+' cho '+tables.length+' bảng? '+(strict?'Căn trái bảng; đặt chiều rộng theo lề trang khi xác định được. Không đổi lề trang hoặc liên kết Excel.':'Chỉ thay đổi bố cục bảng.')))return 'Đã huỷ.';
   for(const p of plans){
     if(strict)p.table.alignment='Left';
     if(desktop)p.table.autoFitBehavior(mode);
     else p.table.autoFitWindow();
   }
   await c.sync();
   if(strict){
     for(const p of plans)if(p.target!==null)p.table.width=p.target;
     if(plans.some(p=>p.target!==null))await c.sync();
   }
   for(const p of plans)p.table.load('width,alignment');
   await c.sync();
   const verified=plans.filter(p=>p.target!==null&&Number.isFinite(p.table.width)&&Math.abs(p.table.width-p.target)<=1&&p.table.alignment==='Left').length;
   const mismatches=plans.filter(p=>p.target!==null&&!(Number.isFinite(p.table.width)&&Math.abs(p.table.width-p.target)<=1&&p.table.alignment==='Left'));
   const unknown=plans.filter(p=>p.target===null).length;
   if(strict){
     return 'Đã gửi AutoFit cho '+tables.length+' bảng Word; '+verified+' bảng đạt chiều rộng mục tiêu (theo API)'+(mismatches.length?'; '+mismatches.length+' bảng chưa đạt: '+mismatches.map(p=>p.i).join(', '):'')+(unknown?'; '+unknown+' bảng chỉ dùng AutoFit do chưa xác định được chiều rộng trang':'')+(skipped?'; bỏ qua '+skipped+' bảng lồng':'')+'. Không xử lý đối tượng Excel liên kết.';
   }
   return 'Đã AutoFit '+tables.length+' bảng Word: '+labels[mode]+(skipped?'; bỏ qua '+skipped+' bảng lồng':'')+'. Không xử lý đối tượng Excel liên kết.';
 }
 function marginPoints(raw){
   const out={};
   for(const k of ['top','bottom','left','right']){
     const s=String(raw[k]??'').trim().replace(',','.');
     if(!/^\d+(?:\.\d+)?$/.test(s))throw Error('Nhập lề hợp lệ theo cm.');
     const n=Number(s);
     if(n<0.5||n>5)throw Error('Mỗi lề phải từ 0,5 đến 5 cm.');
     out[k+'Margin']=n*72/2.54;
   }
   return out;
 }

const presets={normal:[2,2,2.5,2],admin:[2,2,3,1.5],narrow:[1.27,1.27,1.27,1.27],economy:[1,1,1,1],balanced:[1.5,1.5,1.5,1.5]};
function zoomOptions(mode,scale){if(mode==='keep')return null;if(mode==='wide')return {horizontalFitToPages:1,verticalFitToPages:0};if(mode==='all')return {horizontalFitToPages:1,verticalFitToPages:1};if(mode==='tall')return {horizontalFitToPages:0,verticalFitToPages:1};if(mode==='scale'&&/^\d+$/.test(String(scale).trim())&&Number(scale)>=10&&Number(scale)<=400)return {scale:Number(scale)};throw Error('Tỷ lệ in phải là số nguyên từ 10 đến 400%.');}
function validate(o){if(!['A4','A3','Letter','Legal'].includes(o.paper)||!['keep','Portrait','Landscape'].includes(o.orientation))throw Error('Khổ giấy hoặc hướng giấy không hợp lệ.');return marginPoints(o.margins);}
function titleRowsAddress(value){
 const raw=String(value??'').trim();
 if(!raw)return null;
 const match=/^\$?([1-9]\d{0,6})(?:\s*:\s*\$?([1-9]\d{0,6}))?$/.exec(raw);
 if(!match||Number(match[2]||match[1])>1048576||Number(match[1])>Number(match[2]||match[1]))throw Error('Nhập hàng tiêu đề hợp lệ, ví dụ 4 hoặc 4:5.');
 return '$'+match[1]+':$'+(match[2]||match[1]);
}
async function excel(c,o,supports,confirm){
 if(!supports('ExcelApi','1.9'))throw Error('Cần ExcelApi 1.9.');
 const m=validate(o),z=zoomOptions(o.zoom,o.scale),titles=titleRowsAddress(o.titleRows);
 if(!['keep','used','selection','manual'].includes(o.area))throw Error('Vùng in không hợp lệ.');
 const ws=c.workbook.worksheets.getActiveWorksheet();ws.load('name');
 let range=null;if(o.area==='used')range=ws.getUsedRangeOrNullObject(true);if(o.area==='selection')range=c.workbook.getSelectedRange();if(o.area==='manual'){
   if(o.areaAddress)range=ws.getRange(PrintHelper.normalizeAddress(o.areaAddress));
   else{
     const existing=ws.pageLayout.getPrintAreaOrNullObject();existing.load('areaCount');await c.sync();
     if(existing.isNullObject)range=ws.getUsedRangeOrNullObject(true);
   }
 }
 if(range)range.load('address');await c.sync();
 if(range&&range.isNullObject)throw Error('Sheet không có dữ liệu để đặt vùng in.');
 if(!await confirm('Áp dụng thiết lập in cho sheet '+ws.name+(range?' — vùng in '+range.address:' — giữ vùng in hiện tại')+(titles?' — lặp hàng '+titles.replace(/\$/g,''):'')+'? Không đổi dữ liệu.'))return 'Đã huỷ.';
 const p=ws.pageLayout;p.paperSize=o.paper;if(o.orientation!=='keep')p.orientation=o.orientation;
 p.topMargin=m.topMargin;p.bottomMargin=m.bottomMargin;p.leftMargin=m.leftMargin;p.rightMargin=m.rightMargin;
 if(z)p.zoom=z;p.centerHorizontally=!!o.horizontal;p.centerVertically=!!o.vertical;if(range)p.setPrintArea(range);if(titles)p.setPrintTitleRows(titles);
 await c.sync();return 'Đã áp dụng thiết lập in cho '+ws.name+(range?'; vùng in '+range.address:'')+'. Kiểm tra Ctrl+P trước khi in.';
}
async function word(c,o,supports,confirm){
 if(!supports('WordApiDesktop','1.3'))throw Error('Cần WordApiDesktop 1.3.');
 if(!['keep','A4','A3','Letter','Legal'].includes(o.paper)||!['keep','Portrait','Landscape'].includes(o.orientation))throw Error('Khổ giấy hoặc hướng giấy không hợp lệ.');
 const m=o.marginPreset==='keep'?{}:marginPoints(o.margins),sections=c.document.sections;sections.load('items');await c.sync();
 const setups=sections.items.map(s=>s.pageSetup);if(!setups.length)return 'Không có section.';
 for(const p of setups)p.load('orientation');await c.sync();
 if(!await confirm('Áp dụng khổ '+o.paper+' và lề cho '+setups.length+' section? Bố cục và số trang có thể thay đổi.'))return 'Đã huỷ.';
 for(const p of setups){const orientation=p.orientation;if(o.paper!=='keep')p.paperSize=o.paper;if(o.orientation!=='keep'||o.paper!=='keep')p.orientation=o.orientation==='keep'?orientation:o.orientation;for(const k of Object.keys(m))p[k]=m[k];}
 await c.sync();let result='Đã áp dụng thiết lập in cho '+setups.length+' section.';
 if(o.fit){try{result+=' '+await autoFitTables(c,'all','Window',supports,async()=>true,true);}catch(e){result+=' AutoFit chưa hoàn tất: '+(e.message||e);}}
 return result+' Kiểm tra Ctrl+P trước khi in.';
}
return {presets,titleRowsAddress,zoomOptions,marginPoints,pageFitWidth,autoFitTables,excel,word};})();