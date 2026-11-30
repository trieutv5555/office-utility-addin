const SmartFit=(()=>{
'use strict';
const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
const near=(a,b)=>Math.abs(a-b)<0.8;
const maxCells=200000,maxRows=2000,maxCols=150;
let undo=null;
function padding(scale){return scale>=95?.03:scale>=85?.05:scale>=75?.08:scale>=65?.10:.12;}
function padded(width,scale,safe){return safe?Math.ceil((width*(1+padding(scale))+2)*2)/2:width;}
function label(index){let s='';for(let n=index+1;n>0;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;}
function rectangle(r){return {r:r.rowIndex,c:r.columnIndex,rows:r.rowCount,cols:r.columnCount};}
const intersects=(start,count,i)=>i>=start&&i<start+count;
function valid(b){return b.rows>0&&b.cols>0&&b.rows<=maxRows&&b.cols<=maxCols&&b.rows*b.cols<=maxCells;}
function candidateWidth(old,fit,scale,safe,protectedColumn){if(!Number.isFinite(fit)||fit<=0)return old;const next=padded(fit,scale,safe);return protectedColumn?Math.max(old,next):next;}
function dataRuns(first,count,column,merges){
 const blocks=merges.filter(m=>intersects(m.c,m.cols,column)).sort((a,b)=>a.r-b.r);
 const runs=[];let start=first;
 for(const m of blocks){
   if(m.r>start)runs.push([start,m.r-start]);
   start=Math.max(start,m.r+m.rows);
 }
 if(start<first+count)runs.push([start,first+count-start]);
 return runs;
}
function printScales(rawZoom,page,geometry){
 const value=typeof rawZoom==='string'?parseZoom(rawZoom):rawZoom;
 const scale=Number(value?.scale);
 const configured=Number.isFinite(scale)&&scale>=10&&scale<=400?scale:null;
 const zoom=page.zoom?.scale?{horizontalFitToPages:1,verticalFitToPages:0}
   :page.zoom??{horizontalFitToPages:1,verticalFitToPages:0};
 return {configured,fit:PrintHelper.estimate(geometry,{...page,zoom})?.scale??null};
}
function parseZoom(value){try{return JSON.parse(value);}catch(_){return null;}}
function balanceWidths(columns,measures,scale,safe,available,fixedWidth=0){
 const widths=columns.map(column=>{
   const fit=measures.get(column.index);
   const max=candidateWidth(column.old,fit,scale,safe,column.protect);
   if(!safe)return {index:column.index,min:max,max};
   // Keep an existing compact wrapped column when all affected rows can be fitted.
   if(column.keepWrappedWidth&&max>column.old)return {index:column.index,min:column.old,max:column.old};
   const floor=Math.min(max,Math.ceil(Math.max(fit+Math.max(2,fit*.03),column.protect?column.old:0)*2)/2);
   return {index:column.index,min:floor,max};
 });
 // Expanding for an outlier must not worsen the whole table's horizontal fit.
 const oldWidth=columns.reduce((sum,x)=>sum+x.old,0)+fixedWidth;
 if(safe&&widths.reduce((sum,x)=>sum+x.min,0)+fixedWidth>Math.max(available,oldWidth)){
   for(const [i,width] of widths.entries()){
     if(width.min>columns[i].old){
       width.min=width.max=columns[i].old;
     }
   }
 }
 const minimum=widths.reduce((sum,x)=>sum+x.min,0);
 const extra=widths.reduce((sum,x)=>sum+x.max-x.min,0);
 const best=minimum+fixedWidth>0?Math.min(100,Math.floor(100*available/(minimum+fixedWidth)+1e-9)):100;
 const budget=best>0?available*100/best-fixedWidth:minimum;
 const fraction=extra>0?Math.min(1,Math.max(0,(budget-minimum)/extra)):0;
 return widths.map(x=>({index:x.index,width:x.min+Math.floor((x.max-x.min)*fraction*2+1e-9)/2}));
}

async function scan(c,opts){
 const ws=c.workbook.worksheets.getActiveWorksheet();ws.load('id,name');
 const used=ws.getUsedRangeOrNullObject();used.load('address,rowIndex,columnIndex,rowCount,columnCount');
 const pa=ws.pageLayout.getPrintAreaOrNullObject();pa.load('areaCount,address');
 const page=ws.pageLayout;page.load('paperSize,orientation,topMargin,bottomMargin,leftMargin,rightMargin,zoom');
 await c.sync();
 if(used.isNullObject)throw Error('Sheet không có dữ liệu.');
 const ub=rectangle(used);if(!valid(ub))throw Error('Vùng sử dụng quá lớn hoặc có định dạng thừa. Smart Fit giới hạn 2.000 hàng, 150 cột và 200.000 ô để bảo vệ hiệu năng.');
 let scope=used,printRange=null;
 if(!pa.isNullObject&&pa.areaCount===1){const areas=pa.areas;areas.load('items');await c.sync();printRange=areas.items[0];}
 if(opts.scope==='print'){if(!printRange)throw Error('Chưa đặt một vùng in liên tục. Chọn phạm vi khác.');scope=printRange;}
 else if(opts.scope==='selection')scope=c.workbook.getSelectedRange();
 else if(opts.scope==='manual'){scope=ws.getRange(PrintHelper.normalizeAddress(opts.address));}
 else if(opts.scope!=='used')throw Error('Phạm vi không hợp lệ.');
 scope.load('address,rowIndex,columnIndex,rowCount,columnCount,width,height');if(printRange&&printRange!==scope)printRange.load('address,width,height,columnIndex,columnCount');
 await c.sync();
 const sb=rectangle(scope);if(!valid(sb))throw Error('Chọn một vùng liên tục không quá 2.000 hàng, 150 cột và 200.000 ô.');
 // Only touch rows/columns intersecting used cells; measure all used cells on those axes.
 const cols=[],rows=[];
 for(let i=0;i<ub.cols;i++){const range=used.getColumn(i);range.load('columnHidden');range.format.load('columnWidth,wrapText,shrinkToFit,horizontalAlignment');cols.push({range,index:ub.c+i});}
 for(let i=0;i<ub.rows;i++){const range=used.getRow(i);range.load('rowHidden');range.format.load('rowHeight');rows.push({range,index:ub.r+i});}
 // Fail closed if merged layout cannot be inspected.
 if(typeof used.getMergedAreasOrNullObject!=='function')throw Error('Smart Fit cần ExcelApi 1.13 để kiểm tra ô gộp.');
 const merges=used.getMergedAreasOrNullObject();merges.load('areaCount');await c.sync();
 let merged=[];
 if(!merges.isNullObject){const ar=merges.areas;ar.load('items/rowIndex,items/columnIndex,items/rowCount,items/columnCount');await c.sync();merged=ar.items.map(rectangle);}
 used.load("text");await c.sync();
 const colState=cols.map(x=>{const f=x.range.format;
 const blocks=merged.filter(m=>intersects(m.c,m.cols,x.index));
 const runs=dataRuns(ub.r,ub.rows,x.index,blocks).filter(([r,n])=>used.text.slice(r-ub.r,r-ub.r+n).some(row=>String(row[x.index-ub.c]).trim()));
 return {index:x.index,old:f.columnWidth,hidden:x.range.columnHidden,runs,wrap:f.wrapText===true,merged:blocks.some(m=>m.cols===1)||!runs.length,protect:!blocks.length&&(f.wrapText!==false||f.shrinkToFit!==false||['Fill','Justify','Distributed','CenterAcrossSelection'].includes(f.horizontalAlignment)),inScope:intersects(sb.c,sb.cols,x.index)};});
 const rowState=rows.map(x=>({index:x.index,old:x.range.format.rowHeight,hidden:x.range.rowHidden,merged:merged.some(m=>intersects(m.r,m.rows,x.index)),inScope:intersects(sb.r,sb.rows,x.index)}));
 const finite=x=>typeof x.hidden==='boolean'&&(x.hidden||Number.isFinite(x.old)&&x.old>0);
 if(!colState.every(finite)||!rowState.every(finite))throw Error('Không đọc được kích thước hàng/cột để khôi phục an toàn.');
 const colTargets=colState.filter(x=>opts.columns&&x.inScope&&!x.hidden&&!x.merged),rowTargets=rowState.filter(x=>opts.rows&&x.inScope&&!x.hidden&&!x.merged);
 const fittedRows=new Set(rowTargets.map(x=>x.index));
 for(const column of colTargets){
   column.keepWrappedWidth=column.wrap&&column.runs.every(([start,count])=>
     used.text.slice(start-ub.r,start-ub.r+count).every((row,i)=>
       !String(row[column.index-ub.c]).trim()||fittedRows.has(start+i)));
 }
 const pageData={paperSize:page.paperSize,orientation:page.orientation,margins:[page.topMargin,page.bottomMargin,page.leftMargin,page.rightMargin],zoom:PrintHelper.zoom(page.zoom)};
 const metric=printRange||scope,geometry={width:metric.width,height:metric.height};
 const scales=printScales(page.zoom,pageData,geometry);
 const snap={id:ws.id,name:ws.name,address:scope.address,used:used.address,cols:colState,rows:rowState,merged,scale:scales.fit,configuredScale:scales.configured,page:pageData,metric:metric.address,geometry,opts};
 return {ws,scope,metric,printRange,cols,rows,colTargets,rowTargets,snap};
}
async function analyze(c,opts){
 if(!opts.columns&&!opts.rows)throw Error('Chọn ít nhất một loại kích thước.');
 const s=await scan(c,opts);return {snap:s.snap,columns:s.colTargets.length,rows:s.rowTargets.length,skippedColumns:s.snap.cols.filter(x=>x.inScope&&(x.hidden||x.merged)).length,skippedRows:s.snap.rows.filter(x=>x.inScope&&(x.hidden||x.merged)).length};
}
function refs(s,kind){return kind==='cols'?s.cols:s.rows;}
function prop(kind){return kind==='cols'?'columnWidth':'rowHeight';}
function queue(s,kind,states){const p=prop(kind),by=new Map(refs(s,kind).map(x=>[x.index,x.range]));for(const x of states)if(!x.hidden&&by.has(x.index))by.get(x.index).format[p]=x.old;}
async function dimensions(c,s){for(const kind of ['cols','rows'])for(const x of refs(s,kind))x.range.format.load(prop(kind));s.metric.load('width,height');await c.sync();return Object.fromEntries(['cols','rows'].map(kind=>[kind,refs(s,kind).map(x=>({index:x.index,old:x.range.format[prop(kind)],hidden:s.snap[kind].find(y=>y.index===x.index).hidden}))]));}
function equivalent(a,b){return ['cols','rows'].every(k=>a[k].length===b[k].length&&a[k].every((x,i)=>x.index===b[k][i].index&&x.hidden===b[k][i].hidden&&(x.hidden||Number.isFinite(x.old)&&Number.isFinite(b[k][i].old)&&near(x.old,b[k][i].old))));}
async function apply(c,preview){
 const s=await scan(c,preview.snap.opts);if(!same(s.snap,preview.snap))throw Error('Sheet, phạm vi hoặc kích thước đã thay đổi. Hãy phân tích lại.');
 const {opts}=s.snap;if(!s.colTargets.length&&!s.rowTargets.length)throw Error('Không có hàng/cột đủ điều kiện.');
 const colsBy=new Map(s.cols.map(x=>[x.index,x.range])),rowsBy=new Map(s.rows.map(x=>[x.index,x.range]));
 const prior={cols:s.snap.cols,rows:s.snap.rows};
 let after;
 // Native AutoFit mutates geometry: only run after explicit confirmation. Save all used row heights, including automatic changes caused by columns.
 undo=null;
 try{
   const fitMap=new Map();
   const passes=Math.max(0,...s.colTargets.map(x=>x.runs.length));
   for(let i=0;i<passes;i++){
     const ranges=[];
     for(const x of s.colTargets){
       if(!x.runs[i])continue;
       const [row,count]=x.runs[i],range=s.ws.getRangeByIndexes(row,x.index,count,1);
       range.format.autofitColumns();range.format.load('columnWidth');
       ranges.push([x.index,range]);
     }
     await c.sync();
     for(const [index,range] of ranges){
       const width=range.format.columnWidth;
       if(!Number.isFinite(width)||width<=0)throw Error('Không đo được chiều rộng cột '+label(index)+'.');
       fitMap.set(index,Math.max(fitMap.get(index)||0,width));
     }
   }
   const metric=s.printRange||s.scope;
   const inPrint=x=>intersects(metric.columnIndex,metric.columnCount,x.index);
   const printed=s.colTargets.filter(inPrint);
   const fixedWidth=s.snap.geometry.width-printed.reduce((sum,x)=>sum+x.old,0);
   const scale=s.snap.scale??75;
   const paper=PrintHelper.printableSize(s.snap.page);
   const horizontalPages=s.snap.page.zoom?.horizontalFitToPages||1;
   const areaWidth=paper?paper.width*horizontalPages:Infinity;
   const widths=[
     ...balanceWidths(printed,fitMap,scale,opts.safe,areaWidth,fixedWidth),
     ...balanceWidths(s.colTargets.filter(x=>!inPrint(x)),fitMap,scale,opts.safe,Infinity)
   ];
   for(const x of widths)colsBy.get(x.index).format.columnWidth=x.width;
   // Keep all non-selected/merged/hidden row heights; selected rows are fitted separately.
   for(const x of s.snap.rows)if(!x.hidden&&!s.rowTargets.some(y=>y.index===x.index))rowsBy.get(x.index).format.rowHeight=x.old;
   for(const x of s.rowTargets)rowsBy.get(x.index).format.autofitRows();
   const measured=await dimensions(c,s);
   for(const x of s.rowTargets){const h=measured.rows.find(y=>y.index===x.index).old;if(!Number.isFinite(h)||h<=0)throw Error('Không đo được chiều cao hàng.');rowsBy.get(x.index).format.rowHeight=opts.safe?Math.max(x.old,Math.min(409,Math.ceil((h*1.05+2)*2)/2)):h;}
   after=await dimensions(c,s);
   if(!after.cols.every(x=>x.hidden||Number.isFinite(x.old)&&x.old>0)||!after.rows.every(x=>x.hidden||Number.isFinite(x.old)&&x.old>0))throw Error('Kích thước sau Fit không hợp lệ.');
   // Re-read and protect untouched axes.
   for(const kind of ['cols','rows'])for(const x of prior[kind]){const selected=(kind==='cols'?s.colTargets:s.rowTargets).some(y=>y.index===x.index);const actual=after[kind].find(y=>y.index===x.index);if(!selected&&!x.hidden&&!near(actual.old,x.old))throw Error('Phát hiện kích thước ngoài phạm vi thay đổi.');}
 }catch(e){
   try{queue(s,'cols',prior.cols);await c.sync();queue(s,'rows',prior.rows);const check=await dimensions(c,s);if(!equivalent(prior,check))throw Error('Chưa khớp');}catch(_){throw Error('Smart Fit lỗi và chưa xác minh được khôi phục. Hãy kiểm tra bảng trước khi lưu. '+e.message);}
   throw Error('Smart Fit lỗi; đã khôi phục kích thước. '+e.message);
 }
 undo={id:s.snap.id,used:s.snap.used,before:prior,after,opts};
 const changes=kind=>after[kind].filter((x,i)=>!x.hidden&&!near(x.old,prior[kind][i].old)).map(x=>({label:kind==='cols'?label(x.index):String(x.index+1),before:prior[kind].find(y=>y.index===x.index).old,after:x.old}));
 const scales=printScales({scale:s.snap.configuredScale},s.snap.page,{width:s.metric.width,height:s.metric.height});
 return {columns:changes('cols'),rows:changes('rows'),configuredScale:scales.configured,fitBefore:s.snap.scale,fitScale:scales.fit};
}
async function restore(c,confirm){
 if(!undo)throw Error('Chưa có lần Smart Fit để khôi phục trong phiên.');
 const saved=undo,ws=c.workbook.worksheets.getActiveWorksheet();ws.load('id');
 const used=ws.getUsedRangeOrNullObject();used.load('address');await c.sync();
 if(ws.id!==saved.id||used.address!==saved.used)throw Error('Sheet hoặc vùng sử dụng đã thay đổi.');
 // Read current dimensions by saved indices, independent of current selection.
 const s={cols:saved.after.cols.map(x=>({index:x.index,range:ws.getRange(label(x.index)+':'+label(x.index))})),rows:saved.after.rows.map(x=>({index:x.index,range:ws.getRange((x.index+1)+':'+(x.index+1))}))};
 async function readNow(){for(const k of ['cols','rows'])for(const x of s[k]){x.range.load(k==='cols'?'columnHidden':'rowHidden');x.range.format.load(prop(k));}await c.sync();return Object.fromEntries(['cols','rows'].map(k=>[k,s[k].map(x=>({index:x.index,old:x.range.format[prop(k)],hidden:x.range[k==='cols'?'columnHidden':'rowHidden']}))]));}
 if(!equivalent(await readNow(),saved.after))throw Error('Kích thước đã thay đổi sau Smart Fit. Không ghi đè.');
 if(!await confirm('Khôi phục chiều rộng cột và chiều cao hàng trước Smart Fit?'))return 'Đã hủy.';
 if(!equivalent(await readNow(),saved.after))throw Error('Kích thước đã thay đổi.');
 queue(s,'cols',saved.before.cols);await c.sync();queue(s,'rows',saved.before.rows);await c.sync();
 if(!equivalent(await readNow(),saved.before))throw Error('Chưa xác minh được khôi phục hoàn toàn.');
 undo=null;return 'Đã khôi phục kích thước trước Smart Fit.';
}
return {balanceWidths,printScales,padding,padded,candidateWidth,analyze,apply,restore};
})();