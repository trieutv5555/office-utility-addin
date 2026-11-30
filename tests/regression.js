const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');const root=path.join(__dirname,'../docs');const read=f=>fs.readFileSync(path.join(root,f),'utf8');for(const f of ['gps.js','print.js','taskpane.js'])new Function(read(f));const P=new Function(read('print.js')+'\nreturn PrintTools;')();const GPS=new Function(read('gps.js')+'\nreturn GPS;')();async function main(){assert.deepEqual(P.zoomOptions('wide'),{horizontalFitToPages:1,verticalFitToPages:0});assert.deepEqual(P.zoomOptions('scale','85'),{scale:85});assert.throws(()=>P.zoomOptions('scale','9'));assert.throws(()=>P.marginPoints({top:'',bottom:2,left:3,right:2}));assert.equal(P.pageFitWidth({pageWidth:600,leftMargin:40,rightMargin:50,gutter:10,gutterPosition:'Left'},1),500);const opts={paper:'A4',orientation:'Landscape',margins:{top:2,bottom:2,left:2.5,right:2},zoom:'wide',area:'used',horizontal:true,vertical:false};const layout={setPrintArea(r){this.area=r.address},setPrintTitleRows(r){this.titleRows=r}};const range={address:'Sheet1!A1:M236',load(){}};const ws={name:'Sheet1',load(){},pageLayout:layout,getUsedRangeOrNullObject(){return range}};const ctx={workbook:{worksheets:{getActiveWorksheet(){return ws}}},sync:async()=>{}};await P.excel(ctx,opts,()=>true,async()=>false);assert.equal(layout.paperSize,undefined);await P.excel(ctx,opts,()=>true,async()=>true);assert.equal(layout.paperSize,'A4');assert.equal(layout.area,range.address);assert.equal(layout.centerHorizontally,true);await P.excel(ctx,{...opts,titleRows:'4:5'},()=>true,async()=>true);assert.equal(layout.titleRows,'$4:$5');await assert.rejects(()=>P.excel(ctx,{...opts,titleRows:'5:4'},()=>true,async()=>true));assert.equal(layout.titleRows,'$4:$5');const p={orientation:'Portrait',load(){}};await P.word({document:{sections:{items:[{pageSetup:p}],load(){}}},sync:async()=>{}},opts,()=>true,async()=>true);assert.equal(p.orientation,'Landscape');assert.equal(p.paperSize,'A4');assert.equal(typeof GPS.calculate,'function');assert.equal(read('taskpane.html'),read('index.html'));console.log('GPS module and print MVP simulation passed');}main().catch(e=>{console.error(e);process.exitCode=1});
const H=new Function(read('print-helper.js')+'\nreturn PrintHelper;')();const sample={"id":"x","name":"S","address":"S!A1:M236","area":null,"width":820,"height":2500,"columns":13,"rows":236,"paperSize":"Letter","orientation":"Portrait","margins":[50,50,50,50],"zoom":{"scale":100},"centerHorizontally":false,"centerVertically":false};const proposal=H.plan(sample);assert.equal(proposal.rec.best.orientation,'Landscape');assert.equal(H.target(sample,proposal,[]).paperSize,'Letter');assert.equal(H.target(sample,proposal,['paperSize']).paperSize,'A4');assert.equal(H.recommend({...sample,width:300,columns:15}).best.orientation,'Portrait');

for(const [input,expected] of [[{"scale":100,"horizontalFitToPages":null,"verticalFitToPages":null},{"scale":100}],[{"scale":null,"horizontalFitToPages":1,"verticalFitToPages":null},{"horizontalFitToPages":1,"verticalFitToPages":0}],[{"scale":null,"horizontalFitToPages":null,"verticalFitToPages":2},{"horizontalFitToPages":0,"verticalFitToPages":2}],[{"scale":0,"horizontalFitToPages":"1","verticalFitToPages":"0"},{"horizontalFitToPages":1,"verticalFitToPages":0}],[{},null],[null,null],["{\"scale\":85}",{"scale":85}],[{"scale":false,"horizontalFitToPages":0,"verticalFitToPages":0},null]])assert.deepEqual(H.zoom(input),expected);
const unknownZoom={...sample,zoom:null};assert.equal(H.estimate(unknownZoom,unknownZoom),null);assert.ok(!H.plan(unknownZoom).changes.some(x=>x.id==='zoom'));

const screenshotCase={"id":"x","name":"S","address":"S!A1:P59","area":"S!A1:P59","width":877.5561531467043,"height":950,"columns":16,"rows":59,"paperSize":"A4","orientation":"Landscape","margins":[28.913385826771652,28.913385826771652,21.543307086614174,21.543307086614174],"zoom":{"horizontalFitToPages":1,"verticalFitToPages":0},"centerHorizontally":true,"centerVertically":false};const narrowExisting=H.plan(screenshotCase);assert.equal(narrowExisting.changes.length,0);assert.equal(narrowExisting.rec.best.label,'Lề hiện tại');assert.equal(narrowExisting.rec.current.scale,91);const largerMargins={...screenshotCase,margins:[2,2,2.5,2].map(x=>x*72/2.54)};const improved=H.plan(largerMargins);assert.ok(improved.rec.best.estimate.scale>improved.rec.current.scale);assert.ok(improved.rec.best.margins.every(x=>x>=72/2.54));assert.ok(H.plan({...screenshotCase,zoom:null}).changes.every(x=>x.id!=='zoom'&&x.id!=='margins'));assert.deepEqual(H.target(largerMargins,improved,[]).margins,largerMargins.margins);

assert.equal(H.normalizeAddress('$a$1:$p$50'),'A1:P50');for(const v of ['Q50:A1','XFE1','A1048577','A:A','Sheet2!A1:P50','A1,B2',''])assert.throws(()=>H.normalizeAddress(v));

const narrowManual={"id":"s","name":"S","address":"S!A1:D51","area":null,"width":210,"height":950,"columns":4,"visibleColumns":3,"rows":51,"paperSize":"A4","orientation":"Landscape","margins":[28.913385826771652,28.913385826771652,21.543307086614174,21.543307086614174],"zoom":{"scale":94},"centerHorizontally":false,"centerVertically":false};assert.equal(H.recommend(narrowManual).best.orientation,'Portrait');assert.equal(H.recommend({...narrowManual,height:300}).best.orientation,'Portrait');assert.ok(H.plan(narrowManual).changes.some(x=>x.id==='orientation'));assert.ok(H.cutsMerge({row:0,col:0,bottom:51,right:4},{row:0,col:1,bottom:2,right:7}));assert.ok(!H.cutsMerge({row:0,col:0,bottom:51,right:4},{row:0,col:1,bottom:2,right:3}));

const wideProfile={...screenshotCase,margins:[2,2,2.5,2].map(x=>x*72/2.54)};assert.equal(H.recommend(wideProfile,'economy').best.id,'economy');assert.equal(H.recommend(wideProfile,'balanced','normal').best.id,'normal');assert.equal(H.recommend(wideProfile).options.length,5);assert.ok(H.recommend(wideProfile,'balanced','narrow').best.margins.every(x=>Math.abs(x-1.27*72/2.54)<.001));

const Up=new Function(read('update.js')+'\nreturn UpdateHelper;')();assert.ok(Up.newer('2.10.0','2.9.9'));assert.ok(!Up.newer('2.1.6','2.1.6'));assert.ok(!Up.newer('invalid','2.1.6'));assert.ok(!Up.newer('2.0.9','2.1.6'));assert.equal(new URL(Up.freshUrl('https://example.com/taskpane.html?x=1','2.1.6',123)).searchParams.get('x'),'1');assert.equal(new URL(Up.freshUrl('https://example.com/taskpane.html','2.1.6',123)).searchParams.get('_reload'),'123');assert.ok(read('taskpane.html').includes('Phiên bản '+JSON.parse(read('version.json')).version));

// Existing print areas remain editable; exercise actual analyze/apply/restore against a mock Office host.
const areaFixture=async()=>{let active="S!A1:H51",writes=0;const ranges={"S!A1:H51":{width:450,height:800,columnCount:8,rowCount:51},"S!A1:P51":{width:850,height:800,columnCount:16,rowCount:51},"S!A1:V55":{width:1100,height:900,columnCount:22,rowCount:55}};function range(address){return {address,...ranges[address],load(){},getColumn(){return {columnHidden:false,load(){}}}}}const layout={paperSize:'A4',orientation:'Landscape',topMargin:30,bottomMargin:30,leftMargin:25,rightMargin:25,zoom:{scale:94},centerHorizontally:false,centerVertically:false,load(){},getPrintAreaOrNullObject(){return active?{address:active,areaCount:1,isNullObject:false,load(){},areas:{items:[range(active)],load(){}}}:{isNullObject:true,load(){}}},setPrintArea(v){active=v||null;writes++}};const ws={id:'s',name:'S',load(){},pageLayout:layout,getUsedRangeOrNullObject(){return range('S!A1:V55')},getRange(v){return range('S!'+v)}};const c={workbook:{worksheets:{getActiveWorksheet(){return ws}}},sync:async()=>{}};return {c,get active(){return active},get writes(){return writes},clear(){active=null}}};
(async()=>{const x=await areaFixture();const keep=await H.analyze(x.c);assert.equal(keep.areaMode,'keep');assert.ok(!keep.p.changes.some(z=>z.id==='area'));const manual=await H.analyze(x.c,'A1:P51','balanced','auto','manual');assert.equal(manual.a.width,850);assert.equal(manual.baseline.width,450);assert.equal(x.writes,0);await assert.rejects(()=>H.apply(x.c,manual,['zoom']));await H.apply(x.c,manual,['area']);assert.equal(x.active,'S!A1:P51');await H.restore(x.c,async()=>true);assert.equal(x.active,'S!A1:H51');const auto=await H.analyze(x.c,null,'balanced','auto','auto');await H.apply(x.c,auto,['area']);assert.equal(x.active,'S!A1:V55');await H.restore(x.c,async()=>true);assert.equal(x.active,'S!A1:H51');x.clear();assert.equal((await H.analyze(x.c)).areaMode,'auto');})().catch(e=>{console.error(e);process.exitCode=1});

function testNavigation(source){
 const ids=['home','gps-view','print-view','wordprint-view','setup-view','autofit-view'];
 const elements=Object.fromEntries(ids.map(id=>[id,{hidden:true}]));
 let scrolls=0,statuses=0;
 const document={getElementById:id=>elements[id]},window={scrollTo(x,y){if(x!==0||y!==0)throw Error('bad scroll');scrolls++;}};
 const navSource=source.slice(source.indexOf('function nav('),source.indexOf('const ACTIONS='));
 const harness=new Function('document','window','status', 'let HOST=null,busy=false;const setStatus=status;'+navSource+';return {nav,host:v=>HOST=v,busy:v=>busy=v};')(document,window,()=>statuses++);
 const visible=()=>ids.filter(id=>!elements[id].hidden).join(',');
 let checks=0;const check=v=>{if(!v)throw Error('navigation check '+checks);checks++;};
 harness.host('Excel');for(const view of ['home','gps','setup']){harness.nav(view);check(visible()===(view==='home'?'home':view+'-view'));}
 harness.nav('smart');check(visible()==='setup-view');harness.nav('print');check(visible()==='setup-view');harness.nav('autofit');check(visible()==='setup-view');
 harness.host('Word');harness.nav('home');check(visible()==='home');harness.nav('wordprint');check(visible()==='wordprint-view');harness.nav('setup');check(visible()==='setup-view');harness.nav('autofit');check(visible()==='autofit-view');harness.nav('gps');harness.nav('print');check(visible()==='autofit-view');
 harness.busy(true);harness.nav('home');check(visible()==='autofit-view');harness.busy(false);harness.nav('bogus');check(visible()==='autofit-view');check(scrolls===7&&statuses===7);
 return checks;
}
assert.equal(testNavigation(read('taskpane.js')),14);
assert.ok(read('taskpane.html').includes('id="setup-view"'));assert.ok(read('taskpane.html').includes('id="autofit-view"'));

assert.equal(H.joinAddress(' a1 ','p51'),'A1:P51');assert.equal(H.joinAddress('$A$1','A1'),'A1');assert.deepEqual(H.splitAddress("'Sheet ! 1'!$A$1:$P$51"),{from:'A1',to:'P51'});assert.deepEqual(H.splitAddress('S!D4'),{from:'D4',to:'D4'});for(const [a,b] of [['A1',''],['A1:P2','P51'],['D5','A1'],['XFE1','XFE2'],['A1','A1048577']])assert.throws(()=>H.joinAddress(a,b));
(async()=>{const S=new Function(read('print-helper.js')+'\nreturn PrintHelper;')();const x=await areaFixture(),wb=x.c.workbook,ws=wb.worksheets.getActiveWorksheet();let selection='A1:P51';wb.getSelectedRange=()=>ws.getRange(selection);const p=await S.analyze(x.c,null,'balanced','auto','selection');assert.equal(p.a.address,'S!A1:P51');assert.equal(x.writes,0);selection='A1:V55';await assert.rejects(()=>S.apply(x.c,p,['area']));assert.equal(x.writes,0);selection='A1:P51';await S.apply(x.c,p,['area']);assert.equal(x.active,'S!A1:P51');await S.restore(x.c,async()=>true);assert.equal(x.active,'S!A1:H51');})().catch(e=>{console.error(e);process.exitCode=1});


async function testWordFix(W){
 const p={paperSize:'A4',orientation:'Portrait',pageWidth:595.28,pageHeight:841.89,topMargin:72,bottomMargin:72,leftMargin:72,rightMargin:72,gutter:0,gutterPosition:'Left',mirrorMargins:false,headerDistance:36,footerDistance:36,sectionStart:'NewPage',columns:1};
 const table={width:510,nestingLevel:1,headers:0,rows:4,uniform:true,index:0};
 const s={sections:[{index:0,text:'Report',page:p,tables:[table],paragraphsWide:1}]};
 const opts={paper:'keep',orientation:'auto',margin:'keep',headers:true};
 let n=0;const ck=v=>{if(!v)throw Error('word fix check '+n);n++;};
 const plan=W.plan(s,opts);ck(plan.changes.find(x=>x.id==='s0').next.orientation==='Landscape');ck(plan.changes.find(x=>x.id==='h0:0').checked===false);ck(plan.warnings.some(x=>x.message.includes('vượt')));ck(plan.warnings.some(x=>x.message.includes('18 pt')));
 ck(!W.plan({sections:[{...s.sections[0],page:{...p,columns:2}}]},opts).changes.some(x=>x.id==='s0'));
 ck(!W.plan({sections:[{...s.sections[0],page:{...p,mirrorMargins:true}}]},opts).changes.some(x=>x.id==='s0'));
 ck(!W.plan({sections:[{...s.sections[0],tables:[{...table,width:300}]}]},opts).changes.some(x=>x.id==='s0'));
 ck(!W.plan({sections:[{...s.sections[0],tables:[{...table,uniform:false}]}]},opts).changes.some(x=>x.id==='h0:0'));
 const layout={...p,load(){},textColumns:{items:[{}],load(){}}};let orientation=layout.orientation;Object.defineProperty(layout,'orientation',{get:()=>orientation,set:v=>{if(v!==orientation){[layout.pageWidth,layout.pageHeight]=[layout.pageHeight,layout.pageWidth];orientation=v;}}});
 const t={width:510,nestingLevel:1,headerRowCount:0,rowCount:4,isUniform:true};const body={text:'Report',load(){},tables:{items:[t],load(){}},paragraphs:{items:[{spaceBefore:24,spaceAfter:0}],load(){}}};
 const ctx={document:{sections:{items:[{pageSetup:layout,body}],load(){}}},sync:async()=>{}};
 const a=await W.analyze(ctx,opts);ck(layout.orientation==='Portrait'&&t.headerRowCount===0);
 await W.apply(ctx,a,['s0','h0:0']);ck(layout.orientation==='Landscape'&&t.headerRowCount===1);
 await W.restore(ctx,async()=>true);ck(layout.orientation==='Portrait'&&t.headerRowCount===0);
 const b=await W.analyze(ctx,opts);body.text='Changed';let reject=false;try{await W.apply(ctx,b,['s0']);}catch(_){reject=true;}ck(reject&&layout.orientation==='Portrait');
 return n;
}
const WF=new Function(read('word-print-helper.js')+'\nreturn WordPrintHelper;')();testWordFix(WF).then(n=>assert.equal(n,12)).catch(e=>{console.error(e);process.exitCode=1});
const currentMarginPlan=H.recommend({width:800,height:660,columns:15,paperSize:'A4',orientation:'Landscape',margins:[1.14,.48,.66,.51].map(x=>x*72/2.54),zoom:{scale:100}},'balanced','auto');
assert.equal(currentMarginPlan.best.id,'current');
for(const direction of ['Portrait','Landscape']){
 const chosen=H.plan(sample,null,'balanced','auto',direction).rec.best;
 assert.equal(chosen.orientation,direction);
}
const longReport={...sample,width:400,height:1470,paperSize:'A4',orientation:'Portrait',margins:[40,40,40,40],zoom:{scale:100}};
assert.equal(H.estimate(longReport,longReport).tall,2);
assert.equal(H.estimate({...longReport,titleHeight:100},longReport).tall,3);
assert.match(read('taskpane.html'),/id="setup-from" value="A1"/);
const smallSpill={...sample,width:700,height:560,margins:[30,30,30,30],zoom:{scale:100},orientation:'Landscape',paperSize:'A4'};
const onePage=H.recommend(smallSpill,'balanced','auto','Landscape').best;
assert.equal(onePage.estimate.tall,1);
assert.ok(onePage.estimate.scale>=95);
assert.equal(H.recommend({...smallSpill,height:742.5},'balanced','auto','Landscape').best.estimate.tall,2);


for(const name of ['taskpane.html','index.html','taskpane.js','taskpane.css'])assert.ok(!/smart-fit\.js|smart-view|smart-analyze|smart-apply|smart-restore|SmartFit|smart-preview/i.test(read(name)));

async function testPageSetup(S){
 const fields={paperSize:'A4',orientation:'Portrait',topMargin:30,bottomMargin:30,leftMargin:30,rightMargin:30,zoom:{scale:85},centerHorizontally:false,centerVertically:false,printGridlines:false,printHeadings:false,blackAndWhite:false,printOrder:'DownThenOver'};
 let area=['A1:P35'],row='7:7',col=null,writes=0;
 const asRange=(v,kind)=>v?{isNullObject:false,load(){},...(kind==='row'?{rowIndex:Number(v.split(':')[0])-1,rowCount:Number(v.split(':')[1])-Number(v.split(':')[0])+1}:{columnIndex:0,columnCount:v==='A:B'?2:1})}:{isNullObject:true,load(){}};
 const p={...fields,load(){},getPrintAreaOrNullObject(){return area?{isNullObject:false,load(){},areas:{load(){},items:area.map(address=>({address:'S!'+address}))}}:{isNullObject:true,load(){}}},getPrintTitleRowsOrNullObject(){return asRange(row,'row')},getPrintTitleColumnsOrNullObject(){return asRange(col,'col')},setPrintArea(v){writes++;area=v?v.split(','):null},setPrintTitleRows(v){writes++;row=v||null},setPrintTitleColumns(v){writes++;col=v||null}};
 const ws={id:'sheet',name:'S',pageLayout:p,load(){},getRange(a){return {address:'S!'+a,load(){}}}};
 const c={workbook:{worksheets:{getActiveWorksheet:()=>ws}},sync:async()=>{}};
 const opt={paper:'keep',orientation:'keep',marginPreset:'keep',zoom:'keep',area:'keep',titleRowsMode:'keep',titleColumnsMode:'keep'};
 let n=0;const ck=v=>{if(!v)throw Error('PageSetup '+n);n++;};
 const s=(await S.readExcel(c)).s;ck(s.titleRows==='7:7'&&s.area[0]==='A1:P35'&&s.zoom.scale===85);ck(writes===0);
 ck(S.titleColumnsAddress(' $a : $b ')==='A:B');for(const v of ['XFE','B:A','A1','']){let bad=false;try{S.titleColumnsAddress(v)}catch(_){bad=true}ck(bad);}
 const next=S.targetExcel(s,{...opt,zoom:'pages',pagesWide:'2',pagesTall:'0',titleColumnsMode:'set',titleColumns:'A:B'},undefined);ck(next.zoom.horizontalFitToPages===2&&next.zoom.verticalFitToPages===0&&next.titleColumns==='A:B');
 const o={...opt,area:'clear',titleRowsMode:'clear',titleColumnsMode:'set',titleColumns:'A:B',printGridlines:true,blackAndWhite:true};
 const cancel=await S.applyExcel(c,o,async()=>false,s);ck(cancel.message==='Đã hủy.'&&writes===0&&!p.printGridlines);
 const done=await S.applyExcel(c,o,async()=>true,s);ck(done.state.area===null&&done.state.titleRows===null&&done.state.titleColumns==='A:B'&&p.printGridlines&&p.blackAndWhite);
 await S.restoreExcel(c,async()=>true);ck(area[0]==='A1:P35'&&row==='7:7'&&col===null&&!p.printGridlines&&!p.blackAndWhite);
 p.orientation='Landscape';let rejected=false;try{await S.applyExcel(c,o,async()=>true,s)}catch(_){rejected=true}ck(rejected);
 p.orientation='Portrait';const oldSet=p.setPrintTitleColumns;p.setPrintTitleColumns=function(v){if(v==='A:B')throw Error('simulated host failure');oldSet.call(this,v);};
 rejected=false;try{await S.applyExcel(c,o,async()=>true,s)}catch(e){rejected=e.message.includes('đã khôi phục')}ck(rejected&&area[0]==='A1:P35'&&row==='7:7'&&!p.printGridlines);
 return n;
}
const PS=new Function('PrintHelper','PrintTools',read('page-setup.js')+'\nreturn PageSetup;')(H,P);testPageSetup(PS).then(n=>assert.equal(n,13)).catch(e=>{console.error(e);process.exitCode=1});

async function testBatchSetup(S){
 const fields={paperSize:'A4',orientation:'Portrait',topMargin:30,bottomMargin:30,leftMargin:30,rightMargin:30,zoom:{scale:85},centerHorizontally:false,centerVertically:false,printGridlines:false,printHeadings:false,blackAndWhite:false,printOrder:'DownThenOver'};
 function sheet(id,visibility,initialArea,used){
  let area=initialArea?[initialArea]:null,row='7:7',col=null;
  const nullRange=()=>({isNullObject:true,load(){}});
  const p={...fields,load(){},getPrintAreaOrNullObject(){return area?{isNullObject:false,load(){},areas:{load(){},items:area.map(address=>({address:id+'!'+address}))}}:nullRange()},getPrintTitleRowsOrNullObject(){return row?{isNullObject:false,rowIndex:6,rowCount:1,load(){}}:nullRange()},getPrintTitleColumnsOrNullObject(){return nullRange()},setPrintArea(v){area=v?v.split(','):null},setPrintTitleRows(v){row=v||null},setPrintTitleColumns(v){col=v||null}};
  return {id,name:id,visibility,pageLayout:p,load(){},getUsedRangeOrNullObject(){return used?{address:id+'!'+used,load(){}}:nullRange()},get area(){return area}};
 }
 const A=sheet('A','Visible','A1:P35','A1:P40'),B=sheet('B','Visible','A1:P59','A1:P60'),C=sheet('C','Hidden','A1:D10','A1:D20');
 const sheets={items:[A,B,C],load(){},getActiveWorksheet(){return A},getItem(id){const x=this.items.find(s=>s.id===id);if(!x)throw Error('missing');return x}};
 const c={workbook:{worksheets:sheets},sync:async()=>{}};
 const o={paper:'keep',orientation:'Landscape',marginPreset:'keep',zoom:'keep',area:'keep',titleRowsMode:'keep',titleColumnsMode:'keep',printGridlines:true,batchAdvanced:false};
 const read=async()=> (await S.readExcel(c)).s;let n=0;const ck=v=>{if(!v)throw Error('Batch '+n);n++;};const reject=async f=>{try{await f();return false}catch(_){return true}};
 let s=await read();ck((await S.listSheets(c)).length===3);
 const cancel=await S.applyBatch(c,o,async()=>false,s,'all',[],['A','B']);ck(cancel.message==='Đã hủy.'&&A.pageLayout.orientation==='Portrait');
 await S.applyBatch(c,o,async()=>true,s,'all',[],['A','B']);ck(A.pageLayout.orientation==='Landscape'&&B.pageLayout.orientation==='Landscape');ck(C.pageLayout.orientation==='Portrait');ck(A.area[0]==='A1:P35'&&B.area[0]==='A1:P59');ck(!A.pageLayout.printGridlines&&!B.pageLayout.printGridlines);
 await S.restoreExcel(c,async()=>true);ck(A.pageLayout.orientation==='Portrait'&&B.pageLayout.orientation==='Portrait');
 s=await read();await S.applyBatch(c,{...o,area:'used',batchAdvanced:true},async()=>true,s,'selected',['B'],[]);ck(A.area[0]==='A1:P35'&&B.area[0]==='A1:P60'&&B.pageLayout.printGridlines);await S.restoreExcel(c,async()=>true);ck(B.area[0]==='A1:P59'&&!B.pageLayout.printGridlines);
 ck(await reject(()=>S.applyBatch(c,o,async()=>true,s,'selected',['C'],[])));ck(await reject(()=>S.applyBatch(c,o,async()=>true,s,'selected',[],[])));ck(await reject(()=>S.applyBatch(c,{...o,area:'selection'},async()=>true,s,'all',[],['A','B'])));ck(await reject(()=>S.applyBatch(c,o,async()=>true,s,'all',[],['A'])));
 const old=B.pageLayout.setPrintArea;B.pageLayout.setPrintArea=function(v){if(v==='A1:P60')throw Error('mock failure');old.call(this,v);};
 ck(await reject(()=>S.applyBatch(c,{...o,area:'used'},async()=>true,s,'all',[],['A','B'])));ck(A.area[0]==='A1:P35'&&B.area[0]==='A1:P59'&&A.pageLayout.orientation==='Portrait'&&B.pageLayout.orientation==='Portrait');
 B.pageLayout.setPrintArea=old;
 await S.applyBatch(c,o,async()=>true,s,'all',[],['A','B']);B.pageLayout.topMargin=40;ck(await reject(()=>S.restoreExcel(c,async()=>true)));ck(A.pageLayout.orientation==='Landscape');B.pageLayout.topMargin=30;await S.restoreExcel(c,async()=>true);ck(B.pageLayout.orientation==='Portrait');
 return n;
}
const BPS=new Function('PrintHelper','PrintTools',read('page-setup.js')+'\nreturn PageSetup;')(H,P);testBatchSetup(BPS).then(n=>assert.equal(n,18)).catch(e=>{console.error(e);process.exitCode=1});

async function testCompleteSetup(H,P,PS,W,F){
 let n=0;const ck=v=>{if(!v)throw Error('Complete '+n);n++;};const cm=72/2.54;
 const old={paperSize:'A4',orientation:'Portrait',topMargin:2*cm,bottomMargin:2*cm,leftMargin:2*cm,rightMargin:2*cm,headerDistance:cm,footerDistance:cm,pageWidth:21*cm,pageHeight:29.7*cm,gutter:0,gutterPosition:'Left',mirrorMargins:false};
 const make=(text)=>{const p={...old,load(){}};let orient=p.orientation;Object.defineProperty(p,'orientation',{get:()=>orient,set:v=>{if(v!==orient){[p.pageWidth,p.pageHeight]=[p.pageHeight,p.pageWidth];orient=v;}}});return {pageSetup:p,body:{text,load(){}}};};
 const a=make('A'),b=make('B'),ctx={document:{sections:{items:[a,b],load(){}}},sync:async()=>{}};
 const o={paper:'keep',orientation:'Landscape',marginPreset:'keep',wordDistance:true,wordHeader:'1.2',wordFooter:'1.3'};
 let state=(await W.read(ctx)).state;ck(state.length===2);ck(W.plan(state,o).every(x=>x.keys.length===3));ck((await W.apply(ctx,o,async()=>false,state)).message==='Đã hủy.');ck(a.pageSetup.orientation==='Portrait');
 const res=await W.apply(ctx,o,async()=>true,state);ck(res.state.every(x=>x.orientation==='Landscape'&&Math.abs(x.headerDistance-1.2*cm)<.01));ck(a.body.text==='A');await W.restore(ctx,async()=>true);ck(a.pageSetup.orientation==='Portrait'&&Math.abs(b.pageSetup.footerDistance-cm)<.01);
 state=(await W.read(ctx)).state;let fail=false;try{await W.apply(ctx,{...o,wordHeader:'4'},async()=>true,state)}catch(_){fail=true}ck(fail);
 const mem=new Map(),store={getItem:k=>mem.get(k),setItem:(k,v)=>mem.set(k,v)};F.save('Excel','Test',{paper:'A4',areaAddress:'A1:P35',hfText:'private',margins:{top:'1'}},store);ck(F.list('Excel',store)[0].options.paper==='A4');ck(!JSON.stringify([...mem]).includes('private')&&!JSON.stringify([...mem]).includes('P35'));ck(F.list('Word',store).length===0);F.save('Excel','Test',{paper:'A5'},store);ck(F.list('Excel',store).length===1&&F.list('Excel',store)[0].options.paper==='A5');F.remove('Excel','Test',store);ck(!F.list('Excel',store).length);
 const base={...old,zoom:{scale:100},headerFooter:{state:'Default',leftHeader:'',centerHeader:'',rightHeader:'',leftFooter:'',centerFooter:'',rightFooter:'&G'}};
 const opts={paper:'keep',orientation:'keep',marginPreset:'keep',zoom:'keep',hfMode:'set',hfField:'centerFooter',hfText:'Trang &P / &N'};
 const target=PS.targetExcel(base,opts,undefined);ck(target.headerFooter.centerFooter==='Trang &P / &N'&&target.headerFooter.rightFooter==='&G');fail=false;try{PS.targetExcel(base,{...opts,hfField:'rightFooter'},undefined)}catch(_){fail=true}ck(fail);fail=false;try{PS.targetExcel({...base,headerFooter:{...base.headerFooter,state:'OddAndEven'}},opts,undefined)}catch(_){fail=true}ck(fail);
 return n;
}
const WS=new Function('PrintTools',read('word-setup.js')+'\nreturn WordSetup;')(P),PF=new Function(read('print-profiles.js')+'\nreturn PrintProfiles;')();testCompleteSetup(H,P,PS,WS,PF).then(n=>assert.equal(n,16)).catch(e=>{console.error(e);process.exitCode=1});

assert.match(read('gps.js'),/all\.font\.name='Times New Roman';all\.font\.size=11;/);

assert.match(read('gps.js'),/const name='Tách Chuyến'/);
