// 2026-12-28 云端真的 Word 里：光标在表格里点“选中内容改横向”报 GeneralException，还留下一个多余的分节符。
// 逐步试出来的规矩：紧贴表格上面的那一段后面不能插分节符，表格自己的范围前面可以。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import vm from 'node:vm';
async function tools(){const c={console};c.window=c;vm.createContext(c);for(const f of ['doc-outline.js','office/office-docplus.js'])vm.runInContext(await fs.readFile(new URL('../public/'+f,import.meta.url),'utf8'),c);return c.OfficeDocPlus.tools;}
function word({inTable,above=true}){
 const breaks=[],para=(name,beforeTable)=>({isNullObject:false,load(){},text:'文字',tableNestingLevel:0,getRange:()=>({expandTo(){return {};}}),
  insertBreak(kind,where){if(beforeTable&&where==='After')throw Object.assign(Error('GeneralException'),{code:'GeneralException'});breaks.push([name,kind,where]);}});
 const none={isNullObject:true,load(){}},prev=above?para('上一段',inTable):none,next=para('下一段'),range={expandTo(){return {};},insertBreak(kind,where){breaks.push(['表格',kind,where]);}};
 const table={isNullObject:false,nestingLevel:1,load(){},getRange:()=>range,getParagraphBeforeOrNullObject:()=>prev,getParagraphAfterOrNullObject:()=>next},own=Object.assign(para('选中的段'),{getPreviousOrNullObject:()=>prev,getNextOrNullObject:()=>next});
 const section=()=>({pageSetup:{orientation:'Portrait',load(){}},body:{getRange:()=>({compareLocationWith:()=>({value:'Contains'})})}}),sections={items:[section()],load(){while(this.items.length<breaks.length+1)this.items.push(section());}};
 const selection={text:'文字',load(){},parentTableOrNullObject:inTable?table:none,paragraphs:{items:[own],load(){}}};
 return {breaks,sections,api:{Office:{context:{requirements:{isSetSupported:()=>true}}},Word:{run:fn=>fn({sync:async()=>{},document:{getSelection:()=>selection,sections}})}}};
}
test('with the cursor in a table the break goes in front of the table, not behind the paragraph above it',async()=>{
 const T=await tools(),d=word({inTable:true});assert.match((await T.landscapePages(d.api,{})).confirm,/横向/);assert.deepEqual(d.breaks,[]);
 assert.match(await T.landscapePages(d.api,{confirmed:true}),/插入了 2 个分节符/);assert.deepEqual(d.breaks,[['下一段','SectionNext','Before'],['表格','SectionNext','Before']]);
 assert.deepEqual(d.sections.items.map(s=>s.pageSetup.orientation),['Portrait','Landscape','Portrait']);
});
test('a table at the very top needs only the break below it',async()=>{
 const T=await tools(),d=word({inTable:true,above:false});assert.match(await T.landscapePages(d.api,{confirmed:true}),/插入了 1 个分节符/);
 assert.deepEqual(d.breaks,[['下一段','SectionNext','Before']]);assert.deepEqual(d.sections.items.map(s=>s.pageSetup.orientation),['Landscape','Portrait']);
});
test('selected paragraphs get a break before and after themselves',async()=>{
 const T=await tools(),d=word({inTable:false});assert.match(await T.landscapePages(d.api,{confirmed:true}),/插入了 2 个分节符/);
 assert.deepEqual(d.breaks,[['选中的段','SectionNext','After'],['选中的段','SectionNext','Before']]);
});
// 云端真的 Word 逐步试出来的：没有线的边框直接写线型报 InvalidArgument，先写粗细（送出去）再写线型就行。报错以后同一批后面的步骤都不做。
function strictTables(tables,{broken=[]}={}){
 let queue=[];const sync=async()=>{const q=queue;queue=[];for(const step of q)step();};
 const make=({rows,cols},index)=>{const lines={},t={isNullObject:false,rowCount:rows,values:Array.from({length:rows},()=>Array(cols).fill('')),load(){},done:[],lines,
  getBorder(side){const l=lines[side]||(lines[side]={});return {set width(v){queue.push(()=>{l.pending=v;});},set type(v){queue.push(()=>{if(!l.width||broken.includes(index+side)||(side==='InsideHorizontal'&&rows===1)||(side==='InsideVertical'&&cols===1))throw Object.assign(Error('InvalidArgument'),{code:'InvalidArgument'});l.type=v;});},set color(v){queue.push(()=>{l.color=v;});}};},
  set headerRowCount(v){queue.push(()=>t.done.push('repeat'));},set verticalAlignment(v){queue.push(()=>t.done.push('middle'));},autoFitWindow(){queue.push(()=>t.done.push('fit'));},
  rows:{getFirst:()=>({set shadingColor(v){queue.push(()=>t.done.push('shade'));},font:{set bold(v){queue.push(()=>t.done.push('bold'));}}})}};return t;};
 const list=tables.map(make),commit=async()=>{try{await sync();}finally{for(const t of list)for(const l of Object.values(t.lines))if(l.pending)l.width=l.pending;}};
 return {list,api:{Word:{run:fn=>fn({sync:commit,document:{getSelection:()=>({tables:{items:[],load(){}},parentTableOrNullObject:{isNullObject:true,load(){}}}),body:{tables:{items:list,load(){}}}}})}}};
}
const drawn=t=>Object.keys(t.lines).filter(k=>t.lines[k].type==='Single').sort();
test('table lines are drawn in the order Word accepts, also for tables with one row or one column',async()=>{
 const T=await tools(),d=strictTables([{rows:4,cols:4},{rows:1,cols:3},{rows:3,cols:1}]);
 assert.match((await T.tableBeautify(d.api,{})).confirm,/3 张/);const said=await T.tableBeautify(d.api,{confirmed:true});assert.match(said,/已美化 3 张表格/);assert.doesNotMatch(said,/没画上/);
 assert.deepEqual(drawn(d.list[0]),['Bottom','InsideHorizontal','InsideVertical','Left','Right','Top']);assert.deepEqual(drawn(d.list[1]),['Bottom','InsideVertical','Left','Right','Top']);assert.deepEqual(drawn(d.list[2]),['Bottom','InsideHorizontal','Left','Right','Top']);
 for(const t of d.list){assert.deepEqual(t.done.sort(),['bold','fit','middle','repeat','shade']);for(const l of Object.values(t.lines))assert.equal(l.width,0.5);}
});
test('one line that cannot be drawn does not stop the rest, and the person is told',async()=>{
 const T=await tools(),d=strictTables([{rows:4,cols:4},{rows:2,cols:2}],{broken:['0InsideVertical']});
 assert.match(await T.tableBeautify(d.api,{confirmed:true}),/已美化 2 张表格.*其中 1 张有些框线没画上/);
 assert.deepEqual(drawn(d.list[0]),['Bottom','InsideHorizontal','Left','Right','Top']);assert.equal(drawn(d.list[1]).length,6);assert.ok(d.list.every(t=>t.done.length===5));
});
