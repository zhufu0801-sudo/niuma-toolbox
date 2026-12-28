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
