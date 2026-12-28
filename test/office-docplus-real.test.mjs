// 2026-12-28 在真的 Word 里逐个点出来的问题：假的 Word 接口太简单，以前的测试没发现。
// 这里的假接口照真 Word 的样子：每个字有自己的身份，搜出来的几处可以重叠，改了一处，另一处跟着变。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import vm from 'node:vm';
async function tools(){const c={console};c.window=c;vm.createContext(c);for(const f of ['doc-outline.js','office/office-docplus.js'])vm.runInContext(await fs.readFile(new URL('../public/'+f,import.meta.url),'utf8'),c);return c.OfficeDocPlus.tools;}
function wordDoc(text){
 let chars=[...text].map(ch=>({ch}));
 const range=list=>({get text(){return list.filter(x=>chars.includes(x)).map(x=>x.ch).join('');},load(){},
  search(p,o){const alive=list.filter(x=>chars.includes(x)),s=alive.map(x=>x.ch).join(''),re=o&&o.matchWildcards?new RegExp(p,'g'):new RegExp(p.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'g'),items=[];for(const m of s.matchAll(re))items.push(range(alive.slice(m.index,m.index+m[0].length)));return {items,load(){}};},
  insertText(t,where){const add=[...t].map(ch=>({ch})),alive=list.filter(x=>chars.includes(x));if(where==='End')chars.splice(chars.indexOf(alive.at(-1))+1,0,...add);else{const at=chars.indexOf(alive[0]);chars=chars.filter(x=>!alive.includes(x));chars.splice(at,0,...add);}},
  delete(){const alive=list.filter(x=>chars.includes(x));chars=chars.filter(x=>!alive.includes(x));}});
 const all=()=>range(chars.slice());
 return {text:()=>chars.map(x=>x.ch).join(''),api:{Word:{run:fn=>fn({sync:async()=>{},document:{getSelection:all}})}}};
}
test('adding spaces never doubles a single character between two Chinese characters',async()=>{
 const T=await tools();
 for(const [before,after] of [['其中3台使用超过15年','其中 3 台使用超过 15 年'],['第5章和A组、第B组','第 5 章和 A 组、第 B 组'],['Q3的交货増加は8%です','Q3 的交货増加は 8% です']]){
  const d=wordDoc(before);await T.addCjkSpace(d.api,{});assert.equal(d.text(),after);
  const e=wordDoc(after);await T.removeCjkSpace(e.api,{});assert.equal(e.text(),before);
 }
});
test('the table that holds the cursor is found even though Word lists no table for the selection',async()=>{
 const T=await tools(),done=[];
 const table=()=>({getBorder(){return {};},rows:{getFirst(){return {font:{},set shadingColor(v){done.push(v);}};}},autoFitWindow(){}});
 const own=Object.assign(table(),{isNullObject:false,load(){}}),none={items:[],load(){}};
 const api={Word:{run:fn=>fn({sync:async()=>{},document:{getSelection:()=>({tables:none,parentTableOrNullObject:own}),body:{tables:{items:[table(),table()],load(){}}}}})}};
 const said=await T.tableBeautify(api,{});assert.equal(done.length,1);assert.match(String(said),/已美化 1 张表格/);
 own.isNullObject=true;const ask=await T.tableBeautify(api,{});assert.match(ask.confirm,/光标不在表格里.*2 张/);
});
