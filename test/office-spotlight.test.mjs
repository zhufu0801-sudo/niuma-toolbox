// 聚光灯：关掉以后不能还在跟着选区画；按住方向键快速移动时也只能留下一处高亮。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import vm from 'node:vm';
async function tools(){const c={console};c.window=c;vm.createContext(c);for(const f of ['sheet-logic.js','office/office-sheetplus.js'])vm.runInContext(await fs.readFile(new URL('../public/'+f,import.meta.url),'utf8'),c);return c.OfficeSheetPlus.tools;}
function excel(){
 let rules=[];const handlers=new Set(),active={row:2,col:2},pause=()=>new Promise(r=>setTimeout(r,1));
 const formats=()=>({items:[],load(){this.items=rules.map(x=>({type:'Custom',custom:{rule:{load(){},formula:x.formula}},delete(){rules=rules.filter(y=>y!==x);}}));},
  add(){const x={formula:''};rules.push(x);return {custom:{rule:{set formula(v){x.formula=v;}},format:{fill:{}}}};}});
 const sheet={id:'s1',load(){},getRange:()=>({conditionalFormats:formats()}),getRangeByIndexes:()=>({conditionalFormats:formats()})};
 const context=()=>({sync:pause,workbook:{getActiveCell:()=>({load(){},get rowIndex(){return active.row;},get columnIndex(){return active.col;}}),
  worksheets:{items:[sheet],load(){},getActiveWorksheet:()=>sheet,onSelectionChanged:{add(fn){handlers.add(fn);const own={};return {context:own,remove(){own.removed=()=>handlers.delete(fn);}};}}}}});
 // 真的 Excel：remove() 要在登记时的那个 context 里 sync 才生效
 const run=async(a,b)=>{const fn=b||a,c=context();if(b){c.sync=async()=>{await pause();if(a.removed)a.removed();};}return fn(c);};
 return {api:{Excel:{run}},move:(row,col)=>{active.row=row;active.col=col;return Promise.all([...handlers].map(h=>h()));},rules:()=>rules.map(x=>x.formula),handlers};
}
test('the spotlight follows the selection, keeps one highlight, and stops when it is turned off',async()=>{
 const T=await tools(),x=excel();
 assert.match(await T.spotlight(x.api,{}),/已打开/);assert.deepEqual(x.rules(),['=OR(ROW()=3,COLUMN()=3)']);
 await Promise.all([x.move(3,2),x.move(4,2),x.move(5,2),x.move(6,4)]);assert.deepEqual(x.rules(),['=OR(ROW()=7,COLUMN()=5)']);
 assert.match(await T.spotlight(x.api,{}),/已关闭/);assert.deepEqual(x.rules(),[]);assert.equal(x.handlers.size,0);
 await x.move(8,8);assert.deepEqual(x.rules(),[]);
 await T.spotlight(x.api,{});assert.equal(x.handlers.size,1);
});
