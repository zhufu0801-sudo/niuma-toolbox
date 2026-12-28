import test from 'node:test';import assert from 'node:assert/strict';import vm from 'node:vm';import fs from 'node:fs';
const code=fs.readFileSync(new URL('../public/office/taskpane.js',import.meta.url),'utf8');
function setup(){const elements=new Map(),runs=[];let writes=0;const get=id=>{if(!elements.has(id))elements.set(id,{id,hidden:true,textContent:'',className:'',onclick:null});return elements.get(id);};
 const root={document:{getElementById:get,querySelectorAll:()=>[]},Office:{onReady(){}},OfficeAddinTools:{noGeneralQuestion:(h,id)=>id==='fillBlanks',list:()=>[{id:'trimCells',label:'清理空格'},{id:'fillBlanks',label:'空白填上一格'}],run:async(h,id,api,o)=>{runs.push({id,...o});if(id==='fillBlanks'&&!o.confirmed)return {confirm:'将填充测试单元格，是否继续？'};writes++;return '完成';}}};root.window=root;vm.runInNewContext(code,root);return {root,get,runs,writes:()=>writes};}
const tick=()=>new Promise(r=>setImmediate(r));
test('Office 普通工具：显示确认前不执行；取消不修改；接受后执行',async()=>{const s=setup();await s.root.OfficeToolboxPane.go('trimCells',{});assert.equal(s.runs.length,0);assert.equal(s.get('confirmBox').hidden,false);s.get('confirmNo').onclick();assert.equal(s.writes(),0);await s.root.OfficeToolboxPane.go('trimCells',{});s.get('confirmYes').onclick();await tick();assert.equal(s.writes(),1);});
test('问的时候按实情说能不能撤销：Word 和新版 Excel 能，旧版 Excel 不能',async()=>{
 const w={localStorage:{getItem:()=>null,setItem(){}}};let level=true;w.window=w;w.Office={context:{requirements:{isSetSupported:(n,v)=>n==='ExcelApi'&&v==='1.20'&&level}}};for(const f of ['office-tools.js','office-sheetplus.js'])vm.runInNewContext(fs.readFileSync(new URL('../public/office/'+f,import.meta.url),'utf8'),w);
 const can=w.OfficeAddinTools.canUndo;assert.equal(can('word'),true);assert.equal(can('excel'),true);level=false;assert.equal(can('excel'),false);assert.equal(can('word'),true);
 const s=setup();await s.root.OfficeToolboxPane.go('trimCells',{});assert.match(s.get('confirmText').textContent,/部分操作可能无法撤销/);s.root.OfficeAddinTools.canUndo=()=>true;s.get('confirmNo').onclick();await s.root.OfficeToolboxPane.go('trimCells',{});assert.match(s.get('confirmText').textContent,/可以按 Ctrl\+Z 撤销。是否继续？/);assert.doesNotMatch(s.get('confirmText').textContent,/无法撤销/);
});
test('自己会问的工具：只问它自己那一句（说清楚要改几处），不再先问一遍“将执行”',async()=>{const s=setup();await s.root.OfficeToolboxPane.go('fillBlanks',{});assert.equal(s.writes(),0);assert.equal(s.runs[0].confirmed,undefined);assert.match(s.get('confirmText').textContent,/填充测试/);s.get('confirmYes').onclick();await tick();assert.equal(s.writes(),1);});
test('不先问的名单：asks 里的每一个，代码里真的有自己的那句问话；名字都是真有的工具',()=>{
  const read=f=>fs.readFileSync(new URL('../public/office/'+f,import.meta.url),'utf8'),w={localStorage:{getItem:()=>null,setItem(){}}};w.window=w;for(const f of ['office-tools.js','office-sheetplus.js','office-docplus.js','office-batch2.js','office-print.js'])try{vm.runInNewContext(read(f),w);}catch(e){assert.fail(f+' '+e.message);}
  const T=w.OfficeAddinTools,src=['office-tools.js','office-sheetplus.js','office-docplus.js','office-print.js'].map(read).join('\n');
  for(const host of ['excel','word','powerpoint']){const ids=T.list(host).map(x=>x.id);for(const k of ['asks','still'])for(const id of T.quiet[k][host]){if(id!=='saveCard')assert.ok(ids.includes(id),host+' 没有 '+id);assert.equal(T.noGeneralQuestion(host,id),true);}
    for(const id of T.quiet.asks[host]){const own=[...src.matchAll(new RegExp('(?:\\b'+id+"(?:=|:|')[^\\n]*(?:\\n(?!    [a-zA-Z]+:function|  T\\.)[^\\n]*){0,14})",'g'))].map(m=>m[0]).join('\n');assert.match(own,/confirm:|scope\(|over\(|format\(/,id);}}
  for(const id of ['formatHeader','trimCells','joinColumns'])assert.equal(T.noGeneralQuestion('excel',id),false);assert.equal(T.noGeneralQuestion('word','heading1'),false);
});

test('Word 与 PowerPoint 工具先显示填写项，再按用户选择执行',async()=>{
  for(const host of ['Word','PowerPoint']) {
    const elements=new Map(),runs=[];
    const make=tag=>({tag,children:[],value:'',hidden:false,textContent:'',append(...xs){this.children.push(...xs);},setAttribute(){}});
    const get=id=>{if(!elements.has(id))elements.set(id,make(id));return elements.get(id);};
    const root={document:{documentElement:{},getElementById:get,querySelectorAll:()=>[],createElement:make},Office:{onReady(fn){this.ready=fn;},context:{displayLanguage:'ja'}},OfficeAddinTools:{list:()=>[{id:'proofCheck',label:'校对',fields:[{key:'mode',label:'模式',value:'comment',options:[{value:'comment',label:'批注'},{value:'fix',label:'改正'}]}]}],batch2:{tools:{word:{proofCheck:1},powerpoint:{proofCheck:1}}},run:async(h,id,api,o)=>{runs.push({h,id,...o});return '完成';}}};
    root.window=root;vm.runInNewContext(code,root);root.Office.ready({host});
    const item=get('tools').children[0],button=item.children[1];button.onclick();assert.equal(runs.length,0);
    const input=item.children[0].children[2].children[0].children[0];input.value='fix';button.onclick();await tick();assert.equal(runs.length,1);assert.equal(runs[0].mode,'fix');
  }
});
