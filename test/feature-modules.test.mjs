// 代码模块化 + 功能开关：登记表、按宿主列出、隐藏后侧栏和功能区同步。
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import {toolsCode} from './helpers/tools-code.mjs';
function tools(store={}){const storage={getItem:k=>store[k]??null,setItem:(k,v)=>{store[k]=v;}};const window={Application:{PluginStorage:storage},confirm:()=>true,localStorage:storage};vm.runInNewContext(toolsCode(),{window,location:{pathname:'/addon/wps/',search:''},URLSearchParams,Date});return {T:window.OfficeTools,store};}

test('每个宿主列出自己的功能，表格里的“匹配周围格式”不进常用列表',()=>{
  const {T}=tools();
  const ids=h=>T.list(h).filter(x=>x.panel).map(x=>x.id);
  assert.ok(ids('wps').includes('heading1')&&ids('wps').includes('matchFormat'));
  assert.ok(ids('et').includes('formatHeader')&&!ids('et').includes('matchFormat'));
  assert.ok(ids('wpp').includes('formatSlide')&&!ids('wpp').includes('heading1'));
  assert.equal(T.describe('matchFormat','wpp').label,'匹配本页格式');
  assert.equal(T.describe('matchFormat','wps').label,'匹配周围格式');
});

test('同一功能 id 在不同模块登记不同宿主，会合并',()=>{
  const {T}=tools();
  for(const h of ['wps','et','wpp'])assert.ok(T.describe('insertTransfer',h).available,h);
  assert.ok(T.describe('replaceText','wps').available&&T.describe('replaceText','et').available&&!T.describe('replaceText','wpp').available);
});

test('隐藏功能会保存，并且跨宿主共享',()=>{
  const store={};const a=tools(store).T;a.setHidden(['heading1','formatHeader']);
  const b=tools(store).T;assert.equal(JSON.stringify(b.hidden()),JSON.stringify(['heading1','formatHeader']));assert.ok(b.isHidden('heading1'));assert.ok(b.prefsStamp()>0);
});

test('功能区：隐藏的按钮不显示，开关变化后刷新功能区',async()=>{
  const main=fs.readFileSync(new URL('../public/main.js',import.meta.url),'utf8');
  let hiddenIds=[],stamp=1,invalidated=0,tick;const window={};
  vm.runInNewContext(main,{window,setInterval:fn=>{tick=fn;},Date,Promise,alert:()=>{},location:{origin:'o',pathname:'/addon/wps/'},
    OfficeTools:{host:()=>'wps',isHidden:id=>hiddenIds.includes(id),prefsStamp:()=>stamp},ToolIcons:{forAction:()=>''},PaneBridge:{view:v=>v},StudioLaunch:{}});
  window.OnAddinLoad({Invalidate(){invalidated++;}});
  assert.equal(window.GetVisible({Id:'heading1'}),true);
  hiddenIds=['heading1'];stamp=2;tick();
  assert.equal(invalidated,1);assert.equal(window.GetVisible({Id:'heading1'}),false);
  assert.equal(window.GetVisible({Id:'wordGroup'}),true);assert.equal(window.GetVisible({Id:'sheetGroup'}),false);
  tick();assert.equal(invalidated,1,'没有变化时不重复刷新');
});

test('功能区：只在按钮会变时才重画；几个原因凑在一起只画一次；别的窗口存东西不会触发重画（2026-12-30 真机：WPS 越用越卡）',async()=>{
  const read=n=>fs.readFileSync(new URL('../public/'+n,import.meta.url),'utf8');
  let invalidated=0,flows=[],lists=0;const timers=[],listeners={},items={};
  const window={addEventListener:(n,f)=>{listeners[n]=f;},localStorage:{getItem:k=>items[k]??null,setItem:(k,v)=>{items[k]=v;}},
    OfficeI18n:{lang:()=>'zh',t:x=>x,onChange:f=>{(window.changes||=[]).push(f);}}};
  const settings={hiddenIds:[],toolkit:{favorites:[]},text:{size:12}};let stamp=()=>JSON.stringify([settings.hiddenIds,settings.toolkit]);
  const OfficeTools={host:()=>'wps',version:'1',app:()=>({ActiveDocument:{FullName:'a'}}),ribbonStamp:()=>stamp(),runFromUi:async()=>'好了',describe:()=>null,list:()=>[]};
  window.OfficeTools=OfficeTools;const ticks=[];
  const ctx={window,OfficeTools,OfficeI18n:window.OfficeI18n,setInterval:f=>{ticks.push(f);},setTimeout:f=>{timers.push(f);return timers.length;},clearTimeout(){},Date,Promise,JSON,alert(){},
    sessionStorage:{getItem:()=>null,setItem(){}},location:{origin:'o',pathname:'/addon/wps/'},ToolIcons:{forAction:()=>''},StudioLaunch:{},
    fetch:async()=>({ok:true,json:async()=>({version:'1'})}),LocalApi:{post:async()=>{lists++;return {workflows:flows};}}};
  vm.createContext(ctx);vm.runInContext(read('pane-bridge.js'),ctx);ctx.PaneBridge=window.PaneBridge;ctx.RibbonQuiet=window.RibbonQuiet;
  vm.runInContext(read('main.js'),ctx);vm.runInContext(read('workflow-ribbon.js'),ctx);ctx.WorkflowRibbon=window.WorkflowRibbon;
  const flush=async()=>{for(let i=0;i<5;i++)await Promise.resolve();while(timers.length)timers.shift()();for(let i=0;i<5;i++)await Promise.resolve();};
  window.OnAddinLoad({Invalidate(){invalidated++;}});ticks.forEach(f=>f());await flush();assert.equal(invalidated,0,'没有流程时启动不重画');
  window.OnAction({Id:'removeBlankParas'});await flush();assert.equal(invalidated,0,'点功能时核对版本，不重画');
  settings.text.size=14;ticks.forEach(f=>f());await flush();assert.equal(invalidated,0,'改字体不影响按钮');
  settings.hiddenIds=['x'];window.changes.forEach(f=>f());ticks.forEach(f=>f());ticks.forEach(f=>f());await flush();assert.equal(invalidated,1,'语言和开关一起变，只画一次');
  const before=lists;listeners.storage({key:'officeTools.pane.ack.wps'});listeners.storage({key:'officeTools.ribbonQuiet'});await flush();assert.equal(lists,before);assert.equal(invalidated,1);
  flows=[{id:'a',name:'月报',host:'wps'}];listeners.storage({key:'officeTools.workflowChanged'});await flush();assert.equal(invalidated,2,'流程真的改了才重画');
  assert.equal(window.RibbonQuiet.active(),true);
});
test('重画功能区时，别的窗口先停下定时读取，最多停 10 秒',()=>{
  const items={};let now=1e6;const window={localStorage:{getItem:k=>items[k]??null,setItem:(k,v)=>{items[k]=v;}}};
  vm.runInNewContext(fs.readFileSync(new URL('../public/pane-bridge.js',import.meta.url),'utf8'),{window,Date:{now:()=>now},JSON,Math});
  const q=window.RibbonQuiet;assert.equal(q.active(),false);q.hold(3000);assert.equal(q.active(),true);now+=3100;assert.equal(q.active(),false);
  for(let i=0;i<60;i++){q.touch();now+=200;}assert.equal(q.active(),false,'一直有人问也不能停超过 10 秒');now+=1000;q.touch();assert.equal(q.active(),true);
  for(const f of ['quick-panel.js','mask-panel.js','tools-ui.js','i18n.js','pane-bridge.js'])assert.match(fs.readFileSync(new URL('../public/'+f,import.meta.url),'utf8'),/RibbonQuiet\.active\(\)/,f);
});
