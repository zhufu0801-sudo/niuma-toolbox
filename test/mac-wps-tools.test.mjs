// Mac 版 WPS 里真的跑出来的毛病（2026-12-31）：行距存成 1.2 磅、路径用了反斜杠、只放光标也当成选中。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs';import vm from 'node:vm';
const src=f=>fs.readFileSync(new URL('../public/tools/'+f,import.meta.url),'utf8');
function load(host,app,files,answers={}){const asked=[];const w={location:{pathname:'/addon/'+host+'/x',search:''},URLSearchParams,setTimeout,clearTimeout,confirm:m=>{asked.push(m);return true;},Application:app,localStorage:{getItem:()=>null,setItem(){}},navigator:{},
  fetch:async u=>({ok:true,json:async()=>answers[u]||{token:'t',exists:[false]}})};w.window=w;for(const f of files)vm.runInNewContext(src(f),w);return {T:w.OfficeTools,asked};}
// mode：'keep' 正常；'needsMinusOne' 只认 -1；'never' 怎么设都是磅
function box(mode){let rule=-1,within=0.9;const pf={get LineRuleWithin(){return rule;},set LineRuleWithin(v){rule=mode==='never'?0:mode==='needsMinusOne'?(v===-1?-1:0):v?-1:0;},get SpaceWithin(){return within;},set SpaceWithin(v){within=v;}};
  return {pf,HasTextFrame:true,PlaceholderFormat:{Type:2},TextFrame:{TextRange:{Text:'要点',ParagraphFormat:pf,Paragraphs:()=>({Count:1})}}};}
const deck=shapes=>({ActivePresentation:{Name:'a.pptx',Slides:{Count:1,Item:()=>({Shapes:{Count:shapes.length,Item:i=>shapes[i-1]}})}}});
const run=(T,id,a,options)=>T.run?T.run(id,options):null;
test('统一行距：设完读回来核对，只认 -1 的也能设成倍数',async()=>{for(const mode of ['keep','needsMinusOne']){const b=box(mode),{T}=load('wpp',deck([b]),['core.js','slides.js']);const r=await run(T,'bodySpacing');assert.match(String(r.message||r),/已统一 1 个/);assert.equal(b.pf.SpaceWithin,1.2);assert.equal(b.pf.LineRuleWithin,-1,mode);}});
test('统一行距：设不了倍数就退回原样并说明，不把字叠在一起',async()=>{const b=box('never'),{T}=load('wpp',deck([b]),['core.js','slides.js']);await assert.rejects(async()=>{const r=await run(T,'bodySpacing');if(r&&r.ok===false)throw Error(r.message||r.error);},/设不了倍数行距/);assert.equal(b.pf.SpaceWithin,0.9);});
test('Mac 上导出 PDF 用 / 连接文件夹和文件名',async()=>{const out=[],dlg={Title:'',Show:()=>-1,SelectedItems:{Item:()=>'/Users/me/書類'}};const d={Name:'a.docx',FullName:'/Users/me/a.docx',Path:'/Users/me',ExportAsFixedFormat:p=>out.push(p)};
  const {T}=load('wps',{ActiveDocument:d,FileDialog:()=>dlg},['core.js','transfer.js'],{});await run(T,'exportPdf');assert.equal(out.length,1);assert.match(out[0],/^\/Users\/me\/書類\/a[^\\]*\.pdf$/);assert.equal(dlg.InitialFileName,'/Users/me/');});
test('只放着光标不算选中（WPS 会给出后面那个字）',()=>{const {T}=load('wps',{},['core.js']);assert.throws(()=>T.lib.wordSelection({Selection:{Start:5,End:5,Text:'会'}}),/选中/);assert.equal(T.lib.selText({Start:5,End:5,Text:'会'}),'');assert.equal(T.lib.selText({Start:5,End:6,Text:'会'}),'会');});
