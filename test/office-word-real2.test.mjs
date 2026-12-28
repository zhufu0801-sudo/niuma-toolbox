// 2026-12-28 第二批：真的 Word 里 42 个工具逐个点出来的问题。数据照真 Word 返回的样子写。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import vm from 'node:vm';
const load=async(files,extra)=>{const c=Object.assign({console},extra);c.window=c;vm.createContext(c);for(const f of files)vm.runInContext(await fs.readFile(new URL('../public/'+f,import.meta.url),'utf8'),c);return c;};
const DOCPLUS=['doc-outline.js','office/office-docplus.js'];
// Word 取出来的 OOXML 带着整套样式表，标题样式里本来就有 keepNext，段落标签上还有编号。
const pkg=(body,styles='')=>'<pkg:package><w:document><w:body>'+body+'<w:sectPr/></w:body></w:document><w:styles><w:style w:styleId="1"><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:line="360" w:lineRule="exact"/></w:pPr></w:style>'+styles+'</w:styles></pkg:package>';
const P=(ppr,text='文字',rpr='')=>'<w:p w14:paraId="1A" w:rsidR="00B1">'+(ppr?'<w:pPr>'+ppr+'</w:pPr>':'')+'<w:r w:rsidR="00B1">'+(rpr?'<w:rPr>'+rpr+'</w:rPr>':'')+'<w:t>'+text+'</w:t></w:r></w:p>';
function doc(list){const put=[];const items=list.map((x,i)=>({text:x.text||'文字',style:'正文',tableNestingLevel:0,getOoxml:()=>({value:x.ox}),insertOoxml(v){put[i]=v;}}));
 const api={Word:{run:fn=>fn({sync:async()=>{},document:{getSelection:()=>({load(){},text:'x',paragraphs:{load(){},items}}),body:{paragraphs:{load(){},items}}}})}};return {api,put};}
const body=x=>/<w:body>([\s\S]*)<w:sectPr\/>/.exec(x)[1];

test('only paragraphs that really carry the setting are rewritten and counted',async()=>{
 const T=(await load(DOCPLUS)).OfficeDocPlus.tools;
 const d=doc([{ox:pkg(P(''))},{ox:pkg(P('<w:keepNext/><w:pageBreakBefore/>'))},{ox:pkg(P('<w:keepNext w:val="0"/>'))}]);
 assert.match(await T.fixPageJump(d.api,{}),/已清除 1 个/);assert.deepEqual(Object.keys(d.put),['1']);assert.doesNotMatch(body(d.put[1]),/keepNext|pageBreakBefore/);assert.match(d.put[1],/<w:style [\s\S]*<w:keepNext\/>/);
 const e=doc([{ox:pkg(P(''))}]);assert.match(await T.fixPageJump(e.api,{}),/没有发现/);assert.deepEqual(e.put,[]);
});
test('“no break inside words” switches the break-inside-words option off, never on',async()=>{
 const T=(await load(DOCPLUS)).OfficeDocPlus.tools;
 // 没勾“允许西文在单词中间换行”的段落不用动
 const d=doc([{ox:pkg(P('<w:jc w:val="left"/>'))},{ox:pkg(P('<w:pStyle w:val="a"/><w:wordWrap w:val="0"/><w:jc w:val="left"/>'))}]);
 assert.match(await T.noBreakLatin(d.api,{}),/已关闭 1 个/);assert.deepEqual(Object.keys(d.put),['1']);assert.match(body(d.put[1]),/<w:pStyle w:val="a"\/><w:wordWrap w:val="1"\/><w:jc/);
 // 样式里勾着的：段落上明确写成不允许，位置在 pStyle 和编号后面
 const on='<w:style w:styleId="2"><w:pPr><w:wordWrap w:val="0"/></w:pPr></w:style>',e=doc([{ox:pkg(P('<w:pStyle w:val="2"/><w:numPr><w:ilvl w:val="0"/></w:numPr><w:jc w:val="left"/>'),on)},{ox:pkg(P(''),on)}]);
 assert.match(await T.noBreakLatin(e.api,{}),/已关闭 2 个/);assert.match(body(e.put[0]),/<\/w:numPr><w:wordWrap w:val="1"\/><w:jc/);assert.match(body(e.put[1]),/<w:p w14:paraId="1A" w:rsidR="00B1"><w:pPr><w:wordWrap w:val="1"\/><\/w:pPr><w:r /);
 for(const x of [...d.put,...e.put].filter(Boolean))assert.doesNotMatch(body(x),/w:wordWrap w:val="0"/);
});
test('the WPS version of the same tool goes the same way',async()=>{
 const src=await fs.readFile(new URL('../public/tools/doc-plus.js',import.meta.url),'utf8');assert.match(src,/if\(f\.WordWrap===0\|\|f\.WordWrap===false\)\{f\.WordWrap=-1;n\+\+;\}/);
});
test('aligned options keep the font, size and paragraph settings of the line',async()=>{
 const T=(await load(DOCPLUS)).OfficeDocPlus.tools,text='A. 过热 B. 断电 C. 换刀 D. 漏油';
 const d=doc([{text,ox:pkg(P('<w:pStyle w:val="a"/><w:tabs><w:tab w:val="left" w:pos="99"/></w:tabs><w:ind w:left="420"/>',text,'<w:rFonts w:eastAsia="宋体"/><w:sz w:val="24"/>'))}]);
 assert.match(await T.alignOptions(d.api,{confirmed:true}),/已对齐 1 组/);const x=body(d.put[0]);
 assert.match(x,/<w:pPr><w:pStyle w:val="a"\/><w:tabs><w:tab w:val="left" w:pos="2250"\/>[\s\S]*?<\/w:tabs><w:ind w:left="420"\/><\/w:pPr>/);assert.equal(x.match(/<w:sz w:val="24"\/>/g).length,7);
 assert.deepEqual([...x.matchAll(/<w:t [^>]*>([^<]*)</g)].map(m=>m[1]),['A. 过热','B. 断电','C. 换刀','D. 漏油']);assert.match(d.put[0],/<w:styles>/);
});
test('the table tool works with the settings the Office pane really has',async()=>{
 // 侧栏里的设置只有收藏和快捷键，没有表格配色：以前直接读下一层，每次都报“Office 版本不支持”。
 const store={},c=await load(['quick-engine.js','formula-engine.js','quick-host.js','doc-outline.js','office/office-docplus.js','office/office-shim.js'],{localStorage:{getItem:k=>store[k]||null,setItem(k,v){store[k]=v;}},document:{addEventListener(){},querySelector(){return null;},querySelectorAll(){return [];},getElementById(){return null;}},addEventListener(){},setTimeout(){},setInterval(){},navigator:{language:'zh-CN'}});
 assert.equal(c.WorkbenchSettings.snapshot().settings.table,undefined);let fill='';
 const t={isNullObject:false,load(){},getBorder(){return {};},rows:{getFirst:()=>({font:{},set shadingColor(v){fill=v;}})},autoFitWindow(){}};
 const said=await c.OfficeDocPlus.tools.tableBeautify({Word:{run:fn=>fn({sync:async()=>{},document:{getSelection:()=>({tables:{items:[],load(){}},parentTableOrNullObject:t})}})}},{});
 assert.match(said,/已美化 1 张表格/);assert.equal(fill,'#DDEBF7');
});
// 真的 Word 搜“,”会把“，”也找出来
const half=s=>s.replace(/[！-～]/g,ch=>String.fromCharCode(ch.charCodeAt(0)-0xfee0));
function wordText(lines){const ps=lines.map(t=>({text:t}));const find=(p,q)=>{const out=[];let at=-1;while((at=half(p.text).indexOf(half(q),at+1))>=0)out.push(at);return out.map(at=>({text:p.text.slice(at,at+q.length),insertText(v){p.text=p.text.slice(0,at)+v+p.text.slice(at+q.length);},insertComment(m){(p.notes=p.notes||[]).push([at,m]);}}));};
 ps.forEach(p=>{p.search=q=>({load(){},items:find(p,q)});});const paragraphs={load(){},items:ps};
 return {ps,api:{Word:{run:fn=>fn({sync:async()=>{},document:{body:{paragraphs},getSelection:()=>({load(){},text:'',paragraphs,search:q=>({load(){},items:ps.flatMap(p=>find(p,q))})})}})}}};}
test('a half-width comma is not mixed up with a full-width one',async()=>{
 const c=await load(['proof-engine.js','office/office-docplus.js','office/office-tools.js','office/office-batch2.js']),T=c.OfficeAddinTools;
 const d=wordText(['帐户信息，已经确认,谢谢配合。']);await T.run('word','proofCheck',d.api,{mode:'fix',confirmed:true});assert.equal(d.ps[0].text,'账户信息，已经确认，谢谢配合。');
 const e=wordText(['信息，已经确认,谢谢配合。']);await T.run('word','proofCheck',e.api,{mode:'comment'});assert.deepEqual(e.ps[0].notes.map(x=>x[0]),[7]);
 const f=wordText(['a,b，c']);assert.match(await T.run('word','replaceText',f.api,{find:',',replace:';',confirmed:true}),/已替换 1 处/);assert.equal(f.ps[0].text,'a;b，c');
});
test('a word typed twice is found, a verb doubled on purpose is not',async()=>{
 const P=(await load(['proof-engine.js'])).OfficeProof,hits=t=>[...P.check(t)].map(x=>x.text+'→'+x.fix);
 assert.deepEqual(hits('信息已经已经确认。'),['已经已经→已经']);assert.deepEqual(hits('我们我们先讨论讨论，再研究研究。'),['我们我们→我们']);
});
