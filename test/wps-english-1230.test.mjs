// 2026-12-30：在真的 WPS 里用英文界面走一遍查出的毛病。
import test from 'node:test';import assert from 'node:assert/strict';import vm from 'node:vm';import fs from 'node:fs';
import {toolsCode} from './helpers/tools-code.mjs';import {makeBook,makeApp} from './helpers/et-mock.mjs';
import {planStudio} from '../lib/studio.mjs';
const read=f=>fs.readFileSync(new URL('../public/'+f,import.meta.url),'utf8'),load=(...f)=>{const w={};w.window=w;w.globalThis=w;vm.createContext(w);for(const x of f)vm.runInContext(read(x),w);return w;};
function wps(rows,sel){const book=makeBook({S:rows}),app=makeApp(book);app.select(sel);const window={Application:app,confirm:()=>true};
  vm.runInNewContext(toolsCode(),{window,fetch:async()=>{throw Error('no network');},location:{pathname:'/addon/et/'},setTimeout,clearTimeout,URLSearchParams});return {T:window.OfficeTools,src:book.list[0],book};}

test('PPT 版式：要点正好占满一行也排得进（算高度和排版用同一个宽度）',()=>{
  for(const lang of ['en','zh'])for(let n=20;n<=90;n+=1){const word=lang==='en'?'Check the valve again soon '.repeat(5).slice(0,n).trim():'检查阀门'.repeat(25).slice(0,n);
    planStudio({title:'T',subtitle:'',theme:'midnight',lang,outline:'A\n- '+word+'\n- '+word+'\n\nB\n- '+word});}
});
test('Word 转 PPT：英文按半个字算长度、不从单词中间截断，英文句号也认',()=>{
  const O=load('doc-outline.js').OfficeDocOutline,P=(text,level=10)=>({text,level,style:level===1?'Heading 1':'Normal'});
  const pts=t=>[...O.build([P('A',1),P(t)],{name:'x'}).sections[0].points][0];
  const s='We will check it again next week and send the results to the customer.';assert.equal(pts(s),s);assert.equal(pts(s+' Then we wait.'),s);
  const long=pts('Maintenance '.repeat(20).trim());assert.match(long,/Maintenance…$/);assert.ok(long.length<=121);
  assert.equal(pts('Vibration dropped from 7.1 mm/s to 2.3 mm/s after repair'),'Vibration dropped from 7.1 mm/s to 2.3 mm/s after repair');
});
test('WPS 表格：全选整张表也能清理空格；只选一格时自动列宽管整张表；按列拆分不为空行多建一张表',async()=>{
  let x=wps([[' a ','b'],['c ',1]],'A1:XFD1048576');await x.T.run('trimCells',{host:'et'});assert.equal(x.src.cell(1,1).Value2,'a');assert.equal(x.src.cell(2,1).Value2,'c');
  x=wps([['aaaa','b']],'A1:A1');assert.match(await x.T.run('fitColumns',{host:'et'}),/整张表/);
  x=wps([['部门','金额'],['销售',1],[undefined,undefined],['财务',2]],'A1:A4');await x.T.run('splitByColumn',{host:'et'});assert.deepEqual(x.book.list.map(w=>w.Name),['S','销售','财务']);
});
test('日期：认得英文写法；Word 文字里也能统一',()=>{
  const D=load('date-engine.js').OfficeDates,iso=s=>{const d=D.parse(s);return d&&D.format(d,'iso');};
  for(const [s,v] of Object.entries({'January 15, 2027':'2027-01-15','Jan 5, 2027':'2027-01-05','15 January 2027':'2027-01-15','Sat, Nov 21, 2026':'2026-11-21','Sept. 3, 2026':'2026-09-03','3rd March 2026':'2026-03-03'}))assert.equal(iso(s),v,s);
  for(const s of ['Foo 3, 2026','Feb 30, 2026','Room 15, 2027'])assert.equal(D.parse(s),null,s);
  const re=vm.runInNewContext(read('tools/dates.js').match(/var IN_TEXT=(\/.*\/g);/)[1]);
  assert.deepEqual(Array.from('due on January 15, 2027. or 3 May 2026, and Sat, Nov 21, 2026; 2026-01-08 maybe 2026'.match(re)),['January 15, 2027','3 May 2026','Sat, Nov 21, 2026','2026-01-08']);
});
test('错别字与标点：英文的重复词、标点前空格、逗号后少空格、多余空格、半角括号；正常写法不误报',()=>{
  const P=load('proof-engine.js').OfficeProof,fix=t=>P.apply(t,P.check(t));
  for(const [a,b] of [['The the alarm log needs a second look.','The alarm log needs a second look.'],['to 2.3 mm/s .','to 2.3 mm/s.'],['on 2027-01-08 ,and send the  results','on 2027-01-08, and send the results'],['the pump,and the valve','the pump, and the valve']])assert.equal(fix(a),b);
  assert.deepEqual(Array.from(P.check('It is fine (see page 3.'),x=>x.kind),['bracket']);
  for(const ok of ['a) one b) two','We had had it. I think that that is ok.','.NET is fine, e.g. 1,200 and 1 .5','See http://a.com/x?a=bb,cc dd','Wait ... done (yes).','Vitamin A a day','End of line.  Next sentence.',':)','设备 A 已修好。'])assert.deepEqual(Array.from(P.check(ok),x=>x.text),[],ok);
});
test('演示：英文文字看西文字体，不把主题字体误当成 Arial',()=>{
  const s=read('tools/slides.js'),fontOf=vm.runInNewContext('('+s.match(/function fontOf\(range\)\{.*\}/)[0]+')');
  const f={Name:'Calibri',NameFarEast:'Arial'};assert.equal(fontOf({Text:'Weekly review',Font:f}),'Calibri');assert.equal(fontOf({Text:'周报',Font:{Name:'Calibri',NameFarEast:'微软雅黑'}}),'微软雅黑');
});
test('Excel：全选整张表时只处理有内容的那一块；空表说清楚',async()=>{
  const w={};vm.runInNewContext(read('office/office-tools.js'),{window:w,Promise});const run=async used=>{const writes=[],all={rowCount:1048576,columnCount:16384,load(){},getUsedRangeOrNullObject:()=>used,getCell(){throw Error('不该写到整张表上');}};
    if(!used.isNullObject)used.getCell=(i,j)=>({set values(v){writes.push([i,j,v[0][0]]);}});const ctx={workbook:{getSelectedRange:()=>all},sync:async()=>{}};return [await w.OfficeAddinTools.run('excel','trimCells',{Excel:{run:fn=>fn(ctx)}}),writes];};
  const [,writes]=await run({rowCount:1,columnCount:2,values:[[' a ','b']],formulas:[[' a ','b']],load(){}});assert.deepEqual(writes,[[0,0,'a']]);
  await assert.rejects(run({isNullObject:true,load(){}}),/没有内容/);
});
