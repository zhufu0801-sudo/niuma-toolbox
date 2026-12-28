// 2026-12-28：抄到别的格子时，编号、身份证号、日期不能变样。真的 Excel 里点出来的：001 会变成 1、日期变成 43556 或 ########、日文版写进中文提示。
import test from 'node:test';import assert from 'node:assert/strict';import vm from 'node:vm';import fs from 'node:fs';
import {toolsCode} from './helpers/tools-code.mjs';import {makeBook,makeApp} from './helpers/et-mock.mjs';
const read=f=>fs.readFileSync(new URL('../public/'+f,import.meta.url),'utf8'),plain=x=>JSON.parse(JSON.stringify(x)),code=toolsCode();
const ID='110105194912310021';
function wps(rows,sel,ja){const book=makeBook({S:rows}),app=makeApp(book);app.select(sel);const window={Application:app,confirm:()=>true};if(ja)window.OfficeI18n={lang:()=>'ja',t:japanese().t};
  vm.runInNewContext(code,{window,fetch:async()=>{throw Error('no network');},location:{pathname:'/addon/et/'},setTimeout,clearTimeout,URLSearchParams});const src=book.list[0];
  return {T:window.OfficeTools,src,out:()=>book.list[book.list.length-1],book};}
function japanese(){const c={navigator:{languages:['ja']},localStorage:{getItem:()=>'ja',setItem(){}},setTimeout(){}};c.window=c;vm.createContext(c);for(const f of ['i18n-ja.js','i18n-ja-extra.js','i18n.js'])vm.runInContext(read(f),c);return c.OfficeI18n;}
const grid=(ws,h,w)=>Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>ws.cell(i+1,j+1).Value2??''));

test('写回去会被改掉的文字才加 \'，普通文字照写；提取的数字还能求和',()=>{
  const c={};vm.runInNewContext(read('sheet-logic.js'),{window:c});const S=c.OfficeSheetLogic;
  for(const s of ['001','0012',ID,'12-3','3/4','2026/12/1','１２','5%','1.5E3','1:30','午前9:00','令和8年11月12日','R8.11.12','Mar 5','TRUE','=A1','-x',"'a"])assert.equal(S.keep(s),"'"+s,s);
  for(const s of ['张三','轴承6204','A-1001','12kg','東京都千代田区1-1','Marie 3号机','',' '])assert.equal(S.keep(s),s);assert.equal(S.keep(12),12);assert.equal(S.keep(null),'');
  assert.equal(S.keepNumber('12.5'),'12.5');assert.equal(S.keepNumber('-3'),'-3');assert.equal(S.keepNumber('0571'),"'0571");assert.equal(S.keepNumber(ID),"'"+ID);assert.equal(S.keepNumber('12.5 3'),"'12.5 3");
  for(const x of ['1,200','5%','-5','12.5','2026/12/1','张三','1:30'])assert.equal(S.paste(x),x,x);for(const x of ['001','0571',ID,'12-3','3/4','=A1','+81','-x'])assert.equal(S.paste(x),"'"+x,x);
  assert.equal(S.shown(43556,'yyyy/m/d'),'2019/4/1');assert.equal(S.shown(43556,'[$-411]ggge"年"m"月"d"日";@'),'2019/4/1');assert.equal(S.shown(0.25,'0%'),'25%');assert.equal(S.shown(43556,'General'),'43556');assert.equal(S.shown(1500,'0.00E+00'),'1500');assert.equal(S.shown(3400,'¥#,##0'),'3400');
});
test('WPS：转置、多列堆成一列、拆成多行后，编号、身份证号、日期都不变样',async()=>{
  const rows=[['编号','入职日期','身份证号','备注'],['001',43556,ID,'甲、乙'],['0020',44000,'11010519491231002X','12-3']],make=sel=>{const x=wps(rows,sel);for(const r of [2,3])x.src.cell(r,2).NumberFormat='yyyy/m/d';return x;};
  let x=make('A1:D3');await x.T.run('transposeRange',{host:'et'});assert.deepEqual(grid(x.out(),4,3),[['编号','001','0020'],['入职日期',43556,44000],['身份证号',ID,'11010519491231002X'],['备注','甲、乙','12-3']]);
  assert.deepEqual([1,2,3].map(c=>x.out().cell(2,c).NumberFormat),['General','yyyy/m/d','yyyy/m/d']);
  x=make('A2:B3');await x.T.run('stackColumns',{host:'et'});assert.deepEqual(grid(x.out(),4,1).flat(),['001','0020',43556,44000]);assert.deepEqual([1,2,3,4].map(r=>x.out().cell(r,1).NumberFormat),['General','General','yyyy/m/d','yyyy/m/d']);
  x=make('D2:D3');await x.T.run('splitToRows',{host:'et'});assert.deepEqual(grid(x.out(),4,4),[rows[0],['001',43556,ID,'甲'],['001',43556,ID,'乙'],rows[2]]);assert.equal(x.out().cell(3,2).NumberFormat,'yyyy/m/d');
  const y=wps(rows,'A2:B3');for(const r of [2,3])y.src.cell(r,2).NumberFormat='yyyy/m/d';y.src.cell(2,3).Value2=undefined;y.src.cell(3,3).Value2=undefined;await y.T.run('joinColumns',{host:'et',separator:' '});assert.equal(y.src.cell(2,3).Value2,'001 2019/4/1');
});
test('WPS：清理空格、空白填上一格、全角半角、提取数字不把编号变成数字',async()=>{
  let x=wps([['001'],[undefined],['002']],'A1:A3');await x.T.run('fillBlanks',{host:'et'});assert.equal(x.src.cell(2,1).Value2,'001');
  x=wps([['０１２'],['ＡＢ１']],'A1:A2');await x.T.run('zenHan',{host:'et'});assert.deepEqual([1,2].map(r=>x.src.cell(r,1).Value2),['012','AB1']);
  x=wps([['区号0571'],['单价12元']],'A1:A2');await x.T.run('extractNumbers',{host:'et'});assert.deepEqual([1,2].map(r=>x.src.cell(r,2).Value2),['0571',12]);
});
test('日文版：手机号、身份证检查写进格子的也是日文',async()=>{
  const x=wps([['13800000001'],['1380000000'],['02012345678']],'A1:A3',true);await x.T.run('phoneCheck',{host:'et'});assert.deepEqual([1,2,3].map(r=>x.src.cell(r,2).Value2),['有効：138 0000 0001','桁数が違います（10 桁）','番号の先頭が違います']);
  const y=wps([['110105194912310029'],['12']],'A1:A2',true);await y.T.run('idCardInfo',{host:'et'});assert.deepEqual([1,2].map(r=>y.src.cell(r,2).Value2),['チェックデジットが違います。番号を確認してください','18 桁の身分証番号ではありません']);
});

// ---- Excel（Office.js）----
// 和真的 Excel 一样：没有 load 的属性一读就报错；autofit 以后才知道新列宽。
function range(cells,r0,c0,h,w,writes){const loaded=new Set(),need=k=>{if(!loaded.has(k))throw Error("The property '"+k+"' is not available. Before reading the property's value, call the load method");};
  const at=(i,j)=>(cells[(r0+i)+','+(c0+j)]||={v:'',f:'General'}),map=fn=>Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>fn(at(i,j))));
  const width=k=>cells['w'+(c0+k)]??(cells['w'+(c0+k)]=8);
  const R={load(p){(Array.isArray(p)?p:String(p).split(',')).forEach(x=>loaded.add(x.trim()));return R;},getCell:(i,j)=>range(cells,r0+i,c0+j,1,1,writes),getColumn:j=>range(cells,r0,c0+j,h,1,writes),getOffsetRange:(i,j)=>range(cells,r0+i,c0+j,h,w,writes),getUsedRange:()=>R,
    get rowCount(){need('rowCount');return h;},get columnCount(){need('columnCount');return w;},get rowIndex(){return r0;},get columnIndex(){return c0;},get address(){need('address');return 'S!A1';},
    get values(){need('values');return map(x=>x.v);},set values(m){m.forEach((l,i)=>l.forEach((v,j)=>{const x=at(i,j);x.v=typeof v==='string'&&v[0]==="'"?v.slice(1):typeof v==='string'&&x.f!=='@'&&/^\d+$/.test(v)?Number(v):v;}));},
    get formulas(){need('formulas');return map(x=>x.v);},get numberFormat(){need('numberFormat');return map(x=>x.f);},set numberFormat(m){m.forEach((l,i)=>l.forEach((f,j)=>{at(i,j).f=f;}));},
    format:{load(){},get columnWidth(){return width(0);},set columnWidth(v){cells['w'+c0]=v;},autofitColumns(){for(let k=0;k<w;k++)cells['w'+(c0+k)]=Math.max(...Array.from({length:h},(_,i)=>{const x=at(i,k);return x.f==='yyyy/m/d'?10:String(x.v).length;}));}},
    worksheet:{getRangeByIndexes:(a,b,c,d)=>range(cells,a,b,c,d,writes)}};return R;}
function excel(rows,fmts){const cells={};rows.forEach((l,i)=>l.forEach((v,j)=>{cells[i+','+j]={v,f:fmts&&fmts[i]&&fmts[i][j]||'General'};}));const made=[],sel=range(cells,0,0,rows.length,rows[0].length);
  const sheets={load(){},items:[],add(name){const c={},ws={name,cells:c,load(){},activate(){},getRangeByIndexes:(a,b,d,e)=>range(c,a,b,d,e),getUsedRange:()=>range(c,0,0,1,1),getRange:()=>({format:{font:{}}})};made.push(ws);return ws;}};
  return {cells,made,api:{Excel:{run:fn=>fn({sync:async()=>{},workbook:{getSelectedRange:()=>sel,worksheets:sheets}})}}};}
function pane(ja){const c={console,setTimeout(){},navigator:{languages:[ja?'ja':'zh']},localStorage:{getItem:()=>ja?'ja':'zh',setItem(){}}};c.window=c;vm.createContext(c);for(const f of ['i18n-ja.js','i18n-ja-extra.js','i18n.js','locale-engine.js','sheet-logic.js','office/office-sheetplus.js','office/office-tools.js'])vm.runInContext(read(f),c);return c;}
const got=(cells,h,w)=>Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>cells[i+','+j].v));

test('Excel：姓名对齐只读了 address 就去数行数，每次都报错；现在能用',async()=>{
  const X=pane().OfficeSheetPlus.tools,m=excel([['张三'],['欧阳小明']]);assert.match(await X.alignNames(m.api,{}),/分散对齐/);
});
test('Excel：转置、堆成一列、合一格后，编号和日期不变样',async()=>{
  const X=pane().OfficeSheetPlus.tools,rows=[['001',43556],[ID,44000]],f=[['@','yyyy/m/d'],['@','yyyy/m/d']];
  let m=excel(rows,f);await X.transposeRange(m.api,{});assert.deepEqual(got(m.made[0].cells,2,2),[['001',ID],[43556,44000]]);assert.equal(m.made[0].cells['1,0'].f,'yyyy/m/d');assert.equal(m.made[0].cells['0,0'].f,'General');
  m=excel(rows,f);await X.stackColumns(m.api,{});assert.deepEqual(got(m.made[0].cells,4,1).flat(),['001',ID,43556,44000]);
  m=excel(rows,f);await X.joinColumns(m.api,{separator:' '});assert.equal(m.cells['0,2'].v,'001 2019/4/1');
  m=excel([['001'],[''],['002']]);await pane().OfficeAddinTools.run('excel','fillBlanks',m.api,{confirmed:true});assert.equal(m.cells['1,0'].v,'001');
  m=excel([[43556],['']],[['yyyy/m/d'],['General']]);await pane().OfficeAddinTools.run('excel','fillBlanks',m.api,{confirmed:true});assert.equal(m.cells['1,0'].f,'yyyy/m/d');
  m=excel([[' 001 ']]);await pane().OfficeAddinTools.run('excel','trimCells',m.api,{});assert.equal(m.cells['0,0'].v,'001');
});
test('Excel：写日期的列太窄会加宽，本来够宽的不改窄；日文版写进格子的是日文',async()=>{
  let m=excel([['2026/12/1']]);await pane().OfficeSheetPlus.tools.textToNumber(m.api,{confirmed:true});assert.equal(m.cells.w0,10);
  m=excel([['2026/12/1']]);m.cells.w0=30;await pane().OfficeSheetPlus.tools.textToNumber(m.api,{confirmed:true});assert.equal(m.cells.w0,30);
  const J=pane(true).OfficeAddinTools;m=excel([['令和元年5月1日']]);await J.run('excel','toSeireki',m.api,{});assert.equal(m.cells['0,1'].v,43586);assert.equal(m.cells.w1,10);
  m=excel([['13800000001'],['1380000000']]);await J.run('excel','phoneCheck',m.api,{});assert.deepEqual([m.cells['0,1'].v,m.cells['1,1'].v],['有効：138 0000 0001','桁数が違います（10 桁）']);
  m=excel([['110105194912310029']]);await J.run('excel','idCardInfo',m.api,{});assert.equal(m.cells['0,1'].v,'チェックデジットが違います。番号を確認してください');
});
