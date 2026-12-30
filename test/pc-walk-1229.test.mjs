// 2026-12-29 在真的电脑上（Windows 11、Microsoft 365、WPS 12.1）逐个点出来的毛病，修好后防止回退。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs';import vm from 'node:vm';
import {toolsCode} from './helpers/tools-code.mjs';
const read=f=>fs.readFileSync(new URL('../public/'+f,import.meta.url),'utf8');
function bridge(app,host,confirm=()=>true){const asked=[];const window={Application:app,confirm:m=>{asked.push(m);return confirm(m);}};vm.runInNewContext(toolsCode(),{window,location:{pathname:'/addon/'+host+'/',search:''},URLSearchParams,Date,setTimeout,clearTimeout});return {T:window.OfficeTools,asked};}

test('WPS：自己会问清楚的工具，不再先问一遍“是否继续”；名单里的工具真的都会自己问',()=>{
 const {T}=bridge({},'et'),code=toolsCode();
 for(const host of ['wps','et','wpp'])for(const id of T.selfAsk[host]){const d=T.describe(id,host);assert.ok(d&&d.available,host+' '+id+' 要真的存在');}
 // 名单外、又没写 ownConfirm 的工具仍有通用确认
 assert.ok(!T.selfAsk.wps.includes('removeWatermark')&&!T.selfAsk.wps.includes('bodyFormat'));
 for(const id of ['splitByColumn','mergeSheets','deleteBlankRows','swapColumns','wrapIferror','fillBlanks']){const at=code.indexOf("'"+id+"'",code.indexOf('SELF_ASK')+1500);const body=code.slice(at,at+2600);assert.match(body,/L\.ask\(/,id+' 自己要问');}
});
test('WPS 演示：加页码只问一次，取消就不动',async()=>{
 const slides=[1,2,3].map(()=>({HeadersFooters:{SlideNumber:{Visible:false}}}));const d={Name:'a.pptx',FullName:'a.pptx',Slides:{Count:3,Item:i=>slides[i-1]}},app={ActivePresentation:d};
 const no=bridge(app,'wpp',()=>false);assert.equal(await no.T.runFromUi('slideNumbers',{}),'已取消。');assert.equal(no.asked.length,1);assert.deepEqual(slides.map(s=>s.HeadersFooters.SlideNumber.Visible),[false,false,false]);
 const yes=bridge(app,'wpp');assert.match(await yes.T.runFromUi('slideNumbers',{}),/2 页/);assert.equal(yes.asked.length,1,'只问一次');assert.match(yes.asked[0],/备份当前文件/,'提醒不能一次撤销');assert.deepEqual(slides.map(s=>s.HeadersFooters.SlideNumber.Visible),[false,true,true]);
});
test('WPS 演示没有状态栏：改幻灯片的工具做完要弹出结果，取消不弹',()=>{
 const main=read('main.js');assert.match(main,/h==='wpp'&&\(x\.group==='slide'\|\|x\.group==='slideout'\)/);assert.match(main,/if\(\/\^已取消\/\.test\(source\(text\)\)\)return;/);
});
test('WPS 表格按列拆分：只点一格时认出整张表，只问一次',async()=>{
 const values=[['品号','名称'],['001','轴承'],['002','皮带'],['001','轴承']];
 const region={Row:1,Column:1,Rows:{Count:4},Columns:{Count:2},MergeCells:false,Value2:values};
 const cell={Row:2,Column:1,Rows:{Count:1},Columns:{Count:1},MergeCells:false,Value2:'001',CurrentRegion:region};
 const app={ActiveWorkbook:{Name:'a.xlsx',FullName:'a.xlsx'},ActiveSheet:{Name:'出库'},Selection:cell,ActiveCell:cell};
 const {T,asked}=bridge(app,'et',()=>false);assert.equal(await T.runFromUi('splitByColumn',{}),'已取消。');
 assert.equal(asked.length,1);assert.match(asked[0],/按“品号”拆成 2 张新工作表/);
 cell.CurrentRegion=cell;await assert.rejects(bridge(app,'et').T.runFromUi('splitByColumn',{}),/没认出表格/);
});

function officeTools(){const c={console,URLSearchParams};c.window=c;c.globalThis=c;vm.createContext(c);for(const f of ['sheet-logic.js','office/office-docplus.js','office/office-sheetplus.js','office/office-tools.js'])vm.runInContext(read(f),c);return c.OfficeAddinTools;}
const body=x=>({value:'<pkg:package><w:body>'+x+'<w:sectPr/></w:body></pkg:package>'});
test('Word 清理空段落：分页符、分节符、图片所在的段落不删',async()=>{
 const T=officeTools(),gone=[],rows=[['第一段',''],['','<w:p/>'],['','<w:p><w:r><w:br w:type="page"/></w:r></w:p>'],['','<w:p><w:r><w:drawing/></w:r></w:p>'],['','<w:p><w:pPr><w:jc/><w:sectPr/></w:pPr></w:p>'],['　','<w:p/>'],['','<w:p><w:r><w:br/></w:r></w:p>']];
 const items=rows.map(([text,xml],i)=>({text,getOoxml:()=>body(xml),delete(){gone.push(i);}}));
 const api={Word:{run:fn=>fn({document:{getSelection:()=>({text:'x',load(){},paragraphs:{items,load(){}}})},sync:async()=>{}})}};
 const msg=await T.run('word','cleanEmptyParagraphs',api);assert.deepEqual(gone,[1,5,6]);assert.match(msg,/已删除 3 个空段落。有分页符、图片或公式的 3 段保留。/);
});
test('Word：没选文字时直接说，不先问“是否继续”',async()=>{
 const T=officeTools();let text='';const api={Word:{run:fn=>fn({document:{getSelection:()=>({get text(){return text;},load(){}})},sync:async()=>{}})}};
 assert.match(await T.precheck('word','addCjkSpace',api),/请先选中/);assert.equal(await T.precheck('word','heading1',api),'');assert.equal(await T.precheck('excel','addCjkSpace',api),'');text='有字';assert.equal(await T.precheck('word','addCjkSpace',api),'');
 assert.match(read('office/taskpane.js'),/T\.precheck\?await T\.precheck/);
});
test('侧栏：提示和确认框出现时收起搜索结果，滚动时留出搜索框的高度',()=>{
 const pane=read('office/taskpane.js'),search=read('office/office-findability.js');
 assert.equal((pane.match(/confirmBox'\)\.scrollIntoView/g)||[]).length,0,'都走 reveal');assert.match(pane,/function reveal\(el\)\{if\(root\.OfficeSearch\)root\.OfficeSearch\.close\(\)/);
 assert.match(search,/scrollPaddingTop/);assert.match(search,/window\.OfficeSearch=\{close:close\}/);assert.match(read('quick-panel.js'),/scrollPaddingTop/);
 assert.ok(!search.includes("slice(0,3)"),'没有结果时不拿不相干的功能凑数');assert.match(search,/className='search-hit'/);assert.match(read('office/taskpane.css'),/\.search-hit\{/);
});
test('搜索：工具被方法卡代替时，用工具自己的名字也搜得到',()=>{
 const c={};c.window=c;vm.runInNewContext(read('findability.js'),c);const card={id:'mc1',label:'杂乱表格统一行高列宽',desc:'统一',run:'tableBeautify',runLabel:'表格一键美化'};
 assert.equal(c.Findability.search([card],'表格美化',5).length,1);assert.equal(c.Findability.score(card,'表格一键美化'),295);
});
