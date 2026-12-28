// 2026-12-28 用 skill 把本机网页逐页查出来的毛病：改好以后在这里守住。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs';import os from 'node:os';import path from 'node:path';import vm from 'node:vm';import {fileURLToPath} from 'node:url';
import JSZip from 'jszip';import ExcelJS from 'exceljs';
import {toolsCode} from './helpers/tools-code.mjs';import {createSettingsStore} from '../lib/settings.mjs';import {exportModule} from '../lib/module-export.mjs';import {exportFile} from '../lib/workspace.mjs';import {createCoachServer} from '../server.mjs';
const PUBLIC=fileURLToPath(new URL('../public/',import.meta.url)),read=f=>fs.readFileSync(path.join(PUBLIC,f),'utf8');

test('工具目录里的每个工具都有名字和说明（以前有两行显示“undefined”）',()=>{
 const store={getItem:()=>null,setItem(){}},window={Application:{PluginStorage:store},confirm:()=>true,localStorage:store};
 vm.runInNewContext(toolsCode(),{window,location:{pathname:'/addon/wps/',search:''},URLSearchParams,Date});
 for(const host of ['wps','et','wpp']){const list=window.OfficeTools.list(host);assert.ok(list.length>30,host);assert.deepEqual(Array.from(list).filter(x=>!x.label||!x.desc).map(x=>x.id),[],host);}
});

test('代码里不再把中文和日文写在同一句提示里',()=>{
 // “法人番号 / インボイス登録番号”这类本来就是日文名称，不算。
 const allowed=[/法人番号 \/ インボイス登録番号/,/^担当・課長・部長 \/ /,/^印影 \/ 署名 PNG の場所$/],found=[];
 const files=[...fs.readdirSync(PUBLIC).filter(f=>/\.(js|html)$/.test(f)&&!/^i18n/.test(f)),...fs.readdirSync(path.join(PUBLIC,'tools')).filter(f=>f.endsWith('.js')).map(f=>'tools/'+f),...['startup','workflows','file-dialog'].map(f=>'../lib/'+f+'.mjs')];
 for(const f of files)for(const m of read(f).matchAll(/(['"`>])([^'"`<>\n]*[\u4e00-\u9fff][^'"`<>\n]*) \/ ([^'"`<>\n]*[\u3040-\u30ff][^'"`<>\n]*)(?=['"`<])/g)){
  const left=m[2],whole=m[2]+' / '+m[3];
  if(/[\u3040-\u30ff]/.test(left)||allowed.some(a=>a.test(whole)))continue; // 左边也有假名，就是一句日文
  if(/[\u4e00-\u9fff]/.test(left)&&!/^(Declare|最大行番号)/.test(left))found.push(f+'：'+whole.slice(0,80));
 }
 assert.deepEqual(found,[]);
});

test('PDF、工作流页面没写语言时跟着设置走，不再一律中文',()=>{
 assert.match(read('pdf.js'),/savedLanguage\(\)/);assert.match(read('pdf.js'),/await savedLanguage\(\);/);
 assert.match(read('workflow-editor.js'),/await WorkbenchSettings\.ready\(\)/);assert.match(read('workflow-editor.js'),/OfficeI18n\?\.lang\(\)/);
});

test('流程检查的提示在日文界面是日文',()=>{
 const window={OfficeI18nJa:{},OfficeI18nJaRules:[]};const box={window,URLSearchParams,setTimeout(){},setInterval(){}};vm.createContext(box);
 for(const f of ['i18n-ja.js','i18n-ja-extra.js','i18n.js'])vm.runInContext(read(f),box);
 window.OfficeI18n.use('ja');const t=window.OfficeI18n.t;
 for(const s of ['请填写 1～80 字的流程名','每个流程需要 1～20 步','第 3 步：步骤顺序不正确，转 PDF 后不能接文档步骤','第 2 步：不认识的步骤：abc','预设流程不能删除','编辑第 2 个内容块','内容块 1 第 2 行第 3 列','第 4 页预览'])assert.doesNotMatch(t(s),/[请个骤预览删转这辑块编]/,s+' → '+t(s));
 assert.equal(t('第 3 步：合并只能在批量模式用一次'),'ステップ 3：結合は一括モードで 1 回だけ使えます。');
});

test('正文默认字体：日文界面是日文字体，切回中文还是宋体',async()=>{
 const store=createSettingsStore('',{backupDir:'/tmp/备份',locale:'zh-CN'});
 let shot=await store.update({ui:{language:'ja'}});assert.equal(shot.settings.text.font,'Yu Mincho');assert.equal(shot.defaults.text.font,'Yu Mincho');
 shot=await store.update({text:{font:'Yu Mincho',size:11}});assert.equal(shot.settings.text.font,'Yu Mincho');
 shot=await store.update({ui:{language:'zh'}});assert.equal(shot.settings.text.font,'宋体');assert.equal(shot.settings.text.size,11);
 shot=await store.update({text:{font:'楷体'}});assert.equal((await store.update({ui:{language:'ja'}})).settings.text.font,'楷体');
});

test('日文界面导出的文件用日文字体和日文表名',async()=>{
 const card={title:'t',block:{type:'table',rows:[['品名','数量'],['軸受','001']]}};
 const xlsx=new ExcelJS.Workbook();await xlsx.xlsx.load(await exportModule(card,'xlsx',{japanese:true}));assert.equal(xlsx.worksheets[0].name,'カード');assert.equal(xlsx.worksheets[0].getCell('A1').font.name,'Yu Mincho');
 const doc=await (await JSZip.loadAsync(await exportModule(card,'docx',{japanese:true}))).file('word/document.xml').async('string');assert.match(doc,/Yu Mincho/);assert.doesNotMatch(doc,/宋体/);
 for(const make of [()=>exportModule(card,'pptx',{japanese:true}),()=>exportFile([card.block,{type:'text',text:'点検結果'}],'pptx',{japanese:true})]){const slide=await (await JSZip.loadAsync(await make())).file('ppt/slides/slide1.xml').async('string');assert.match(slide,/Yu Gothic/);assert.doesNotMatch(slide,/YaHei/);}
 const zh=await (await JSZip.loadAsync(await exportFile([card.block],'pptx'))).file('ppt/slides/slide1.xml').async('string');assert.match(zh,/Microsoft YaHei/);
});

test('启动页可以查 Office 的本机服务，别的页面仍然只能连自己',async()=>{
 const server=createCoachServer({settingsFile:path.join(fs.mkdtempSync(path.join(os.tmpdir(),'audit-')),'settings.json')});await new Promise(r=>server.listen(0,'127.0.0.1',r));const base='http://127.0.0.1:'+server.address().port;
 try{
  const rule=async p=>(await fetch(base+p)).headers.get('content-security-policy').match(/connect-src [^;]*/)[0];
  assert.equal(await rule('/start.html'),"connect-src 'self' https://localhost:39128");assert.equal(await rule('/tools.html'),"connect-src 'self'");
  // 已经拿掉的旧页面（“AI 操作教练”）；旧地址 /sidebar.html 仍然转到工具箱侧栏。
  assert.equal((await fetch(base+'/welcome.html')).status,404);assert.match(await (await fetch(base+'/sidebar.html')).text(),/办公工具箱/);
 }finally{await new Promise(r=>server.close(r));}
});
