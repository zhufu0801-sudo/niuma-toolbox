// 英文界面：界面上的字、操作后的提示、做出来的文件名都要是英文；中文用户的界面不受影响。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs';import vm from 'node:vm';import path from 'node:path';
import {languageOf,localeLanguage,backupName,outputDirectory} from '../lib/settings.mjs';
import {officeManifest} from '../lib/mac-install.mjs';
import {useResultLanguage,named,resultLanguage} from '../lib/result-names.mjs';
const pub=f=>fs.readFileSync(new URL('../public/'+f,import.meta.url),'utf8'),CJK=/[぀-ヿ一-鿿]/;
function load({pref='en',nav='en-US',source=pub('i18n.js')}={}){const w={localStorage:{getItem:k=>k==='officeTools.lang'?pref:null,setItem(){}},navigator:{language:nav,languages:[nav]},setTimeout(){},setInterval(){}};w.window=w;vm.createContext(w);for(const f of ['i18n-ja.js','i18n-ja-extra.js','i18n-en.js'])vm.runInContext(pub(f),w);vm.runInContext(source,w);return w;}
const E=load().OfficeI18nEn;
test('顶部一栏的名称和说明都有英文',()=>{
 const w={};w.window=w;vm.runInNewContext(pub('ribbon-text.js'),w);const left=[];
 for(const [id,x] of Object.entries(w.OfficeRibbonText))for(const k of ['label','tip'])if(x[k]&&CJK.test(E.translate(x[k]).replace(/壹仟贰佰叁拾肆元伍角|令和8年/g,'')))left.push(id+'.'+k+'：'+E.translate(x[k]));
 assert.deepEqual(left.filter(x=>!/令和|壹|はがき|です・ます|一、|“記”/.test(x)),[]);
});
test('各个页面里写着的字都有英文',()=>{
 const left=[];for(const f of ['start.html','settings.html','tools.html','pdf.html','workflow.html','studio.html','workspace.html','ai-guide.html','usage-notice.html','office/taskpane.html']){
  const html=pub(f).replace(/<(script|style|noscript)[\s\S]*?<\/\1>/g,'').replace(/<!--[\s\S]*?-->/g,'').replace(/<(\w+)[^>]*translate="no"[^>]*>[^<]*<\/\1>/g,'');
  for(const m of html.matchAll(/>([^<]+)<|\s(?:placeholder|title|aria-label|alt)="([^"]+)"/g)){const s=(m[1]||m[2]).replace(/&nbsp;/g,' ').replace(/&#10;/g,'\n').replace(/&#9;/g,'\t').replace(/&amp;/g,'&').replace(/&gt;/g,'>').replace(/&lt;/g,'<').trim();if(CJK.test(s)&&CJK.test(E.translate(s))&&!/^(中文|日本語|はがき)/.test(s))left.push(f+'：'+s.slice(0,60));}}
 assert.deepEqual(left,[]);
});
test('句式里的空位，中文和英文对得上',()=>{for(const [k,v] of Object.entries(E.templates)){const a=[...new Set(k.match(/\{\d+\}/g))].sort(),b=[...new Set(v.match(/\{\d+\}/g)||[])].sort();assert.ok(b.every(x=>a.includes(x)),k+' → '+v);}});
test('操作后的提示整句换成英文，数字、文件位置不变',()=>{
 for(const [zh,en] of [
  ['已删除 1 行重复数据','1 duplicate row deleted'],
  ['将执行“清理空格”，修改当前文档或选区。不满意可以按 Ctrl+Z 撤销。是否继续？','This runs “Clean up spaces” and changes the current document or selection. If you do not like the result, press Ctrl+Z. Continue?'],
  ['已把 3 张图片存到：C:\\资料\\报告-图片\n文档本身没有改动。','3 pictures were saved to: C:\\资料\\报告-图片\nThe document itself was not changed.'],
  ['错别字 3 处、标点 6 处','3 typos, 6 punctuation'],
  ['将把公式写入 B2，其中 1 个单元格已有内容，会被覆盖。\nWPS 表格的撤销不能还原这一步。是否继续？','The formula will be written to B2. 1 cell already has content and will be overwritten.\nUndo in WPS Spreadsheets cannot restore this step. Continue?']
 ])assert.equal(load().OfficeI18n.t(zh).replace(/ +\n/g,'\n'),en);
});
test('用户自己的文字、文件名不动，也不会换成半中半英',()=>{const I=load().OfficeI18n;
 for(const s of ['本季度销售额 1200 万元，同比增长 15%。主要来自华东地区的新客户。','会议纪要.docx','请各部门负责人准时参加，并准备好本季度的工作总结。'])assert.equal(I.t(s),s);});
test('英文里表格、文字两种卡片叫 Table、Text，不是 WPS 程序的名字',()=>{const I=load().OfficeI18n;assert.equal(I.block('table'),'Table');assert.equal(I.block('text'),'Text');assert.equal(I.t('文字'),'Writer');assert.equal(load({pref:'zh'}).OfficeI18n.block('text'),'文字');});
test('中文包在英文 Windows 上仍是中文；英文包、源码是英文',()=>{
 assert.equal(load({pref:'auto'}).OfficeI18n.lang(),'en');assert.equal(load({pref:'auto',nav:'zh-CN'}).OfficeI18n.lang(),'zh');assert.equal(load({pref:'auto',nav:'ja-JP'}).OfficeI18n.lang(),'ja');
 const zh=pub('i18n.js').replace("ENGLISH_SYSTEM='en'","ENGLISH_SYSTEM='zh'");assert.notEqual(zh,pub('i18n.js'));const I=load({pref:'auto',source:zh}).OfficeI18n;assert.equal(I.lang(),'zh');I.hint('en');assert.equal(I.lang(),'zh');
 assert.equal(load({pref:'en',source:zh}).OfficeI18n.lang(),'en');
 const lib=fs.readFileSync(new URL('../lib/settings.mjs',import.meta.url),'utf8');assert.match(lib,/ENGLISH_SYSTEM='en'/);assert.equal(localeLanguage('en-US'),'en');assert.equal(languageOf({ui:{language:'zh'}},'en-US'),'zh');
 const build=fs.readFileSync(new URL('../scripts/package/build-release.mjs',import.meta.url),'utf8');assert.match(build,/if\(lang==='zh'\)for\(const file of \[settings,path\.join\(dst,'public','i18n\.js'\)\]\)patch/);
});
test('英文界面做出来的文件夹和文件名是英文',()=>{
 assert.equal(outputDirectory({ui:{language:'en'}},{home:'/h'}),path.join('/h','Documents','Office Toolbox'));
 assert.equal(backupName('a.docx',{language:'en',auto:true,at:new Date(2026,11,30,9,5,7)}),'a-backup-20261230-090507-auto.docx');
 const before=resultLanguage();try{useResultLanguage('en');assert.equal(named('合并','結合','merged'),'merged');}finally{useResultLanguage(before);}
});
test('英文说明书里提到的按钮，和英文界面上写的是同一个名字',()=>{
 const words=new Set(Object.values(E.words)),guide=fs.readFileSync(new URL('../docs/manual/guide-en.md',import.meta.url),'utf8');
 for(const name of ['Find a tool','PDF Tools','Merge PDFs','My workflows','Manage workflows','Open toolbox','Add files','Add folder','Rotate 90°','Delete selected pages','Reverse order','New workflow','Check again'].filter(n=>guide.includes(n)))assert.ok(words.has(name),name);
});
test('Office 顶部那一栏和侧栏同一种语言：英文版一律英文，中文、日文版不冒出英文',()=>{
 const x=fs.readFileSync(new URL('../public/office/manifest-template.xml',import.meta.url),'utf8'),o={id:'i',version:'1'},en=officeManifest(x,{...o,language:'en'}),zh=officeManifest(x,o);
 assert.doesNotMatch(en.replace(/<!--[\s\S]*?-->/g,''),CJK);assert.match(en,/<DefaultLocale>en-US</);assert.match(en,/id="Tab\.Label" DefaultValue="Office Toolbox"/);
 assert.doesNotMatch(zh,/Locale="en-/);assert.match(zh,/id="Tab\.Label" DefaultValue="办公工具箱"><bt:Override Locale="ja-JP"/);
 const ps=fs.readFileSync(new URL('../scripts/package/Initialize.ps1',import.meta.url),'utf8');assert.ok(ps.includes(`'DefaultValue="[^"]*"(/?>)((?:<(?:bt:)?Override [^>]*/>)+)'`));assert.ok(ps.includes('Override Locale="en-[A-Z]+"'));
});
test('用英文搜功能找得到：单数复数、说法不同也行；中文、日文的搜法不变',()=>{
 const w=load();vm.runInContext(pub('findability.js'),w);const F=w.Findability,items=[['removeDuplicates','删除重复行'],['deleteBlankPages','删除空白页'],['jumpPdfTools','PDF 工具'],['backupFile','备份当前文件'],['trimCells','清理空格'],['exportPdf','导出 PDF']].map(([run,label])=>({run,label}));
 for(const [q,id] of [['duplicates','removeDuplicates'],['Remove duplicate','removeDuplicates'],['blank pages','deleteBlankPages'],['how do I merge PDFs','jumpPdfTools'],['backup','backupFile'],['convert to pdf','exportPdf'],['删重复','removeDuplicates'],['白紙を削除','deleteBlankPages']])assert.equal((F.search(items,q,1)[0]||{}).run,id,q);
 assert.deepEqual([...F.search(items,'zzz',3)],[]);
});
