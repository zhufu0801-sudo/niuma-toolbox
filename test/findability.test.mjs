import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs';import vm from 'node:vm';
import {toolsCode} from './helpers/tools-code.mjs';
const read=p=>fs.readFileSync(new URL('../public/'+p,import.meta.url),'utf8');
function context(){const c={location:{pathname:'/',search:''},URLSearchParams,console};c.window=c;vm.runInNewContext(toolsCode(),c);for(const p of ['i18n-ja.js','i18n-ja-extra.js','quick-catalog.js','tool-locations.js','findability.js'])vm.runInNewContext(read(p),c);return c;}
test('findability: no nested menus, duplicate ids, or missing existing ribbon actions',()=>{
 const xml=read('ribbon.xml');let depth=0;for(const m of xml.matchAll(/<\/?menu\b[^>]*>/g)){if(m[0].startsWith('</'))depth--;else{depth++;assert.equal(depth,1);}}assert.equal(depth,0);
 const ids=[...xml.matchAll(/\bid="([^"]+)"/g)].map(m=>m[1]);assert.equal(new Set(ids).size,ids.length);
 const c=context();for(const host of ['wps','et','wpp']){const catalog=c.QuickCatalog.list(host);for(const tool of c.OfficeTools.list(host)){assert.ok(ids.includes(tool.id)||catalog.some(x=>(x.run||x.id)===tool.id),host+' '+tool.id);const keys=c.Findability.keywords(tool);for(const lang of ['zh','ja'])assert.ok(keys[lang].length>=3&&keys[lang].every(Boolean),tool.id+' '+lang);}}
});
const cases=[
 ['合并PDF','jumpPdfTools'],['拼起来','jumpPdfTools'],['合成一个','jumpPdfTools'],['pdf太大','jumpPdfTools'],['加水印','jumpPdfTools'],['骑缝','jumpPdfTools'],['倒过来了','jumpPdfTools'],['ページ番号を付けたい','jumpPdfTools'],['PDF結合','jumpPdfTools'],['割印','jumpPdfTools'],
 ['两个表对一下','compareRanges'],['删掉空白的页','deleteBlankPages'],['数字不能加','textToNumber'],['重复的删掉','removeDuplicates'],['空格太多','trimCells'],['文字显示不全','fitColumns'],['格式乱','bodyFormat'],['图片里的字','ocrImage'],['pdf改字','pdfToWord'],['存成pdf','exportPdf'],['多个表合起来','mergeSheets'],['工资拆给每个人','payrollSlips'],['表格哪里有错','sheetCheck'],['不会写公式','formulaAssistant'],['删空行','removeBlankParas'],['生成目录','toc'],['金额大写','rmbUpper'],['PPT字体不一样','unifyDeckFont'],['怕改坏','backupFile'],['空白ページを消す','deleteBlankPages']
];
test('findability: 30 everyday Chinese and Japanese queries rank their target in the first three',()=>{const c=context();const all=new Map();for(const h of ['wps','et','wpp'])for(const x of c.QuickCatalog.list(h))all.set(x.id,x);all.set('jumpPdfTools',{id:'jumpPdfTools',label:'PDF 工具'});for(const [q,id]of cases){const found=c.Findability.search([...all.values()],q,3);assert.ok(found.some(x=>(x.run||x.id)===id),q+' -> '+found.map(x=>x.id));}});
