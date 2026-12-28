// 保存出来的文件名、文件夹名、汇总表的表头：中文界面用中文，日文界面用日文，不混（2026-12-28）
import test from 'node:test';import assert from 'node:assert/strict';
import fs from 'node:fs';import os from 'node:os';import path from 'node:path';import vm from 'node:vm';import PDFDocument from 'pdfkit';
import {useResultLanguage} from '../lib/result-names.mjs';import {runPdfAction} from '../lib/pdf-actions.mjs';import {makeCodes} from '../lib/codes.mjs';import {applyRename,undoRename} from '../lib/rename-files.mjs';
const dir=fs.mkdtempSync(path.join(os.tmpdir(),'names-')),out=path.join(dir,'out');
// 简体字：日文界面的名字里一个都不能有。
const chineseOnly=s=>(s.match(/[页张个图压缩删码维条书签盖骑缝运记录诊断无纸拆并]/g)||[]).join('');
const makePdf=(name,n)=>new Promise(r=>{const d=new PDFDocument({autoFirstPage:false}),c=[];d.on('data',x=>c.push(x));d.on('end',()=>{const p=path.join(dir,name);fs.writeFileSync(p,Buffer.concat(c));r(p);});for(let i=0;i<n;i++)d.addPage().text('page '+(i+1));d.end();});
test('日文界面：PDF 工具、二维码、重命名记录都用日文名',async t=>{
  useResultLanguage(true);t.after(()=>useResultLanguage(false));
  const a=await makePdf('report.pdf',4),b=await makePdf('memo.pdf',1),run=(action,o={})=>runPdfAction({action,path:a,outputDir:out,...o}),names=[];
  const add=r=>{for(const p of [r.path,r.folder!==out&&r.folder,...[].concat(r.files)].filter(x=>typeof x==='string'))names.push(path.basename(p));return r;};
  add(await run('merge',{paths:[a,b]}));add(await run('pick',{pages:'1-2,4'}));add(await run('pick',{pages:'2',mode:'remove'}));add(await run('split',{every:2}));add(await run('clearInfo'));
  const text=add(await run('extractText'));add(await run('organize',{operations:[{op:'rotate',pages:'1',deg:90}]}));
  assert.deepEqual(names.slice(0,6),['report-結合（2 ファイル）.pdf','report-1-2,4ページ.pdf','report-2ページ削除.pdf','report-分割','01-1-2ページ.pdf','02-3-4ページ.pdf']);
  for(const n of ['report-情報削除.pdf','report-テキスト.txt','report-ページ整理.pdf'])assert.ok(names.includes(n),n+' ← '+names.join(' | '));
  assert.match(fs.readFileSync(text.path,'utf8'),/^―― 1 ページ ――\npage 1/);
  assert.match(path.basename((await makeCodes({items:['A-1'],kind:'qr',outputDir:out})).folder),/^QRコード-\d{8}-\d{6}$/);assert.match(path.basename((await makeCodes({items:['A-1'],kind:'barcode',outputDir:out})).folder),/^バーコード-\d{8}-\d{6}$/);
  assert.deepEqual(names.map(chineseOnly).filter(Boolean),[]);
});
test('日文界面的服务：存进オフィスツールボックス，文件夹名也是日文；改成中文界面后跟着变',async t=>{
  t.after(()=>useResultLanguage(false));const {createCoachServer}=await import('../server.mjs'),d=fs.mkdtempSync(path.join(os.tmpdir(),'names-s-')),file=path.join(d,'s.json');t.after(()=>fs.rmSync(d,{recursive:true,force:true}));
  const server=createCoachServer({aiFile:path.join(d,'ai.json'),cardsFile:path.join(d,'c.json'),settingsFile:file,backupDir:path.join(d,'备份'),outputHome:d,privacyPluginDir:path.join(d,'plugins'),docToolsOptions:{platform:'linux',exec:async()=>({stdout:''})}});
  await new Promise(r=>server.listen(0,'127.0.0.1',r));t.after(()=>new Promise(r=>server.close(r)));const base='http://127.0.0.1:'+server.address().port,{token}=await (await fetch(base+'/api/session')).json();
  const post=async(url,body)=>(await fetch(base+url,{method:'POST',headers:{'Content-Type':'application/json','x-coach-token':token},body:JSON.stringify(body)})).json();
  for(const [lang,folder,name] of [['ja','オフィスツールボックス',/^QRコード-/],['zh','办公工具箱文件',/^二维码-/]]){
    const saved=await post('/api/settings',{patch:{ui:{language:lang}}});assert.equal(saved.settings?.ui?.language,lang,JSON.stringify(saved).slice(0,200));
    const r=await post('/api/tools/codes',{items:['A-1'],kind:'qr'});assert.equal(path.basename(path.dirname(r.folder)),folder);assert.match(path.basename(r.folder),name);}
});
test('重命名记录：换过界面语言，以前那一份也能改回',async t=>{
  t.after(()=>useResultLanguage(false));const logDir=path.join(dir,'log'),f=path.join(dir,'a.txt');fs.writeFileSync(f,'x');
  useResultLanguage(true);const r=await applyRename({paths:[f],rule:{mode:'prefix',text:'新_',prefix:'新_'},logDir});assert.equal(r.done.length,1);assert.match(path.basename(r.log),/^名前変更の記録-/);
  useResultLanguage(false);const back=await undoRename({logDir});assert.equal(back.back.length,1);assert.ok(fs.existsSync(f));assert.ok(fs.readdirSync(logDir)[0].endsWith('-已改回.json'));
});
test('汇总表的表头跟界面语言走',()=>{
  const load=lang=>{const w={OfficeI18n:{lang:()=>lang}};w.window=w;vm.runInNewContext(fs.readFileSync(new URL('../public/quick-engine.js',import.meta.url),'utf8'),w);return w.QuickEngine;};
  assert.equal(load('ja').heads('部署',true).join('|'),'部署|件数|合計');assert.equal(load('ja').heads('',false).join('|'),'分類|件数');assert.equal(load('zh').heads('部门',true).join('|'),'部门|次数|合计');
});
