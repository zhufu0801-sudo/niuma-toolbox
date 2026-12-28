// 日文界面里，备份文件夹和备份文件名也要是日文；中文界面不变；换语言以前留下的备份还找得到。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import os from 'node:os';import path from 'node:path';
import {createSettingsStore,backupName,BACKUP_FOLDER} from '../lib/settings.mjs';import {createDocTools} from '../lib/doc-tools.mjs';
const at=new Date(2026,11,28,9,5,7);
test('backup file names follow the language of the interface',()=>{
 assert.equal(backupName('/x/合同.docx',{at}),'合同-备份-20261228-090507.docx');assert.equal(backupName('/x/合同.docx',{at,auto:true}),'合同-备份-20261228-090507-自动.docx');
 assert.equal(backupName('/x/見積書.xlsx',{at,japanese:true}),'見積書-バックアップ-20261228-090507.xlsx');assert.equal(backupName('/x/見積書.xlsx',{at,japanese:true,auto:true}),'見積書-バックアップ-20261228-090507-自動.xlsx');
});
test('the Japanese interface gets a Japanese backup folder, unless backups already sit in the old one or the person chose a folder',async()=>{
 const home=await fs.mkdtemp(path.join(os.tmpdir(),'tb-')),zh=path.join(home,BACKUP_FOLDER.zh),ja=path.join(home,BACKUP_FOLDER.ja),open=locale=>createSettingsStore(null,{backupDir:zh,backupDirJa:ja,locale}),dir=async s=>(await s.get()).settings.backups.directory;
 try{
  assert.equal(await dir(open('zh-CN')),zh);assert.equal(await dir(open('ja-JP')),ja);
  const s=open('zh-CN');assert.equal((await s.update({ui:{language:'ja'}})).settings.backups.directory,ja);assert.equal((await s.update({ui:{language:'zh'}})).settings.backups.directory,zh);
  await fs.mkdir(zh);assert.equal(await dir(open('ja-JP')),zh);await fs.mkdir(ja);assert.equal(await dir(open('ja-JP')),ja);
  const own=open('ja-JP'),picked=path.join(home,'控え');await own.update({backups:{directory:picked}});assert.equal(await dir(own),picked);
 }finally{await fs.rm(home,{recursive:true,force:true});}
});
test('the version list and the clean-up know both kinds of names',async()=>{
 const d=await fs.mkdtemp(path.join(os.tmpdir(),'tb-')),b=path.join(d,'b'),file=path.join(d,'見積書.xlsx'),tools=createDocTools();await fs.mkdir(b);await fs.writeFile(file,'x');
 try{
  for(const n of ['見積書-备份-20261101-080000.xlsx','見積書-バックアップ-20261103-080000.xlsx','見積書-备份-20261102-080000-自动.xlsx','見積書-バックアップ-20261104-080000-自動.xlsx','見積書2-バックアップ-20261105-080000.xlsx'])await fs.writeFile(path.join(b,n),'x');
  const list=(await tools.history({path:file},b)).items;assert.deepEqual(list.map(x=>x.time.slice(8,10)+(x.auto?'a':'')),['04a','03','02a','01']);
  assert.equal(await tools.pruneAuto(file,b,1),1);assert.ok(!(await fs.readdir(b)).includes('見積書-备份-20261102-080000-自动.xlsx'));assert.equal((await fs.readdir(b)).length,4);
 }finally{await fs.rm(d,{recursive:true,force:true});}
});
