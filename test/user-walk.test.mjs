// 照真用户的样子用网页部分时查出来的毛病（2026-12-28）：粘贴带引号的地址、流程第一下点空、文件夹时间差 9 小时、英文的系统错误。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import path from 'node:path';import os from 'node:os';import vm from 'node:vm';import {fileURLToPath} from 'node:url';
import {plainFsMessage} from '../lib/fs-message.mjs';import {useResultLanguage,localStamp} from '../lib/result-names.mjs';import {createWorkflowJobs,BUILTINS} from '../lib/workflows.mjs';import {fontCandidates} from '../lib/fonts.mjs';import {pdfMessageJa} from '../lib/pdf-messages-ja.mjs';
const read=f=>fs.readFile(fileURLToPath(new URL('../'+f,import.meta.url)),'utf8');
test('粘贴 Windows“复制文件地址”得到的带引号地址时去掉引号，普通文字不动',async()=>{
 const window={fetch(){},Headers,URL,location:{href:'http://127.0.0.1/',origin:'http://127.0.0.1'}};vm.runInNewContext(await read('public/service-client.js'),{window,URL,Headers,Object,Error});const clean=window.ServiceClient.cleanPaths;
 assert.equal(clean('"C:\\资料\\报价 单.pdf"'),'C:\\资料\\报价 单.pdf');assert.equal(clean('"\\\\server\\共有\\a.pdf"\r\n"D:\\b.pdf"'),'\\\\server\\共有\\a.pdf\nD:\\b.pdf');assert.equal(clean('他说“好”'),null);assert.equal(clean('"机密"'),null);
});
test('系统的英文读写错误换成一句看得懂的话，跟着界面语言',t=>{t.after(()=>useResultLanguage(false));
 const raw="ENOENT: no such file or directory, stat 'C:\\资料\\报价.pdf'";assert.match(plainFsMessage(raw),/^找不到文件：报价\.pdf/);assert.equal(plainFsMessage('请选择文件'),'请选择文件');
 useResultLanguage(true);assert.match(plainFsMessage(raw),/^ファイルが見つかりません：报价\.pdf/);assert.match(plainFsMessage("EBUSY: resource busy or locked, open 'D:\\a.xlsx'"),/使用中/);
});
test('流程：文件夹名用当地时间；找不到的文件写进记录，其余照做；运行记录写看得懂的话',async t=>{
 assert.equal(localStamp(new Date(2026,11,28,9,5)),'202612280905');
 const d=await fs.mkdtemp(path.join(os.tmpdir(),'walk-'));t.after(()=>fs.rm(d,{recursive:true,force:true}));const a=path.join(d,'a.pdf');await fs.writeFile(a,'%PDF-1.4');
 const jobs=createWorkflowJobs({record:async()=>{}}),w={...BUILTINS.find(x=>x.id==='builtin_scan')},job=await jobs.prepare(w,[a,path.join(d,'没有.pdf')],d);
 assert.match(path.basename(job.folder),new RegExp('-'+localStamp().slice(0,10)));assert.match(job.files.find(f=>f.error).error,/找不到文件：没有\.pdf/);
 const done=await jobs.finish(job.id,[],[{step:'pdf.merge',status:'success'}],false,['合并 PDF\t成功']);assert.equal(await fs.readFile(path.join(done.folder,'运行记录.txt'),'utf8'),'合并 PDF\t成功');
});
test('流程页：改完名字不重画步骤库（会让紧接着的一下点空）；PDF 流程一律按批量',async()=>{
 const s=await read('public/workflow-editor.js');const nameChange=s.match(/for\(const id of \['workflowName','workflowMode'\]\)\$\(id\)\.onchange=(.*?);\};/)[1];assert.doesNotMatch(nameChange,/library\(\)/);assert.match(s,/workflow\.host==='pdf'\?'batch'/);
});
test('PDF 字体：日文界面先用日文字体，中文界面先用中文字体',()=>{
 assert.match(fontCandidates({WINDIR:'C:\\Windows'},'win32',true)[0].file,/YuGothM\.ttc$/);assert.match(fontCandidates({WINDIR:'C:\\Windows'},'win32',false)[0].file,/msyh\.ttc$/);assert.equal(fontCandidates({},'darwin',true)[0].family,'HiraginoSans-W3');
 assert.ok(fontCandidates({},'darwin',true).some(c=>c.family==='PingFangSC-Regular'));
});
test('PDF 功能里会给用户看的中文提示都有对应的日文，不掉进笼统的那一句',async()=>{
 const generic=pdfMessageJa('@@'),missing=[];for(const f of (await fs.readdir(fileURLToPath(new URL('../lib',import.meta.url)))).filter(f=>/^pdf-(tools|pages|content|overlay|common)\.mjs$/.test(f))){
  const src=await read('lib/'+f);for(const m of src.matchAll(/throw Error\(('(?:[^'\\]|\\.)*'(?:\+[^;]*?'(?:[^'\\]|\\.)*')*)/g)){const text=m[1].replace(/'\+([^']*)\+'/g,(a,x)=>/name|part|f\b/.test(x)?'甲':'9').replace(/^'|'$/g,'');if(!/[\u4e00-\u9fff]/.test(text)||/不认识的页面操作|需要是列表|预览页码|叠加类功能|插入文件数量|地址|每张纸|页数应为|高清、标准/.test(text))continue;if(pdfMessageJa(text)===generic)missing.push(f+'：'+text);}}
 assert.deepEqual(missing,[]);
});
