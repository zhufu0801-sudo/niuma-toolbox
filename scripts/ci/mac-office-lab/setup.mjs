// 准备：用正式的安装代码写证书和清单（信任证书那一步由 lab.sh 用 sudo 做），再做一份普通文件和一份带工具箱引用的辅助文件。
import fs from 'node:fs/promises'; import path from 'node:path'; import os from 'node:os'; import {execFileSync} from 'node:child_process';
import {registerOffice} from '../../../lib/mac-install.mjs';
const root=path.resolve(import.meta.dirname,'../../..');
const run=(c,a)=>c==='security'?Promise.resolve(''):Promise.resolve(execFileSync(c,a,{encoding:'utf8'}));
console.log(await registerOffice(root,os.homedir(),run));
const id=(await fs.readFile(path.join(root,'generated','office-id.txt'),'utf8')).trim(),version=JSON.parse(await fs.readFile(path.join(root,'package.json'),'utf8')).version+'.0';
const src=path.join(root,'scripts/package/office-starter');
for(const ext of ['docx','xlsx','pptx']){
  const dir=await fs.mkdtemp(path.join(os.tmpdir(),'start-'));execFileSync('unzip',['-q',path.join(src,'start.'+ext),'-d',dir]);
  const files=execFileSync('find',[dir,'-name','webextension1.xml'],{encoding:'utf8'}).trim().split('\n');
  for(const f of files)await fs.writeFile(f,(await fs.readFile(f,'utf8')).replaceAll('{{ID}}',id).replaceAll('{{VERSION}}',version));
  console.log(ext,(await fs.readFile(files[0],'utf8')).slice(0,900));
  await fs.rm(`/tmp/lab-start.${ext}`,{force:true});execFileSync('zip',['-q','-r',`/tmp/lab-start.${ext}`,'.'],{cwd:dir});
  // 普通文件：同一份，去掉工具箱引用
  if(ext==='docx'){const {Document,Packer,Paragraph}=await import('docx').catch(()=>({}));if(Document)await fs.writeFile('/tmp/lab-test.docx',await Packer.toBuffer(new Document({sections:[{children:[new Paragraph('Quarterly notes'),new Paragraph('Line two')]}]})));}
}
