// Explorer starts one process per selected file. Collect a quiet one-second
// batch under an exclusive lock; the final queued files are always rechecked.
import fs from 'node:fs/promises';
import path from 'node:path';
import {randomUUID} from 'node:crypto';
import {spawn} from 'node:child_process';
import {fileURLToPath} from 'node:url';
export function pdfUrl(files,action='merge') {
 if(!['merge','pageNumbers','images-to-pdf'].includes(action))throw Error('Invalid PDF action');
 const sorted=[...new Set(files)].sort((a,b)=>path.basename(a).localeCompare(path.basename(b),undefined,{numeric:true}));
 return 'http://127.0.0.1:39127/pdf.html?'+new URLSearchParams({action,files:JSON.stringify(sorted)});
}
export async function queuePdf({root,file,action='merge',open,quietMs=1000}) {
 if(file&&(!path.isAbsolute(file)||!/^\.(pdf|png|jpe?g)$/i.test(path.extname(file))))throw Error('请选择 PDF 或图片。');
 const dir=path.join(root,'generated','pdf-queue');await fs.mkdir(dir,{recursive:true});
 await fs.writeFile(path.join(dir,randomUUID()+'.json'),JSON.stringify({file,action}),{flag:'wx'});
 const lock=path.join(dir,'owner');let owner;
 try{owner=await fs.open(lock,'wx');await owner.writeFile(String(process.pid));}catch(e){if(e.code!=='EEXIST')throw e;const pid=Number(await fs.readFile(lock,'utf8').catch(()=>''));if(pid){try{process.kill(pid,0);return;}catch{}}else if(Date.now()-(await fs.stat(lock)).mtimeMs<5000)return;await fs.rm(lock,{force:true});return queuePdf({root,file:'',action,open,quietMs});}
 try{let previous='',names=[];for(let i=0;i<20;i++){names=(await fs.readdir(dir)).filter(n=>n.endsWith('.json')).sort();const signature=names.join();if(signature===previous)break;previous=signature;await new Promise(r=>setTimeout(r,quietMs));}
  const items=[];for(const name of names){const p=path.join(dir,name);items.push(JSON.parse(await fs.readFile(p,'utf8')));await fs.rm(p);}
  if(items.length)await open(pdfUrl(items.map(x=>x.file).filter(Boolean),items[0].action));
 }finally{await owner.close();await fs.rm(lock,{force:true});}
 if((await fs.readdir(dir)).some(n=>n.endsWith('.json')))return queuePdf({root,file:'',action,open,quietMs});
}
if(process.argv[1]&&path.resolve(process.argv[1])===fileURLToPath(import.meta.url)){
 const arg=k=>process.argv[process.argv.indexOf('--'+k)+1],root=path.resolve(arg('root'));
 queuePdf({root,file:arg('file'),action:arg('action'),open:url=>new Promise((resolve,reject)=>{const p=spawn('powershell.exe',['-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File',path.join(root,'Launch.ps1'),'-Page','pdf','-PdfQuery',new URL(url).search],{windowsHide:true,stdio:'ignore'});p.once('error',reject);p.once('exit',c=>c?reject(Error('PDF 工具未能启动')):resolve());})}).catch(e=>{console.error(e.message);process.exitCode=1;});
}
