// Mac：确认本机服务在运行，再打开网页（桌面的启动文件、访达右键菜单都走这里）。
//   node lib/mac-open.mjs --root <app> --page settings
//   node lib/mac-open.mjs --root <app> --lang ja --action merge --files a.pdf b.pdf   （--lang 只管出错时的话用哪种语言）
// 先请 launchd 启动；关掉了“登录时自动启动”、launchd 里没有这一项时，直接把服务跑起来，和 Windows 的 Launch.ps1 一样。
import path from 'node:path';
import fs from 'node:fs';
import {spawn,execFile} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {pdfUrl} from './pdf-launch.mjs';

export const BASE='http://127.0.0.1:39127';
import {LABEL} from './mac-install.mjs';
const PAGES={settings:'/settings.html',pdf:'/pdf.html',start:'/start.html'};
const run=(cmd,args)=>new Promise((resolve,reject)=>execFile(cmd,args,{timeout:20000},(e,out)=>e?reject(e):resolve(out)));
const wait=ms=>new Promise(r=>setTimeout(r,ms));
export async function ensureService(root,{execute=run,launch=spawn,fetchImpl=fetch,sleep=wait,tries=60,uid=process.getuid?process.getuid():0,japanese=false,language=japanese?'ja':'zh'}={}){
  const healthy=async()=>{try{return (await fetchImpl(BASE+'/api/health',{signal:AbortSignal.timeout(2000)})).ok;}catch{return false;}};
  if(await healthy())return 'running';
  let how='launchd';
  try{await execute('launchctl',['kickstart','gui/'+uid+'/'+LABEL]);}
  catch{
    how='direct';fs.mkdirSync(path.join(root,'generated'),{recursive:true});
    const log=fs.openSync(path.join(root,'generated','server.log'),'a');
    const p=launch(process.execPath,[path.join(root,'server.mjs')],{cwd:root,detached:true,stdio:['ignore',log,log]});p.on?.('error',()=>{});p.unref?.();fs.closeSync(log);
  }
  for(let i=0;i<tries;i++){await sleep(1000);if(await healthy())return how;}
  throw Error({zh:'服务没有启动。请重新运行安装程序。',ja:'サービスが起動しません。インストーラーをもう一度実行してください。',en:'The service did not start. Please run the installer again.'}[language]);
}
// 访达把选中的文件一次全部传过来；只留这个功能能处理的种类。
export function finderUrl(files,action,language='zh'){
  const ok=action==='images-to-pdf'?/\.(png|jpe?g)$/i:/\.pdf$/i,list=files.filter(f=>path.isAbsolute(f)&&ok.test(f));
  if(!list.length)throw Error(language==='en'?'Please select PDFs or pictures.':language==='ja'||language===true?'PDF か画像を選んでください。':'请选择 PDF 或图片。');
  return pdfUrl(list,action);
}
if(process.argv[1]&&path.resolve(process.argv[1])===fileURLToPath(import.meta.url)){
  const argv=process.argv.slice(2),arg=k=>{const i=argv.indexOf('--'+k);return i>=0?argv[i+1]:'';},at=argv.indexOf('--files');
  const language=['ja','en'].includes(arg('lang'))?arg('lang'):'zh',root=path.resolve(arg('root')||path.join(path.dirname(fileURLToPath(import.meta.url)),'..'));
  (async()=>{
    const url=at>=0?finderUrl(argv.slice(at+1),arg('action')||'merge',language):BASE+(PAGES[arg('page')]||PAGES.settings);
    await ensureService(root,{language});
    if(process.env.TOOLBOX_PRINT_URL)console.log(url);else await run('open',[url]);
  })().catch(e=>{console.error(e.message);process.exitCode=1;});
}
