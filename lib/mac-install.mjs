// 办公工具箱 · Mac 版安装 / 卸载（由“安装.command”“卸载.command”调用）。
// 做的事：登记到 Mac 版 WPS（publish.xml）、给 Microsoft Office for Mac 侧载插件清单（需要本机 https 证书）、设置登录后自动启动本机服务。
// 原则：已有的 publish.xml 先备份再改，只增删办公工具箱自己的三条；证书只给本机 localhost 用；不改系统设置。
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { execFile } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import { installFinderActions, removeFinderActions } from './mac-finder.mjs';
import { trustArgs } from './startup.mjs';
import { MAC_WPS_BUNDLES, MAC_WPS_APPS, macWpsContainer, macRegistrationFile, macRegistrationFiles, macOfficeSideloadDirs } from './windows.mjs';

export const LABEL='com.officetoolbox.server';
const ENTRIES=[['WpsCoachWriter','wps'],['WpsCoachSheets','et'],['WpsCoachSlides','wpp']];
// 用哪种语言：安装脚本传来的 TOOLBOX_LANG（日文版安装包传 ja，英文版传 en）；没传时看系统语言是不是日文。
const asLanguage=v=>v===true?'ja':['ja','en'].includes(v)?v:'zh';
const language=process.env.TOOLBOX_LANG?asLanguage(process.env.TOOLBOX_LANG):/^ja/i.test(process.env.LANG||process.env.LC_ALL||'')?'ja':'zh';
const PDF_APPS={zh:'PDF 工具',ja:'PDF ツール',en:'PDF Tools'};
const say=(zh,jp,en)=>console.log({zh,ja:jp,en}[language]);
const run=(cmd,args,opts={})=>new Promise((resolve,reject)=>execFile(cmd,args,{encoding:'utf8',timeout:opts.timeout||120000},(e,out,err)=>e?reject(Object.assign(e,{stderr:err})):resolve(out)));
const exists=p=>fs.stat(p).then(()=>true,()=>false);
const ours=new RegExp('[ \\t]*<jspluginonline\\b[^>]*\\bname="('+ENTRIES.map(e=>e[0]).join('|')+')"[^>]*?(\\/>|>[\\s\\S]*?<\\/jspluginonline>)[ \\t]*(\\r?\\n)?','g');
// 在已有的 publish.xml 里换上办公工具箱的三条（别的加载项原样保留）。
export function mergePublishXml(xml,base='http://127.0.0.1:39127'){
  let s=String(xml||'').replace(/^﻿/,'');
  if(!s.trim())s='<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n</jsplugins>\n';
  if(!/<jsplugins\b/.test(s))throw Error('WPS 的 publish.xml 格式和预期不同，原文件没有改动。');
  s=s.replace(/<jsplugins\s*\/>/,'<jsplugins>\n</jsplugins>').replace(ours,'');
  const items=ENTRIES.map(([name,type])=>`  <jspluginonline name="${name}" type="${type}" install="${base}" url="${base}/addon/${type}/" enable="enable_dev"/>\n`).join('');
  return s.replace(/<\/jsplugins>/,items+'</jsplugins>');
}
export function removePublishEntries(xml){return String(xml||'').replace(ours,'');}
// 顶部那一栏的语言由 Office 按自己的显示语言选。装的是英文：一律英文；装的是中文、日文：英文 Office 里也照旧用中文，不和侧栏两种语言。
// Initialize.ps1（Windows）里有同样的一步，改了要两边一起改。
export function manifestLanguage(template,language){
  const override=/<((?:bt:)?Override) Locale="([^"]+)" Value="([^"]*)"\/>/g;
  if(language!=='en')return template.replace(override,(m,tag,locale)=>locale.startsWith('en-')?'':m);
  return template.replace(/DefaultValue="[^"]*"(\/?>)((?:<(?:bt:)?Override [^>]*\/>)+)/g,(m,end,list)=>{const en=list.match(/Locale="en-US" Value="([^"]*)"/);return en?'DefaultValue="'+en[1]+'"'+end:m;}).replace('<DefaultLocale>zh-CN<','<DefaultLocale>en-US<');
}
export function officeManifest(template,{id,version,base='https://localhost:39128',language='zh'}){return manifestLanguage(template,language).replaceAll('{{ID}}',id).replaceAll('{{BASE}}',base).replaceAll('{{VERSION}}',version).replaceAll('{{REQUIREMENTS}}','').replace(/\{\{RUNTIMES\}\}/g,'').replaceAll('{{EXTENDED}}','');}
const esc=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
export function launchAgent({node,appDir}){
  const log=path.posix.join(appDir,'generated','server.log');
  return `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
  <key>Label</key><string>${LABEL}</string>
  <key>ProgramArguments</key><array><string>${esc(node)}</string><string>${esc(path.posix.join(appDir,'server.mjs'))}</string></array>
  <key>WorkingDirectory</key><string>${esc(appDir)}</string>
  <key>RunAtLoad</key><true/>
  <key>KeepAlive</key><dict><key>SuccessfulExit</key><false/></dict>
  <key>ThrottleInterval</key><integer>10</integer>
  <key>StandardOutPath</key><string>${esc(log)}</string>
  <key>StandardErrorPath</key><string>${esc(log)}</string>
</dict></plist>
`;
}
export const CERT_CONFIG=`[req]
distinguished_name=dn
x509_extensions=v3
prompt=no
[dn]
CN=OfficeToolbox localhost
[v3]
subjectAltName=DNS:localhost,IP:127.0.0.1
basicConstraints=critical,CA:false
keyUsage=critical,digitalSignature,keyEncipherment
extendedKeyUsage=serverAuth
`;

async function writeAtomic(file,text){await fs.mkdir(path.dirname(file),{recursive:true});const tmp=file+'.'+randomUUID()+'.tmp';await fs.writeFile(tmp,text,'utf8');await fs.rename(tmp,file);}
export async function detect(home=os.homedir()){
  let wps=null;for(const app of MAC_WPS_APPS(home))if(await exists(app)){wps=app;break;}
  const office=[];for(const [id,name] of [['word','Microsoft Word'],['excel','Microsoft Excel'],['powerpoint','Microsoft PowerPoint']])if(await exists('/Applications/'+name+'.app'))office.push(id);
  return {wps,office};
}
// WPS 只读自己容器里的登记，容器要等 WPS 第一次打开才有。装了 WPS 却还没打开过时，替用户打开一次，等容器出来再登记。
export async function registerWps(home=os.homedir(),{app,exec=run,waitMs=45000,stepMs=1000}={}){
  if(app===undefined)app=(await detect(home)).wps;
  let own='';if(app){try{own=String(await exec('plutil',['-extract','CFBundleIdentifier','raw','-o','-',path.join(app,'Contents','Info.plist')])).trim();}catch{}}
  const wanted=MAC_WPS_BUNDLES.includes(own)?macWpsContainer(home,own):'';
  if(wanted&&!(await exists(wanted))){
    say('WPS 还没有打开过：现在打开一次，好让它建立自己的文件夹。','WPS をまだ起動していないため、一度起動して専用フォルダーを作ります。','WPS has not been opened yet. Opening it once so that it creates its own folder.');
    await exec('open',['-g',app]).catch(()=>{});
    for(const end=Date.now()+waitMs;Date.now()<end&&!(await exists(path.join(wanted,'Data')));)await new Promise(r=>setTimeout(r,stepMs));
  }
  const targets=[],refused=[];
  const containers=[];for(const b of MAC_WPS_BUNDLES)if(await exists(macWpsContainer(home,b)))containers.push(macRegistrationFile(path.join(macWpsContainer(home,b),'Data')));
  for(const file of [...containers,macRegistrationFile(home)]){
    try{let old='';try{old=await fs.readFile(file,'utf8');await fs.copyFile(file,file+'.toolbox-backup-'+Date.now());}catch(e){if(e.code!=='ENOENT')throw e;}await writeAtomic(file,mergePublishXml(old));targets.push(file);}
    catch(e){if(!containers.includes(file)||!['EPERM','EACCES'].includes(e.code))throw e;refused.push(file);}
  }
  if(refused.length)say('macOS 没有允许写入 WPS 的文件夹，所以 WPS 里还不会出现办公工具箱。请再双击一次安装文件，弹出“想要访问其他 App 的数据”时点“允许”。','macOS が WPS のフォルダーへの書き込みを許可しなかったため、WPS にはまだ表示されません。インストールファイルをもう一度ダブルクリックし、「ほかのアプリのデータへのアクセス」を求められたら「許可」を押してください。','macOS did not allow writing to the WPS folder, so Office Toolbox will not appear in WPS yet. Double-click the installer again and choose Allow when macOS asks about access to data from other apps.');
  else if(wanted&&!containers.length)say('WPS 还没有建立自己的文件夹。请打开一次 WPS、同意它的条款，然后再双击一次安装文件。','WPS の専用フォルダーがまだありません。WPS を一度起動して規約に同意してから、インストールファイルをもう一度ダブルクリックしてください。','WPS has not created its own folder yet. Open WPS once, accept its terms, then double-click the installer again.');
  else say('已登记到 WPS Office。WPS 第一次载入时会问是否信任 127.0.0.1（就是这台 Mac 自己），请点“确定”。','WPS Office に登録しました。初回の読み込み時に 127.0.0.1（この Mac 自身）を信頼するか聞かれたら「OK」を押してください。','Added to WPS Office. The first time it loads, WPS asks whether to trust 127.0.0.1 (this Mac itself). Choose OK.');
  return targets;
}
export async function registerOffice(appDir,home=os.homedir(),exec=run){
  const gen=path.join(appDir,'generated');await fs.mkdir(gen,{recursive:true});
  const cert=path.join(gen,'office-cert.pem'),key=path.join(gen,'office-key.pem');
  if(!(await exists(cert))||!(await exists(key))){
    const cfg=path.join(gen,'office-cert.cnf');await fs.writeFile(cfg,CERT_CONFIG);
    await exec('openssl',['req','-x509','-newkey','rsa:2048','-nodes','-sha256','-days','1825','-keyout',key,'-out',cert,'-config',cfg]);await fs.rm(cfg,{force:true});await fs.chmod(key,0o600);
    say('正在信任本机证书：macOS 会要求输入这台 Mac 的登录密码（只用于 localhost）。','このパソコン専用の証明書を信頼します。macOS のログインパスワードを求められたら入力してください（localhost 専用）。','Trusting the certificate for this computer. macOS asks for the login password of this Mac (used only for localhost).');
    try{await exec('security',trustArgs(cert,home),{timeout:300000});}
    catch(e){say('没能自动信任证书（可能取消了密码输入）。Office 侧栏打不开时，请双击 '+cert+'，在“钥匙串访问”里把它设为“始终信任”。','証明書を自動で信頼できませんでした。Office のサイドバーが開かないときは '+cert+' をダブルクリックし、「キーチェーンアクセス」で「常に信頼」にしてください。','The certificate could not be trusted automatically (the password prompt may have been canceled). If the Office side pane does not open, double-click '+cert+' and set it to Always Trust in Keychain Access.');}
  }
  const idFile=path.join(gen,'office-id.txt');let id='';try{id=(await fs.readFile(idFile,'utf8')).trim();}catch{}if(!id){id=randomUUID();await fs.writeFile(idFile,id);}
  const version=JSON.parse(await fs.readFile(path.join(appDir,'package.json'),'utf8')).version+'.0';
  const manifest=officeManifest(await fs.readFile(path.join(appDir,'public','office','manifest-template.xml'),'utf8'),{id,version,language});
  await writeAtomic(path.join(gen,'office-manifest.xml'),manifest);
  const written=[];for(const {dir} of macOfficeSideloadDirs(home)){if(!(await exists(path.dirname(path.dirname(dir)))))continue;const f=path.join(dir,'OfficeToolbox-'+id+'.xml');await writeAtomic(f,manifest);written.push(f);}
  if(written.length)say('已放入 Microsoft Office 的加载项文件夹（'+written.length+' 个程序）。请重新打开 Word / Excel / PowerPoint，点“开始 → 加载项 → 办公工具箱”（旧版 Office 在“插入 → 加载项 → 我的加载项”里）。','Microsoft Office のアドインフォルダーに配置しました（'+written.length+' 個のアプリ）。Word / Excel / PowerPoint を開き直し、「ホーム → アドイン → オフィスツールボックス」から開いてください（以前の Office では「挿入 → アドイン → 個人用アドイン」）。','Added to the add-in folder of Microsoft Office ('+written.length+' app(s)). Reopen Word / Excel / PowerPoint and go to Home > Add-ins > Office Toolbox (older versions: Insert > Add-ins > My Add-ins).');
  else say('没有找到 Word / Excel / PowerPoint 的数据文件夹：请先打开一次 Office，再重新运行安装。','Word / Excel / PowerPoint のデータフォルダーが見つかりません。一度 Office を起動してから、もう一度インストールしてください。','The data folders of Word / Excel / PowerPoint were not found. Open Office once, then run the installer again.');
  return written;
}
// Office 装好后打开的说明页：只用一种语言。
export function officeFirstRun(choice){
  const [lang,title,lead,steps,pdf]=asLanguage(choice)==='en'
    ?['en','First use in Microsoft Office','Do this once in each of Word, Excel and PowerPoint.',['Quit Word completely, open it again and open a document.','Go to Home > Add-ins > Office Toolbox. In older versions it is under Insert > Add-ins > My Add-ins.','Click Open toolbox. The side pane appears on the right.'],'To merge PDFs or arrange pages, you can also open PDF Tools in the Applications folder.']
    :asLanguage(choice)==='ja'
    ?['ja','Microsoft Office での初回設定','Word・Excel・PowerPoint のそれぞれで、最初に一度だけ次の操作をしてください。',['Word を完全に終了して開き直し、文書を 1 つ開きます。','「ホーム」→「アドイン」→「オフィスツールボックス」を選びます。以前の Office では「挿入」→「アドイン」→「個人用アドイン」にあります。','「ツールボックスを開く」を押すと、右側にサイドパネルが表示されます。'],'PDF の結合やページ整理は、「アプリケーション」フォルダーの「PDF ツール」からも開けます。']
    :['zh-CN','Microsoft Office 初次使用','Word、Excel、PowerPoint 各自第一次使用时，请这样做一次。',['完全退出 Word 再打开，并打开一份文档。','点“开始”→“加载项”→“办公工具箱”。旧版 Office 在“插入”→“加载项”→“我的加载项”里。','点“打开工具箱”，右侧会出现侧栏。'],'合并 PDF、整理页面，也可以直接打开“应用程序”里的“PDF 工具”。'];
  return `<!doctype html><html lang="${lang}"><meta charset="utf-8"><title>${title}</title><style>body{font:16px/1.8 -apple-system,"Hiragino Sans","PingFang SC",sans-serif;max-width:640px;margin:48px auto;padding:0 24px;color:#1f2937}h1{font-size:24px}li{margin:8px 0}</style><h1>${title}</h1><p>${lead}</p><ol>${steps.map(s=>`<li>${s}</li>`).join('')}</ol><p>${pdf}</p></html>`;
}
export async function installAgent(appDir,node,home=os.homedir()){
  const plist=path.join(home,'Library','LaunchAgents',LABEL+'.plist');await writeAtomic(plist,launchAgent({node,appDir}));
  const uid=String(process.getuid?process.getuid():'');await run('launchctl',['bootout','gui/'+uid,plist]).catch(()=>{});
  try{await run('launchctl',['bootstrap','gui/'+uid,plist]);}catch{await run('launchctl',['load','-w',plist]).catch(()=>{});}
  say('已设置为登录后自动启动本机服务。','ログイン後にローカルサービスが自動で起動するように設定しました。','The local service now starts automatically when you log in.');return plist;
}
export async function installPdfApp(appDir,node,home=os.homedir(),choice=language){
  const lang=asLanguage(choice);
  const shellQuote=s=>"'"+String(s).replace(/'/g,"'\\''")+"'";
  const title=PDF_APPS[lang],bundle=path.join(home,'Applications',title+'.app'),contents=path.join(bundle,'Contents');
  await removePdfApp(appDir,home);
  await fs.mkdir(path.join(contents,'MacOS'),{recursive:true});
  await writeAtomic(path.join(contents,'Info.plist'),`<?xml version="1.0" encoding="UTF-8"?><plist version="1.0"><dict><key>CFBundleIdentifier</key><string>com.officetoolbox.pdf</string><key>CFBundleName</key><string>${title}</string><key>CFBundleDisplayName</key><string>${title}</string><key>CFBundleExecutable</key><string>pdf-toolbox</string><key>CFBundlePackageType</key><string>APPL</string></dict></plist>`);
  const executable=path.join(contents,'MacOS','pdf-toolbox');
  await writeAtomic(executable,`#!/bin/bash
launchctl kickstart "gui/$(id -u)/${LABEL}" >/dev/null 2>&1 || true
if ! curl -fsS --max-time 1 http://127.0.0.1:39127/api/health >/dev/null; then
  cd ${shellQuote(appDir)} || exit 1
  nohup ${shellQuote(node)} ${shellQuote(path.join(appDir,'server.mjs'))} >> ${shellQuote(path.join(appDir,'generated','pdf-launch.log'))} 2>&1 </dev/null &
fi
for attempt in {1..120}; do
  if curl -fsS --max-time 1 http://127.0.0.1:39127/api/health >/dev/null; then open 'http://127.0.0.1:39127/pdf.html'; exit 0; fi
  sleep 1
done
osascript -e 'display alert "${title}" message "${{zh:'服务没有启动，请重新运行安装程序。',ja:'サービスが起動しません。インストーラーをもう一度実行してください。',en:'The service did not start. Please run the installer again.'}[lang]}"'
`);
  await fs.chmod(executable,0o755);await writeAtomic(path.join(contents,'toolbox-owner.txt'),appDir);return bundle;
}
export async function removePdfApp(appDir,home=os.homedir()){
  // 几种语言的名字都看一遍：换过语言重装时，不留下另一个。
  for(const title of Object.values(PDF_APPS)){const bundle=path.join(home,'Applications',title+'.app');
    if(await fs.readFile(path.join(bundle,'Contents','toolbox-owner.txt'),'utf8').catch(()=>'')===appDir)await fs.rm(bundle,{recursive:true,force:true});}
}
export async function uninstall(appDir,home=os.homedir(),exec=run){
  await removePdfApp(appDir,home);
  await removeFinderActions(appDir,home,exec);
  const plist=path.join(home,'Library','LaunchAgents',LABEL+'.plist'),uid=String(process.getuid?process.getuid():'');
  await exec('launchctl',['bootout','gui/'+uid,plist]).catch(()=>exec('launchctl',['unload',plist]).catch(()=>{}));await fs.rm(plist,{force:true});
  for(const file of macRegistrationFiles(home)){let old;try{old=await fs.readFile(file,'utf8');}catch{continue;}const next=removePublishEntries(old);if(next!==old){await fs.copyFile(file,file+'.toolbox-backup-'+Date.now());await writeAtomic(file,next);}}
  for(const {dir} of macOfficeSideloadDirs(home)){let names=[];try{names=await fs.readdir(dir);}catch{continue;}for(const n of names)if(/^OfficeToolbox-.*\.xml$/.test(n))await fs.rm(path.join(dir,n),{force:true});}
  const cert=path.join(appDir,'generated','office-cert.pem');if(await exists(cert)){try{const sha=(await exec('openssl',['x509','-noout','-fingerprint','-sha1','-in',cert])).split('=').pop().replace(/:/g,'').trim();await exec('security',['delete-certificate','-Z',sha,path.join(home,'Library','Keychains','login.keychain-db')]);}catch{}}
  say('已从 WPS 和 Microsoft Office 中移除办公工具箱，并停止了本机服务。你的设置和备份文件没有删除。','WPS と Microsoft Office からツールボックスを取り除き、ローカルサービスを停止しました。設定とバックアップは削除していません。','Office Toolbox was removed from WPS and Microsoft Office, and the local service was stopped. Your settings and backups were not deleted.');
}

if(process.argv[1]&&process.argv[1].endsWith('mac-install.mjs')){
  const [cmd,...rest]=process.argv.slice(2);const opt=k=>{const i=rest.indexOf('--'+k);return i>=0?rest[i+1]:'';};
  const appDir=path.resolve(opt('app')||path.join(path.dirname(new URL(import.meta.url).pathname),'..'));
  (async()=>{
    if(cmd==='detect'){console.log(JSON.stringify(await detect()));return;}
    if(cmd==='uninstall'){await uninstall(appDir);return;}
    if(cmd!=='install')throw Error('用法：node lib/mac-install.mjs install|uninstall|detect --app <文件夹> [--targets wps,office] [--node <node 路径>]');
    const targets=(opt('targets')||'wps,office').split(',').map(s=>s.trim()).filter(Boolean),node=opt('node')||process.execPath;
    await fs.mkdir(path.join(appDir,'generated'),{recursive:true});
    if(targets.includes('wps'))await registerWps();
    if(targets.includes('office'))await registerOffice(appDir);
    await installAgent(appDir,node);
    await installPdfApp(appDir,node);
    if((await installFinderActions(appDir,node,os.homedir(),language,run)).length)say('已加到访达的右键菜单：选中 PDF 或图片，右键 →“快速操作”。','Finder の右クリックメニューに追加しました：PDF か画像を選び、右クリック →「クイックアクション」。','Added to the Finder right-click menu: select PDFs or pictures, right-click > Quick Actions.');
    if(targets.includes('office')){
      const help=path.join(appDir,'generated','office-first-run.html');
      await writeAtomic(help,officeFirstRun(language));
      if(!process.env.CI){await run('open',['-a','Microsoft Word']).catch(()=>{});await run('open',[help]).catch(()=>{});}
    }
    await fs.writeFile(path.join(appDir,'generated','targets.json'),JSON.stringify({targets,platform:'darwin'}));
  })().catch(e=>{console.error({zh:'出错了：',ja:'エラー：',en:'Error: '}[language]+e.message);process.exit(1);});
}
