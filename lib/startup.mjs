import path from 'node:path';
import fs from 'node:fs/promises';
import {execFile,spawn} from 'node:child_process';
import {promisify} from 'node:util';
const exec=promisify(execFile);
export async function setAutoStart(root,enabled,{platform=process.platform,execute=exec}={}){
 if(platform==='win32'){
  const script=path.join(root,'scripts','package','Integration.ps1');await fs.access(script);
  await execute('powershell.exe',['-NoProfile','-ExecutionPolicy','Bypass','-File',script,'-Action','Startup','-AppDirectory',root,...(enabled?[]:['-NoAutoStart'])],{windowsHide:true,timeout:20000});
 }else if(platform==='darwin'){
  const {launchAgent,LABEL}=await import('./mac-install.mjs'),os=await import('node:os');
  const plist=path.join(os.homedir(),'Library','LaunchAgents',LABEL+'.plist');
  // This preference applies to the next login; do not kill the service that
  // is currently saving the preference and serving the open documents.
  if(enabled){await fs.mkdir(path.dirname(plist),{recursive:true});await fs.writeFile(plist,launchAgent({node:process.execPath,appDir:root}));}
  else await fs.rm(plist,{force:true});
 }
}
export async function restartLocalService(root,{platform=process.platform,launch=spawn}={}){
 if(platform!=='win32')throw Error('请从应用程序重新打开工具箱 / アプリケーションから開き直してください。');
 const script=path.join(root,'Launch.ps1');await fs.access(script);
 const p=launch('powershell.exe',['-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File',script,'-NoOpen','-RestartOwned'],{windowsHide:true,detached:true,stdio:'ignore'});p.on('error',()=>{});p.unref();return {ok:true};
}
export async function requestCertificateTrust(root){
 if(process.platform!=='win32')throw Error('请在钥匙串访问中信任安装目录 generated/office-cert.pem / キーチェーンアクセスで証明書を信頼してください。');
 const script=path.join(root,'scripts','package','TrustOffice.ps1');await fs.access(script);
 const p=spawn('powershell.exe',['-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File',script,'-AppDirectory',root],{windowsHide:true,stdio:'ignore',detached:true});p.on('error',()=>{});p.unref();return {ok:true};
}
