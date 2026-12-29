import path from 'node:path';
import fs from 'node:fs/promises';
import os from 'node:os';
import {execFile,spawn} from 'node:child_process';
import {promisify} from 'node:util';
const exec=promisify(execFile);
export const trustArgs=(cert,home)=>['add-trusted-cert','-r','trustRoot','-p','ssl','-k',path.posix.join(home,'Library','Keychains','login.keychain-db'),cert];
export async function setAutoStart(root,enabled,{platform=process.platform,execute=exec}={}){
 if(platform==='win32'){
  const script=path.join(root,'scripts','package','Integration.ps1');await fs.access(script);
  await execute('powershell.exe',['-NoProfile','-ExecutionPolicy','Bypass','-File',script,'-Action','Startup','-AppDirectory',root,...(enabled?[]:['-NoAutoStart'])],{windowsHide:true,timeout:20000});
 }else if(platform==='darwin'){
  const {launchAgent,LABEL}=await import('./mac-install.mjs');
  const plist=path.join(os.homedir(),'Library','LaunchAgents',LABEL+'.plist');
  // This preference applies to the next login; do not kill the service that
  // is currently saving the preference and serving the open documents.
  if(enabled){await fs.mkdir(path.dirname(plist),{recursive:true});await fs.writeFile(plist,launchAgent({node:process.execPath,appDir:root}));}
  else await fs.rm(plist,{force:true});
 }
}
export async function restartLocalService(root,{platform=process.platform,launch=spawn,execute=exec,uid=process.getuid?process.getuid():0}={}){
 if(platform==='darwin'){
  // 先看 launchd 里有没有这一项，再让它在一秒后重启：这次请求要先答复完。
  const {LABEL}=await import('./mac-install.mjs'),target='gui/'+uid+'/'+LABEL;
  try{await execute('launchctl',['print',target],{timeout:10000});}catch{throw Error('请双击桌面上的“办公工具箱.command”，重新打开工具箱。');}
  const p=launch('/bin/sh',['-c','sleep 1; exec launchctl kickstart -k "$0"',target],{detached:true,stdio:'ignore'});p.on('error',()=>{});p.unref();return {ok:true};
 }
 if(platform!=='win32')throw Error('请从应用程序重新打开工具箱');
 const script=path.join(root,'Launch.ps1');await fs.access(script);
 const p=launch('powershell.exe',['-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File',script,'-NoOpen','-RestartOwned'],{windowsHide:true,detached:true,stdio:'ignore'});p.on('error',()=>{});p.unref();return {ok:true};
}
export async function requestCertificateTrust(root,{platform=process.platform,launch=spawn,home=os.homedir()}={}){
 if(platform==='darwin'){
  const cert=path.join(root,'generated','office-cert.pem');
  try{await fs.access(cert);}catch{throw Error('还没有给 Office 用的证书。请重新运行安装程序，选择 Microsoft Office。');}
  // macOS 自己弹出密码窗口，由用户输入；这里不经手密码。
  const p=launch('security',trustArgs(cert,home),{stdio:'ignore',detached:true});p.on('error',()=>{});p.unref();return {ok:true,platform:'mac'};
 }
 if(platform!=='win32')throw Error('请在钥匙串访问中信任安装目录 generated/office-cert.pem');
 const script=path.join(root,'scripts','package','TrustOffice.ps1');await fs.access(script);
 const p=spawn('powershell.exe',['-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File',script,'-AppDirectory',root],{windowsHide:true,stdio:'ignore',detached:true});p.on('error',()=>{});p.unref();return {ok:true};
}
