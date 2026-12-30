// 访达右键菜单里的“快速操作”：合并 PDF、加页码 / 盖章、图片转 PDF（和 Windows 的右键菜单一样的三项）。
// 每一项是“~/Library/Services”里的一个 .workflow（系统自带的“自动操作”格式），内容只有一行命令：打开 PDF 工具，并带上选中的文件。
// 只放进当前用户的文件夹，不需要管理员；卸载时只删里面写着本程序路径的。
import fs from 'node:fs/promises';
import path from 'node:path';

export const FINDER_ACTIONS=[
  {id:'merge',action:'merge',zh:'合并这些 PDF',ja:'選択した PDF を結合',en:'Merge these PDFs',types:['com.adobe.pdf'],input:'com.apple.Automator.fileSystemObject.PDF'},
  {id:'pages',action:'pageNumbers',zh:'PDF 加页码、盖章、压缩…',ja:'PDF にページ番号・押印・圧縮…',en:'PDF page numbers, stamps, compress…',types:['com.adobe.pdf'],input:'com.apple.Automator.fileSystemObject.PDF'},
  {id:'images',action:'images-to-pdf',zh:'图片转成 PDF',ja:'画像を PDF に変換',en:'Convert pictures to PDF',types:['public.jpeg','public.png'],input:'com.apple.Automator.fileSystemObject.image'},
];
const esc=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const quote=s=>"'"+String(s).replace(/'/g,"'\\''")+"'";
const HEAD='<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n<plist version="1.0">';
export const servicesDir=home=>path.join(home,'Library','Services');
export const actionCommand=({node,appDir,action,japanese=false})=>`exec ${quote(node)} ${quote(path.posix.join(appDir,'lib','mac-open.mjs'))} --root ${quote(appDir)} --lang ${japanese===true?'ja':['ja','en'].includes(japanese)?japanese:'zh'} --action ${action} --files "$@"`;
export function infoPlist({title,types,id}){
  return `${HEAD}<dict>
<key>CFBundleIdentifier</key><string>com.officetoolbox.finder.${id}</string>
<key>CFBundleName</key><string>${esc(title)}</string>
<key>CFBundleShortVersionString</key><string>1.0</string>
<key>NSServices</key><array><dict>
<key>NSBackgroundColorName</key><string>background</string>
<key>NSIconName</key><string>NSTouchBarDocuments</string>
<key>NSMenuItem</key><dict><key>default</key><string>${esc(title)}</string></dict>
<key>NSMessage</key><string>runWorkflowAsService</string>
<key>NSRequiredContext</key><dict><key>NSApplicationIdentifier</key><string>com.apple.finder</string></dict>
<key>NSSendFileTypes</key><array>${types.map(t=>`<string>${t}</string>`).join('')}</array>
</dict></array>
</dict></plist>
`;
}
export function workflowDocument({command,input}){
  return `${HEAD}<dict>
<key>AMApplicationBuild</key><string>523</string>
<key>AMApplicationVersion</key><string>2.10</string>
<key>AMDocumentVersion</key><string>2</string>
<key>actions</key><array><dict><key>action</key><dict>
<key>AMAccepts</key><dict><key>Container</key><string>List</string><key>Optional</key><true/><key>Types</key><array><string>com.apple.cocoa.string</string></array></dict>
<key>AMActionVersion</key><string>2.0.3</string>
<key>AMApplication</key><array><string>Automator</string></array>
<key>AMParameterProperties</key><dict><key>COMMAND_STRING</key><dict/><key>CheckedForUserDefaultShell</key><dict/><key>inputMethod</key><dict/><key>shell</key><dict/><key>source</key><dict/></dict>
<key>AMProvides</key><dict><key>Container</key><string>List</string><key>Types</key><array><string>com.apple.cocoa.string</string></array></dict>
<key>ActionBundlePath</key><string>/System/Library/Automator/Run Shell Script.action</string>
<key>ActionName</key><string>Run Shell Script</string>
<key>ActionParameters</key><dict><key>COMMAND_STRING</key><string>${esc(command)}</string><key>CheckedForUserDefaultShell</key><true/><key>inputMethod</key><integer>1</integer><key>shell</key><string>/bin/bash</string><key>source</key><string></string></dict>
<key>BundleIdentifier</key><string>com.apple.RunShellScript</string>
<key>CFBundleVersion</key><string>2.0.3</string>
<key>CanShowSelectedItemsWhenRun</key><false/>
<key>CanShowWhenRun</key><true/>
<key>Category</key><array><string>AMCategoryUtilities</string></array>
<key>Class Name</key><string>RunShellScriptAction</string>
<key>InputUUID</key><string>6F1C1E50-3C5D-4D55-9C21-0A4E5B7C1A01</string>
<key>Keywords</key><array><string>Shell</string><string>Script</string><string>Command</string><string>Run</string><string>Unix</string></array>
<key>OutputUUID</key><string>6F1C1E50-3C5D-4D55-9C21-0A4E5B7C1A02</string>
<key>UUID</key><string>6F1C1E50-3C5D-4D55-9C21-0A4E5B7C1A03</string>
<key>UnlocalizedApplications</key><array><string>Automator</string></array>
<key>arguments</key><dict/>
<key>isViewVisible</key><integer>1</integer>
</dict><key>isViewVisible</key><integer>1</integer></dict></array>
<key>connectors</key><dict/>
<key>workflowMetaData</key><dict>
<key>applicationBundleID</key><string>com.apple.finder</string>
<key>applicationPath</key><string>/System/Library/CoreServices/Finder.app</string>
<key>inputTypeIdentifier</key><string>${input}</string>
<key>outputTypeIdentifier</key><string>com.apple.Automator.nothing</string>
<key>presentationMode</key><integer>15</integer>
<key>processesInput</key><integer>0</integer>
<key>serviceApplicationBundleID</key><string>com.apple.finder</string>
<key>serviceApplicationPath</key><string>/System/Library/CoreServices/Finder.app</string>
<key>serviceInputTypeIdentifier</key><string>${input}</string>
<key>serviceOutputTypeIdentifier</key><string>com.apple.Automator.nothing</string>
<key>serviceProcessesInput</key><integer>0</integer>
<key>systemImageName</key><string>NSTouchBarDocuments</string>
<key>useAutomaticInputType</key><integer>0</integer>
<key>workflowTypeIdentifier</key><string>com.apple.Automator.servicesMenu</string>
</dict>
</dict></plist>
`;
}
// 让系统马上重新读一遍“服务”，不用注销。失败也没关系，下次登录会读到。
const refresh=execute=>execute('/System/Library/CoreServices/pbs',['-update']).catch(()=>{});
export async function installFinderActions(appDir,node,home,japanese,execute){
  await removeFinderActions(appDir,home);const made=[];
  for(const a of FINDER_ACTIONS){
    const title=japanese==='en'?a.en:japanese&&japanese!=='zh'?a.ja:a.zh,bundle=path.join(servicesDir(home),title+'.workflow'),contents=path.join(bundle,'Contents');
    // 用户自己做过同名的“快速操作”时不碰它。
    if(await fs.stat(bundle).then(()=>true,()=>false))continue;
    await fs.mkdir(contents,{recursive:true});
    await fs.writeFile(path.join(contents,'Info.plist'),infoPlist({title,types:a.types,id:a.id}));
    await fs.writeFile(path.join(contents,'document.wflow'),workflowDocument({command:actionCommand({node,appDir,action:a.action,japanese}),input:a.input}));
    await fs.writeFile(path.join(contents,'toolbox-owner.txt'),appDir);made.push(bundle);
  }
  if(execute)await refresh(execute);
  return made;
}
export async function removeFinderActions(appDir,home,execute){
  let removed=0;
  for(const a of FINDER_ACTIONS)for(const title of [a.zh,a.ja,a.en]){
    const bundle=path.join(servicesDir(home),title+'.workflow');
    if(await fs.readFile(path.join(bundle,'Contents','toolbox-owner.txt'),'utf8').catch(()=>'')===appDir){await fs.rm(bundle,{recursive:true,force:true});removed++;}
  }
  if(removed&&execute)await refresh(execute);
  return removed;
}
