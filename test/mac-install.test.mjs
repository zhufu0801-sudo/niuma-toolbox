import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {mergePublishXml,removePublishEntries,officeManifest,launchAgent,registerWps,registerOffice,uninstall,detect,installPdfApp,removePdfApp,officeFirstRun} from '../lib/mac-install.mjs';
const tmp=async t=>{const d=await fs.mkdtemp(path.join(os.tmpdir(),'macinst-'));t.after(()=>fs.rm(d,{recursive:true,force:true}));return d;};
test('publish.xml：换上办公工具箱三条，别的加载项保留；卸载只删自己的',()=>{
  const old='<?xml version="1.0"?>\n<jsplugins>\n  <jspluginonline name="Other" type="wps" url="http://x/"/>\n  <jspluginonline name="WpsCoachWriter" type="wps" url="http://old/"/>\n</jsplugins>\n';
  const next=mergePublishXml(old);assert.match(next,/name="Other"/);assert.equal((next.match(/WpsCoachWriter/g)||[]).length,1);assert.match(next,/url="http:\/\/127\.0\.0\.1:39127\/addon\/et\/"/);assert.ok(!next.includes('http://old/'));
  assert.equal(mergePublishXml(next),next);
  const back=removePublishEntries(next);assert.match(back,/name="Other"/);assert.ok(!/WpsCoach/.test(back));
  assert.match(mergePublishXml(''),/<jsplugins>[\s\S]*WpsCoachSlides[\s\S]*<\/jsplugins>/);assert.match(mergePublishXml('<jsplugins/>'),/WpsCoachSheets/);
  assert.throws(()=>mergePublishXml('<html></html>'),/格式和预期不同/);
});
test('Office 清单和登录启动项',()=>{
  const m=officeManifest('<Id>{{ID}}</Id><V>{{VERSION}}</V><S>{{BASE}}/office/taskpane.html</S><A>{{BASE}}</A>{{REQUIREMENTS}}{{RUNTIMES}}x{{RUNTIMES}}{{EXTENDED}}',{id:'abc',version:'0.14.0.0'});
  assert.equal(m,'<Id>abc</Id><V>0.14.0.0</V><S>https://localhost:39128/office/taskpane.html</S><A>https://localhost:39128</A>x');
  const p=launchAgent({node:'/opt/homebrew/bin/node',appDir:'/Users/a/Library/Application Support/OfficeToolbox/app'});
  assert.match(p,/<string>\/opt\/homebrew\/bin\/node<\/string><string>\/Users\/a\/Library\/Application Support\/OfficeToolbox\/app\/server\.mjs<\/string>/);assert.match(p,/RunAtLoad<\/key><true\/>/);
});
test('在模拟的 Mac 用户目录里登记 WPS、Office，再卸载',async t=>{
  const home=await tmp(t),app=path.join(home,'app');
  await fs.mkdir(path.join(home,'Library','Containers','com.kingsoft.wpsoffice.mac'),{recursive:true});
  await fs.mkdir(path.join(home,'Library','Containers','com.microsoft.Word','Data'),{recursive:true});
  await fs.mkdir(path.join(app,'public','office'),{recursive:true});await fs.writeFile(path.join(app,'package.json'),'{"version":"0.14.0"}');await fs.writeFile(path.join(app,'public','office','manifest-template.xml'),'<Id>{{ID}}</Id>{{BASE}}');
  const pub=path.join(home,'Library','Containers','com.kingsoft.wpsoffice.mac','Data','.kingsoft','wps','jsaddons','publish.xml');await fs.mkdir(path.dirname(pub),{recursive:true});await fs.writeFile(pub,'<jsplugins>\n<jspluginonline name="Other" url="x"/>\n</jsplugins>');
  const files=await registerWps(home);assert.equal(files.length,2);assert.match(await fs.readFile(pub,'utf8'),/Other[\s\S]*WpsCoachWriter/);assert.ok((await fs.readdir(path.dirname(pub))).some(n=>n.startsWith('publish.xml.toolbox-backup-')));
  const calls=[];const exec=async(cmd,args)=>{calls.push({cmd,args});if(cmd==='openssl'&&args[0]==='req'){await fs.writeFile(args[args.indexOf('-keyout')+1],'TEST KEY');await fs.writeFile(args[args.indexOf('-out')+1],'-----BEGIN CERTIFICATE-----\nTEST ONLY');}if(cmd==='openssl'&&args[0]==='x509')return 'sha1 Fingerprint=AA:BB';return '';};
  const written=await registerOffice(app,home,exec);assert.equal(written.length,1);assert.match(written[0].replaceAll(path.sep,'/'),/com\.microsoft\.Word\/Data\/Documents\/wef\/OfficeToolbox-.*\.xml$/);
  assert.match(await fs.readFile(path.join(app,'generated','office-cert.pem'),'utf8'),/BEGIN CERTIFICATE/);
  await uninstall(app,home,exec);assert.ok(calls.some(c=>c.cmd==='security'&&c.args[0]==='delete-certificate'));assert.ok(!/WpsCoach/.test(await fs.readFile(pub,'utf8')));assert.match(await fs.readFile(pub,'utf8'),/Other/);assert.deepEqual(await fs.readdir(path.dirname(written[0])),[]);
  assert.deepEqual(await detect(home),{wps:null,office:[]});
});
test('Mac 安装后看到的名字和说明页只用一种语言；换语言重装不留两份',async t=>{
  const home=await tmp(t),app=path.join(home,'app'),apps=path.join(home,'Applications');
  await installPdfApp(app,'/usr/bin/node',home,false);assert.deepEqual(await fs.readdir(apps),['PDF 工具.app']);
  const bundle=await installPdfApp(app,'/usr/bin/node',home,true);assert.deepEqual(await fs.readdir(apps),['PDF ツール.app']);
  const plist=await fs.readFile(path.join(bundle,'Contents','Info.plist'),'utf8'),launcher=await fs.readFile(path.join(bundle,'Contents','MacOS','pdf-toolbox'),'utf8');
  assert.ok(!/工具/.test(plist));assert.ok(!/请|服务/.test(launcher));assert.match(launcher,/インストーラー/);
  await removePdfApp(app,home);assert.deepEqual(await fs.readdir(apps),[]);
  const zh=officeFirstRun(false),jp=officeFirstRun(true);
  assert.ok(!/[ぁ-んァ-ン]/.test(zh));assert.match(zh,/“开始”→“加载项”→“办公工具箱”/);
  assert.ok(!/[这请点开装页侧栏还]/.test(jp));assert.match(jp,/「ホーム」→「アドイン」→「オフィスツールボックス」/);
});
test('Mac 安装脚本：日文版安装包用日文，桌面启动文件也跟着语言',async()=>{
  const dir=new URL('../scripts/package-mac/',import.meta.url),install=await fs.readFile(new URL('install.command',dir),'utf8'),remove=await fs.readFile(new URL('uninstall.command',dir),'utf8');
  for(const text of [install,remove]){for(const lang of ['ja','en'])assert.ok(text.includes("ui:{language:'"+lang+"'"),lang);assert.match(text,/lib\/settings\.mjs/);assert.match(text,/export TOOLBOX_LANG=/);}
  // Mac 自带的旧 bash 会把紧跟在变量名后面的全角字吃进变量名，显示成“??”：后面接全角字时要写 ${名字}。
  for(const text of [install,remove])assert.doesNotMatch(text,/\$[A-Za-z_][A-Za-z0-9_]*[^\x00-\x7f]/);
  assert.match(install,/Desktop\/オフィスツールボックス\.command/);assert.match(remove,/办公工具箱\.command" "\$HOME\/Desktop\/オフィスツールボックス\.command"/);
});
