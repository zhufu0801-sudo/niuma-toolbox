import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import os from 'node:os';import path from 'node:path';import vm from 'node:vm';import {readFileSync} from 'node:fs';
import {FINDER_ACTIONS,installFinderActions,removeFinderActions,actionCommand} from '../lib/mac-finder.mjs';
import {ensureService,finderUrl} from '../lib/mac-open.mjs';
import {restartLocalService,requestCertificateTrust} from '../lib/startup.mjs';
import {parseMacProxy,proxySettings} from '../lib/windows.mjs';
const tmp=async t=>{const d=await fs.mkdtemp(path.join(os.tmpdir(),'macpar-'));t.after(()=>fs.rm(d,{recursive:true,force:true}));return d;};
test('访达右键菜单：三项，跟着语言走，换语言不留两份，卸载只删自己的',async t=>{
  const home=await tmp(t),app='/Users/a/Library/Application Support/OfficeToolbox/app',dir=path.join(home,'Library','Services'),calls=[];const exec=async(c,a)=>{calls.push([c,...a].join(' '));};
  await fs.mkdir(path.join(dir,'别人的.workflow','Contents'),{recursive:true});
  await installFinderActions(app,'/opt/node',home,false,exec);
  assert.deepEqual((await fs.readdir(dir)).sort(),['别人的.workflow',...FINDER_ACTIONS.map(a=>a.zh+'.workflow')].sort());
  assert.ok(calls.some(c=>/pbs -update/.test(c)));
  await installFinderActions(app,'/opt/node',home,true,exec);
  assert.deepEqual((await fs.readdir(dir)).sort(),['别人的.workflow',...FINDER_ACTIONS.map(a=>a.ja+'.workflow')].sort());
  for(const a of FINDER_ACTIONS){const info=await fs.readFile(path.join(dir,a.ja+'.workflow','Contents','Info.plist'),'utf8'),doc=await fs.readFile(path.join(dir,a.ja+'.workflow','Contents','document.wflow'),'utf8');
    assert.ok(info.includes('<string>'+a.ja+'</string>'));assert.match(info,/com\.apple\.finder/);for(const type of a.types)assert.ok(info.includes(type));
    assert.match(doc,/Application Support\/OfficeToolbox\/app\/lib\/mac-open\.mjs/);assert.ok(doc.includes('--action '+a.action+' --files "$@"'));assert.ok(!/合并|图片|页码/.test(doc));}
  // 另一份程序卸载时不动这一份的
  assert.equal(await removeFinderActions('/other/app',home,exec),0);
  assert.equal(await removeFinderActions(app,home,exec),3);assert.deepEqual(await fs.readdir(dir),['别人的.workflow']);
});
test('用户自己有同名的快速操作时不覆盖',async t=>{
  const home=await tmp(t),mine=path.join(home,'Library','Services',FINDER_ACTIONS[0].zh+'.workflow');await fs.mkdir(mine,{recursive:true});await fs.writeFile(path.join(mine,'mine.txt'),'x');
  const made=await installFinderActions('/app','/node',home,false);assert.equal(made.length,2);assert.deepEqual(await fs.readdir(mine),['mine.txt']);
  await removeFinderActions('/app',home);assert.deepEqual(await fs.readdir(mine),['mine.txt']);
});
test('路径里有空格和单引号时，命令照样是一整段',()=>{assert.equal(actionCommand({node:"/a b/node",appDir:"/it's/app",action:'merge'}),`exec '/a b/node' '/it'\\''s/app/lib/mac-open.mjs' --root '/it'\\''s/app' --lang zh --action merge --files "$@"`);assert.match(actionCommand({node:'/n',appDir:'/a',action:'merge',japanese:true}),/ --lang ja /);});
test('选中的文件只留能处理的，按名字里的数字排好',{skip:process.platform==='win32'&&'Mac 的路径写法'},()=>{
  const u=new URL(finderUrl(['/t/10.pdf','/t/2.pdf','/t/a.png','b.pdf'],'merge'));assert.deepEqual(JSON.parse(u.searchParams.get('files')),['/t/2.pdf','/t/10.pdf']);assert.equal(u.searchParams.get('action'),'merge');
  assert.deepEqual(JSON.parse(new URL(finderUrl(['/t/a.PNG','/t/b.pdf'],'images-to-pdf')).searchParams.get('files')),['/t/a.PNG']);
  assert.throws(()=>finderUrl(['/t/a.txt'],'merge'),/请选择/);assert.throws(()=>finderUrl(['/t/a.txt'],'merge',true),/選んでください/);
});
test('服务没在运行：先请 launchd 启动；没有登记时自己启动',async t=>{
  const root=await tmp(t);let up=0;const fetchImpl=async()=>{if(!up)throw Error('down');return {ok:true};};
  assert.equal(await ensureService(root,{fetchImpl,sleep:async()=>{},execute:async(c,a)=>{assert.deepEqual([c,a[0]],['launchctl','kickstart']);up=1;}}),'launchd');
  assert.equal(await ensureService(root,{fetchImpl,sleep:async()=>{}}),'running');
  up=0;const spawned=[];
  assert.equal(await ensureService(root,{fetchImpl,sleep:async()=>{},execute:async()=>{throw Error('not loaded');},launch:(c,a)=>{spawned.push(a[0]);up=1;return {on(){},unref(){}};}}),'direct');assert.deepEqual(spawned,[path.join(root,'server.mjs')]);
  up=0;await assert.rejects(ensureService(root,{fetchImpl,sleep:async()=>{},tries:2,execute:async()=>{}}),/服务没有启动/);
});
test('Mac 上能自动重启服务、重新信任证书',async t=>{
  const root=await tmp(t),launched=[];const launch=(c,a)=>{launched.push([c,...a]);return {on(){},unref(){}};};
  assert.deepEqual(await restartLocalService(root,{platform:'darwin',launch,execute:async()=>{},uid:501}),{ok:true});assert.deepEqual(launched[0].slice(-1),['gui/501/com.officetoolbox.server']);assert.match(launched[0][2],/kickstart -k/);
  await assert.rejects(restartLocalService(root,{platform:'darwin',launch,execute:async()=>{throw Error('x');},uid:501}),/办公工具箱\.command/);
  await assert.rejects(requestCertificateTrust(root,{platform:'darwin',launch,home:'/Users/a'}),/还没有给 Office 用的证书/);
  await fs.mkdir(path.join(root,'generated'));await fs.writeFile(path.join(root,'generated','office-cert.pem'),'x');
  await requestCertificateTrust(root,{platform:'darwin',launch,home:'/Users/a'});assert.deepEqual(launched[1].slice(0,2),['security','add-trusted-cert']);assert.ok(launched[1].includes('/Users/a/Library/Keychains/login.keychain-db'));
});
test('Mac 的代理设置：从 scutil 的输出里读',async()=>{
  const on='<dictionary> {\n  ExceptionsList : <array> {\n    0 : *.local\n    1 : 169.254/16\n  }\n  HTTPEnable : 1\n  HTTPPort : 7890\n  HTTPProxy : 127.0.0.1\n  HTTPSEnable : 1\n  ProxyAutoConfigEnable : 0\n}\n';
  assert.deepEqual(parseMacProxy(on),{enabled:true,server:'127.0.0.1:7890',override:'*.local;169.254/16',autoConfig:''});
  const p=await proxySettings({platform:'darwin',cache:false,run:async()=>({stdout:on})});assert.equal(p.bypassLocal,false);
  const ok=await proxySettings({platform:'darwin',cache:false,run:async()=>({stdout:on.replace('*.local','127.0.0.1')})});assert.equal(ok.bypassLocal,true);
  assert.equal(parseMacProxy('<dictionary> {\n  FTPPassive : 1\n}\n').enabled,false);
});

test('Mac 上显示 Mac 的按键和打开办法，Windows 上不变，用户自己的内容不动',()=>{
  const load=(platform,lang)=>{const w={localStorage:{getItem:()=>lang,setItem(){}},navigator:{language:lang,platform},setTimeout(){},setInterval(){}};w.window=w;for(const f of ['i18n-ja.js','i18n-ja-extra.js','i18n.js'])vm.runInNewContext(readFileSync(new URL('../public/'+f,import.meta.url),'utf8'),w);return w.OfficeI18n;};
  const mac=load('MacIntel','zh'),macJa=load('MacIntel','ja'),win=load('Win32','zh'),winJa=load('Win32','ja');
  const tour='在 WPS 顶部找到“办公工具箱”标签。Office 打开文件几秒后，顶部也会出现这个标签。';
  assert.equal(win.t(tour),tour);
  assert.match(mac.t(tour),/开始 → 加载项 → 办公工具箱/);assert.doesNotMatch(mac.t(tour),/几秒后/);
  assert.match(macJa.t(tour),/ホーム → アドイン/);assert.match(winJa.t(tour),/数秒/);
  const undo='已替换选中的文字（可按 Ctrl+Z 撤销）。';
  assert.equal(win.t(undo),undo);assert.equal(mac.t(undo),'已替换选中的文字（可按 Command+Z 撤销）。');
  assert.match(macJa.t(undo),/Command\+Z/);assert.doesNotMatch(macJa.t(undo),/Ctrl/);assert.match(winJa.t(undo),/Ctrl\+Z/);
  assert.equal(mac.t('连不上本机服务：请双击桌面“Office Toolbox”后再试。'),'连不上本机服务：请双击桌面“办公工具箱”后再试。');
  assert.match(macJa.t('连不上本机服务：请双击桌面“Office Toolbox”后再试。'),/「オフィスツールボックス」/);
  // 英文版在 Mac 上：WPS 里那一栏就叫 Office Toolbox，不能换成中文名字。
  const e={localStorage:{getItem:()=>'en',setItem(){}},navigator:{language:'en-US',platform:'MacIntel'},setTimeout(){},setInterval(){}};e.window=e;for(const f of ['i18n-ja.js','i18n-ja-extra.js','i18n-en.js','i18n.js'])vm.runInNewContext(readFileSync(new URL('../public/'+f,import.meta.url),'utf8'),e);
  assert.match(e.OfficeI18n.t(tour),/find the “Office Toolbox” tab/);assert.doesNotMatch(e.OfficeI18n.t(tour),/[一-鿿]/);
  // Excel 的快速填充、定位在 Mac 上也是 Control，不能换成 Command。
  assert.match(mac.t('在右侧插入辅助列，按 Ctrl+E。'),/Ctrl\+E/);
  // 用户自己写的内容（卡片名字、文件名）原样显示。
  assert.equal(mac.t('已保存“'+mac.mark('Ctrl+C 小抄')+'”。'),'已保存“Ctrl+C 小抄”。');
  // 提示里举的文件位置也用 Mac 的写法；日文提示不管是词典里的还是服务已经翻好的都一样。
  assert.equal(mac.t('请选择已保存的文件（要完整位置，例如 C:\\资料\\合同.pdf）。'),'请选择已保存的文件（要完整位置，例如 /Users/你的用户名/Documents/合同.pdf）。');
  assert.equal(mac.t('请输入完整路径，例如 C:\\Users\\你的用户名\\Documents\\备份。'),'请输入完整路径，例如 /Users/你的用户名/Documents/备份。');
  for(const s of ['PDF 文件位置，例如 C:\\资料\\合同.pdf','保存済みのファイルを選択してください（例：C:\\資料\\契約書.pdf）。','请选择已保存的文件（要完整位置，例如 C:\\资料\\合同.pdf）。']){assert.match(macJa.t(s),/\/Users\/ユーザー名\/Documents\/契約書\.pdf/);assert.match(winJa.t(s),/C:\\資料\\契約書\.pdf/);}
  // 每一句 Mac 的说法都有日文。
  for(const zh of ['需要时可重新运行 Start.cmd 选择安装到 Office。','可在 PDF 文件上点右键（Windows 11：显示更多选项），双击桌面 PDF 工具，或从 WPS 的 PDF 与流程组打开。','PDF 工具可以从右键菜单、桌面图标或 WPS 的“PDF 与流程”打开。Windows 11 的右键菜单要先点“显示更多选项”。','Office 版：打开 Word、Excel、PowerPoint 的文件后，顶部会自动出现“办公工具箱”。'])
    {assert.match(macJa.t(zh),/[ぁ-ん]/);assert.doesNotMatch(macJa.t(zh),/Start\.cmd|Windows 11|自動で表示/);assert.doesNotMatch(mac.t(zh),/Start\.cmd|Windows 11|自动出现/);}
});

test('每个页面都告诉浏览器不用翻译：日文版打开时 Edge 不会再问“要不要翻译中文”',async()=>{
  const dir=new URL('../public/',import.meta.url);
  for(const f of (await fs.readdir(dir)).filter(f=>f.endsWith('.html'))){const s=await fs.readFile(new URL(f,dir),'utf8');if(/<html lang="zh-CN"/.test(s))assert.match(s,/<meta name="google" content="notranslate">/,f);}
});
