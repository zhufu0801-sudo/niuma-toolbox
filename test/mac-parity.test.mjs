import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import os from 'node:os';import path from 'node:path';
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
test('路径里有空格和单引号时，命令照样是一整段',()=>{assert.equal(actionCommand({node:"/a b/node",appDir:"/it's/app",action:'merge'}),`exec '/a b/node' '/it'\\''s/app/lib/mac-open.mjs' --root '/it'\\''s/app' --action merge --files "$@"`);});
test('选中的文件只留能处理的，按名字里的数字排好',{skip:process.platform==='win32'&&'Mac 的路径写法'},()=>{
  const u=new URL(finderUrl(['/t/10.pdf','/t/2.pdf','/t/a.png','b.pdf'],'merge'));assert.deepEqual(JSON.parse(u.searchParams.get('files')),['/t/2.pdf','/t/10.pdf']);assert.equal(u.searchParams.get('action'),'merge');
  assert.deepEqual(JSON.parse(new URL(finderUrl(['/t/a.PNG','/t/b.pdf'],'images-to-pdf')).searchParams.get('files')),['/t/a.PNG']);
  assert.throws(()=>finderUrl(['/t/a.txt'],'merge'),/请选择/);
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
