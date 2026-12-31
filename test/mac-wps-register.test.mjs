import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {registerWps,uninstall} from '../lib/mac-install.mjs';
import {MAC_WPS_BUNDLES,macWpsContainer,macRegistrationFile,macRegistrationFiles,wpsEnvironment} from '../lib/windows.mjs';
import {openDocument} from '../lib/open-document.mjs';
const [CN,GLOBAL]=MAC_WPS_BUNDLES;
const tmp=async t=>{const d=await fs.mkdtemp(path.join(os.tmpdir(),'macwps-'));t.after(()=>fs.rm(d,{recursive:true,force:true}));return d;};
const inside=(home,b)=>macRegistrationFile(path.join(macWpsContainer(home,b),'Data'));
const has=f=>fs.readFile(f,'utf8').then(s=>/WpsCoachWriter/.test(s),()=>false);
test('Mac 国际版 WPS：登记到它自己的容器里，卸载也删得掉',async t=>{
  const home=await tmp(t);await fs.mkdir(macWpsContainer(home,GLOBAL),{recursive:true});
  await registerWps(home,{app:null});assert.ok(await has(inside(home,GLOBAL)));assert.equal(await has(inside(home,CN)),false);
  await uninstall(path.join(home,'app'),home,async()=>'');for(const f of macRegistrationFiles(home))assert.equal(await has(f),false,f);
});
test('Mac 上 WPS 还没打开过：替用户打开一次，容器出来以后再登记',async t=>{
  const home=await tmp(t),calls=[];
  const exec=async(cmd,args)=>{calls.push(cmd);if(cmd==='plutil')return GLOBAL+'\n';if(cmd==='open')setTimeout(()=>fs.mkdir(path.join(macWpsContainer(home,GLOBAL),'Data'),{recursive:true}),30);return '';};
  await registerWps(home,{app:'/Applications/wpsoffice.app',exec,waitMs:3000,stepMs:10});
  assert.deepEqual(calls,['plutil','open']);assert.ok(await has(inside(home,GLOBAL)));
  calls.length=0;await registerWps(home,{app:'/Applications/wpsoffice.app',exec,waitMs:3000,stepMs:10});assert.deepEqual(calls,['plutil'],'打开过的不再打开');
});
test('Mac 上打开后容器还是没出来：不报错，只登记普通位置',async t=>{
  const home=await tmp(t),files=await registerWps(home,{app:'/Applications/wpsoffice.app',exec:async c=>c==='plutil'?CN:'',waitMs:30,stepMs:10});
  assert.deepEqual(files,[macRegistrationFile(home)]);
});
test('Mac 的登记状态：有容器时只登记在普通位置不算登记好了',{skip:process.platform==='win32'},async t=>{
  const home=await tmp(t),env=()=>wpsEnvironment({platform:'darwin',cache:false,home});
  await registerWps(home,{app:null});assert.equal((await env()).registration.found,true);
  await fs.mkdir(macWpsContainer(home,GLOBAL),{recursive:true});assert.equal((await env()).registration.found,false);
  await registerWps(home,{app:null});const r=(await env()).registration;assert.equal(r.found,true);assert.equal(r.file,inside(home,GLOBAL));
});
test('Mac 上只装了国际版 WPS：生成的文件也用 WPS 打开',async()=>{
  const seen=[];await openDocument('/tmp/a.pptx',{prefer:'wps',platform:'darwin',start:async(cmd,args,msg)=>{seen.push(args);if(args[1]===CN)throw Error(msg);}});
  assert.deepEqual(seen,[['-b',CN,'/tmp/a.pptx'],['-b',GLOBAL,'/tmp/a.pptx']]);
});
