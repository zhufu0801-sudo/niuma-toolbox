import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import path from 'node:path';import os from 'node:os';import vm from 'node:vm';
import {queuePdf,pdfUrl} from '../lib/pdf-launch.mjs';
import {setAutoStart} from '../lib/startup.mjs';
import {installPdfApp,removePdfApp,officeManifest} from '../lib/mac-install.mjs';
const source=p=>fs.readFile(new URL('../'+p,import.meta.url),'utf8');
test('shared recovery retries an expired token once and never replays remote requests',async()=>{
 const code=await source('public/service-client.js');let calls=[],count=0;
 const c={URL,Headers,location:{href:'http://127.0.0.1:39127/pdf.html',origin:'http://127.0.0.1:39127'},fetch:async(url,opt)=>{calls.push({url,opt});if(url==='/api/session')return Response.json({token:'new'});count++;return count===1?Response.json({code:'AUTH_EXPIRED'},{status:403}):Response.json({ok:true});}};c.window=c;vm.runInNewContext(code,c);
 assert.equal((await c.fetch('/api/tools/pdf',{method:'POST',headers:{'X-Coach-Token':'old'},body:'{"action":"merge"}'})).status,200);assert.equal(calls.length,3);assert.equal(calls[2].opt.headers.get('X-Coach-Token'),'new');assert.equal(calls[2].opt.body,calls[0].opt.body);
 calls=[];count=0;await c.fetch('https://example.org/api/tools/pdf',{headers:{'X-Coach-Token':'old'}});assert.equal(calls.length,1);
 const fail={URL,Headers,location:c.location,fetch:async()=>Response.json({code:'AUTH_EXPIRED'},{status:403})};fail.window=fail;vm.runInNewContext(code,fail);await assert.rejects(fail.fetch('/api/x',{headers:{'X-Coach-Token':'old'}}));
});
test('every HTML page loads shared recovery before other scripts',async()=>{
 async function walk(d){for(const e of await fs.readdir(d,{withFileTypes:true})){const p=path.join(d,e.name);if(e.isDirectory())await walk(p);else if(p.endsWith('.html')){const s=await fs.readFile(p,'utf8');if(s.includes('<script'))assert.match(s,/<head[^>]*><script src="\/service-client.js"><\/script>/i,p);}}}await walk(path.resolve('public'));
});
test('Windows startup registration/removal uses fixed arguments and owned entries',async()=>{
 const root=path.resolve('.'),calls=[];await setAutoStart(root,true,{platform:'win32',execute:async(...args)=>calls.push(args)});await setAutoStart(root,false,{platform:'win32',execute:async(...args)=>calls.push(args)});assert.ok(!calls[0][1].includes('-NoAutoStart'));assert.ok(calls[1][1].includes('-NoAutoStart'));assert.equal(calls[0][2].windowsHide,true);
 const s=await source('scripts/package/Integration.ps1');assert.match(s,/CurrentVersion\\Run/);assert.match(s,/Remove-OwnedValue/);assert.match(s,/\.Contains\(\$AppDirectory\)/);assert.match(s,/NoContextMenu/);assert.match(s,/MultiSelectModel/);assert.match(await source('Launch.ps1'),/AddMinutes\(2\)/);
});
test('Explorer calls for 3 PDFs coalesce into one naturally sorted workbench URL',async t=>{
 const root=await fs.mkdtemp(path.join(os.tmpdir(),'pdf-queue-'));t.after(()=>fs.rm(root,{recursive:true,force:true}));const opened=[];await Promise.all(['doc10.pdf','doc2.pdf','doc1.pdf'].map(name=>queuePdf({root,file:path.join(root,name),open:async url=>opened.push(url),quietMs:30})));assert.equal(opened.length,1);assert.deepEqual(JSON.parse(new URL(opened[0]).searchParams.get('files')).map(p=>path.basename(p)),['doc1.pdf','doc2.pdf','doc10.pdf']);assert.deepEqual(await fs.readdir(path.join(root,'generated','pdf-queue')),[]);assert.throws(()=>pdfUrl([],'bad'));
});
test('Office has all hosts, search/PDF controls, versioned URLs and protected-view guidance',async()=>{
 const m=officeManifest(await source('public/office/manifest-template.xml'),{id:'00000000-0000-4000-8000-000000000001',version:'0.17.0.0'});for(const h of ['Workbook','Document','Presentation'])assert.ok(m.includes('Host Name="'+h+'"'));assert.equal((m.match(/id="OfficeToolbox.Find"/g)||[]).length,3);assert.equal((m.match(/id="OfficeToolbox.Pdf"/g)||[]).length,3);assert.ok(m.includes('taskpane.html?v=0.17.0.0'));assert.match(m,/启用编辑/);assert.ok(!m.includes('{{'));
});
test('Mac standalone PDF app is generated and only its own bundle is removed',async t=>{
 const home=await fs.mkdtemp(path.join(os.tmpdir(),'pdf-mac-'));t.after(()=>fs.rm(home,{recursive:true,force:true}));const root=path.join(home,'app'),bundle=await installPdfApp(root,'/usr/bin/node',home);assert.match(await fs.readFile(path.join(bundle,'Contents','MacOS','pdf-toolbox'),'utf8'),/pdf\.html/);await removePdfApp('other',home);await fs.access(bundle);await removePdfApp(root,home);await assert.rejects(fs.access(bundle));
});
