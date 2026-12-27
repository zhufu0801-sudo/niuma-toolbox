// Office 启动助手：让“办公工具箱”标签在每次打开 Word / Excel / PowerPoint 时自己出现。在真的 Office 里的样子由“Office 试验”和真机测，这里看文件和登记对不对得上。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import JSZip from 'jszip';
const url=p=>new URL('../'+p,import.meta.url),source=p=>fs.readFile(url(p),'utf8');
const HELPERS={'start.docx':'word','start.xlsx':'xl','start.pptx':'ppt'};
test('helper files reference the toolbox pane the way Office needs to load it',async()=>{
 for(const [file,dir] of Object.entries(HELPERS)){
  const zip=await JSZip.loadAsync(await fs.readFile(url('scripts/package/office-starter/'+file))),names=Object.keys(zip.files);
  const ext=names.filter(n=>/\/webextensions\/webextension\d+\.xml$/.test(n));assert.equal(ext.length,1,file);assert.ok(ext[0].startsWith(dir+'/')||ext[0].includes('/webextensions/'),ext[0]);
  const xml=await zip.file(ext[0]).async('string');
  // 安装时把 {{ID}}、{{VERSION}} 换成这台电脑的；“开发者登记”的加载项用 store="developer" storeType="Registry"。
  assert.match(xml,/id="\{\{ID\}\}"/,file);assert.match(xml,/version="\{\{VERSION\}\}"/,file);assert.match(xml,/store="developer"/,file);assert.match(xml,/storeType="Registry"/,file);
  // 带 AutoShowTaskpaneWithDocument 时侧栏会报“找不到要打开的任务窗格”。
  assert.doesNotMatch(xml,/AutoShowTaskpaneWithDocument/,file);
  // 侧栏不标成“显示”，Office 就不会载入加载项（真的 Office 里试过）。
  const pane=await zip.file(names.find(n=>n.endsWith('/webextensions/taskpanes.xml'))).async('string');assert.match(pane,/visibility="1"/,file);
  const core=names.find(n=>n==='docProps/core.xml');if(core)assert.doesNotMatch(await zip.file(core).async('string'),/<dc:creator>(?!OfficeToolbox<)[^<]+</,file);
 }
});
test('starter class, registration and package list agree',async()=>{
 const cs=await source('scripts/package/office-starter/OfficeToolboxStarter.cs'),ps=await source('scripts/package/OfficeStarter.ps1'),build=await source('scripts/package/build-release.mjs'),check=await source('scripts/ci/windows-check.mjs');
 const clsid=/ComVisible\(true\), Guid\("([0-9A-F-]{36})"\), ProgId\("([^"]+)"\)/.exec(cs);assert.ok(clsid);
 for(const s of [ps,check]){assert.ok(s.includes('{'+clsid[1]+'}'));assert.ok(s.includes("'"+clsid[2]+"'"));}
 assert.equal(/AssemblyVersion\("([^"]+)"\)/.exec(cs)[1],/Version=([\d.]+), Culture/.exec(ps)[1]);
 // 64 位和 32 位 Office 读的地方不同，两处都要登记和删除。
 assert.match(ps,/'CLSID\\'/);assert.match(ps,/'Wow6432Node\\CLSID\\'/);
 for(const f of ['OfficeToolboxStarter.cs',...Object.keys(HELPERS)]){assert.ok(build.includes("'"+f+"'"),f);await fs.access(url('scripts/package/office-starter/'+f));}
 assert.ok(build.includes("'OfficeStarter.ps1'"));
 // 用系统自带的旧编译器编译，只认 C# 5 的写法。
 assert.doesNotMatch(cs,/\$"|\?\.|\bnameof\(|=> [^;{]+;\s*$/m);
});
test('installer turns the starter on, survives its failure, and uninstall removes only its own registration',async()=>{
 const install=await source('scripts/package/Initialize.ps1'),un=await source('scripts/package/Uninstall.ps1'),ps=await source('scripts/package/OfficeStarter.ps1');
 assert.match(install,/\[switch\]\$NoOfficeStarter/);assert.match(install,/try \{ if \(\$NoOfficeStarter\) \{ & \$starterScript -AppDirectory \$appDirectory -Uninstall \} else \{ & \$starterScript -AppDirectory \$appDirectory; \$starter = \$true \} \}\s*catch \{/);
 assert.match(un,/& \$starterScript -AppDirectory \$appDirectory -Uninstall/);
 assert.match(ps,/CodeBase\)\.StartsWith\(\$mine/);
 for(const f of ['OfficeStarter.ps1','Initialize.ps1','Uninstall.ps1'])assert.equal((await fs.readFile(url('scripts/package/'+f))).subarray(0,3).toString('hex'),'efbbbf',f+' 要带 BOM，Windows 自带的 PowerShell 才不会把中文读错');
 const wf=await source('.github/workflows/test-windows-package.yml').catch(()=>'');if(wf)for(const mode of ['office','office-gone'])assert.match(wf,new RegExp('windows-check\\.mjs .* '+mode+'\\r?\\n'));
});
