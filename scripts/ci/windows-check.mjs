// GitHub 的 Windows 机器上检查装好的 Windows 安装包（由 .github/workflows/test-windows-package.yml 调用）。
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh] seed          安装前：放一条“别的程序”的开机启动项
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh]               检查安装结果
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh] uninstall     检查卸载
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh] no-autostart  检查“关掉开机启动”的那次安装
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh] office        检查装到 Office 的那次安装（启动助手的登记和文件）
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh] office-gone   检查卸载后 Office 的登记
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh] older-seed    在“以前装的那一份”里存一张卡片、改一个设置（这时跑着的是它的服务）
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh] older-moved   检查新版接手了没有（环境变量 OLD_DIR 是以前那一份的文件夹）
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh] cleanup       最后：删掉 seed 放的东西
// 用安装包自带的 runtime\node.exe 运行，顺便确认运行组件能用。机器上没有 WPS 和 Office，功能区按钮和侧栏里的操作测不到。
import fs from 'node:fs/promises';
import path from 'node:path';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';

const [PKG, LANG = 'ja', MODE = ''] = process.argv.slice(2);
const PDF_LINK = { zh: 'PDF 工具.lnk', ja: 'PDF ツール.lnk', en: 'PDF Tools.lnk' };
const APP = path.join(PKG, 'app'), BASE = 'http://127.0.0.1:39127';
const PUBLISH = path.join(process.env.APPDATA, 'kingsoft', 'wps', 'jsaddons', 'publish.xml');
const DESKTOP = path.join(process.env.USERPROFILE, 'Desktop');
const sleep = ms => new Promise(r => setTimeout(r, ms));
const exists = p => fs.stat(p).then(() => true, () => false);
let failed = 0;
async function step(name, fn) { try { await fn(); console.log('✓ ' + name); } catch (e) { failed++; console.log('✗ ' + name + '\n   ' + String(e && e.stack || e).split('\n').slice(0, 4).join('\n   ')); } }
async function health(ms = 60000) { const end = Date.now() + ms; let last; while (Date.now() < end) { try { const r = await fetch(BASE + '/api/health'); if (r.ok) return r.json(); last = 'HTTP ' + r.status; } catch (e) { last = e.message; } await sleep(1000); } throw Error('本机服务没有响应：' + last); }
async function token() { return (await (await fetch(BASE + '/api/session')).json()).token; }
async function post(route, body) { const r = await fetch(BASE + route, { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Coach-Token': await token() }, body: JSON.stringify(body) }); const d = await r.json(); if (!r.ok) throw Error(route + '：' + (d.error || 'HTTP ' + r.status)); return d; }

// 注册表用 Windows 自带的 reg.exe 读写。regValue 读一个值（name 传 '' 读默认值），键或值不存在时返回 null。
const reg = promisify(execFile);
const RUN = 'HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run';
// 假装是别的程序的开机启动项：安装、关掉开机启动、卸载都不应该动它（0.17.0 早先的安装包会把整个 Run 键清空）。
const OTHER = 'ToolboxCiOtherApp', OTHER_VALUE = 'C:\\ci-marker\\other-app.exe --autostart';
const MENUS = [['.pdf', 'OfficeToolbox.Open'], ['.pdf', 'OfficeToolbox.Merge'], ['.pdf', 'OfficeToolbox.Pages'], ['.jpg', 'OfficeToolbox.Pdf'], ['.jpeg', 'OfficeToolbox.Pdf'], ['.png', 'OfficeToolbox.Pdf']];
const menuKey = ([ext, verb]) => 'HKCU\\Software\\Classes\\SystemFileAssociations\\' + ext + '\\shell\\' + verb + '\\command';
async function regValue(key, name) {
  let out; try { out = (await reg('reg.exe', name ? ['query', key, '/v', name] : ['query', key, '/ve'])).stdout; } catch { return null; }
  const m = out.split(/\r?\n/).map(l => /^ {4}.*? {4}REG_(?:EXPAND_)?SZ(?: {4}(.*))?$/.exec(l)).find(Boolean);
  return m ? (m[1] || '') : null;
}
// 正在运行的本机服务各在哪个文件夹。
async function serverFolders() { const { stdout } = await reg('powershell.exe', ['-NoProfile', '-Command', "[Console]::OutputEncoding=[Text.Encoding]::UTF8;Get-CimInstance Win32_Process -Filter \"Name='node.exe'\" | Where-Object { $_.CommandLine -like '*server.mjs*' } | ForEach-Object { $_.ExecutablePath }"], { encoding: 'utf8' }); return stdout.split(/\r?\n/).filter(Boolean); }
const sameText = (a, b) => String(a).toLowerCase().includes(String(b).toLowerCase());
async function otherStartupKept() { assert.equal(await regValue(RUN, OTHER), OTHER_VALUE, '安装前放的那条别的开机启动项不见了：安装程序不能动别的程序的启动项'); }
// Office：假装别的开发者加载项已经登记在 WEF\Developer（值和子键各一个），安装和卸载都不应该动它。
const DEVELOPER = 'HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer', OTHER_ADDIN = '11111111-2222-4333-8444-555555555555', OTHER_MANIFEST = 'C:\\ci-marker\\other-addin.xml';
async function otherAddinKept() { assert.equal(await regValue(DEVELOPER, OTHER_ADDIN), OTHER_MANIFEST, '别的开发者加载项的登记不见了'); assert.equal(await regValue(DEVELOPER + '\\' + OTHER_ADDIN, 'SourceLocation'), OTHER_MANIFEST, '别的开发者加载项的子键不见了'); }
const STARTER = 'OfficeToolbox.Starter', STARTER_CLSID = '{3C0E6B5E-6C1B-4B1E-9C55-0FF1CE7001B1}', STARTER_DIR = path.join(APP, 'generated', 'office-starter');
const starterInproc = ['HKCU\\Software\\Classes\\CLSID\\', 'HKCU\\Software\\Classes\\Wow6432Node\\CLSID\\'].map(k => k + STARTER_CLSID + '\\InprocServer32');
const addinKey = host => 'HKCU\\Software\\Microsoft\\Office\\' + host + '\\Addins\\' + STARTER, HOSTS = ['Word', 'Excel', 'PowerPoint'];
async function wpsRegistered() { const xml = await fs.readFile(PUBLISH, 'utf8'); for (const n of ['WpsCoachWriter', 'WpsCoachSheets', 'WpsCoachSlides']) assert.match(xml, new RegExp('name="' + n + '"')); }
async function menusRegistered() { for (const m of MENUS) { const cmd = await regValue(menuKey(m), ''); assert.ok(cmd && sameText(cmd, path.join(APP, 'PdfLaunch.ps1')), m.join(' ') + '：' + cmd); } }

if (MODE === 'seed') {
  await step('安装前：放一条别的程序的开机启动项', async () => { await reg('reg.exe', ['add', RUN, '/v', OTHER, '/t', 'REG_SZ', '/d', OTHER_VALUE, '/f']); await otherStartupKept(); });
  await step('安装前：放一条别的开发者加载项的登记', async () => { await reg('reg.exe', ['add', DEVELOPER, '/v', OTHER_ADDIN, '/t', 'REG_SZ', '/d', OTHER_MANIFEST, '/f']); await reg('reg.exe', ['add', DEVELOPER + '\\' + OTHER_ADDIN, '/v', 'SourceLocation', '/t', 'REG_SZ', '/d', OTHER_MANIFEST, '/f']); await otherAddinKept(); });
} else if (MODE === 'office') {
  await step('装到 Office：工具箱登记了，指向这个安装目录的清单', async () => { const id = (await fs.readFile(path.join(APP, 'generated', 'office-id.txt'), 'utf8')).trim(), v = await regValue(DEVELOPER, id); assert.ok(v && sameText(v, path.join(APP, 'generated', 'office-manifest.xml')), String(v)); assert.ok(await exists(v)); });
  await step('装到 Office：别的开发者加载项的登记还在', otherAddinKept);
  await step('启动助手：Word、Excel、PowerPoint 都登记了，随程序启动', async () => { for (const h of HOSTS) { const { stdout } = await reg('reg.exe', ['query', addinKey(h), '/v', 'LoadBehavior']); assert.match(stdout, /LoadBehavior\s+REG_DWORD\s+0x3\b/, h); } });
  await step('启动助手：编译出来了，64 位和 32 位 Office 的登记都指向它', async () => { for (const k of starterInproc) { const url = await regValue(k, 'CodeBase'); assert.ok(url && url.startsWith('file:///'), k + '：' + url); const file = url.slice(8).replaceAll('/', '\\'); assert.ok(sameText(file, STARTER_DIR), file); assert.ok((await fs.stat(file)).size > 4000, file); } });
  await step('启动助手：三份空白文件填好了这台电脑的加载项 ID', async () => { const id = (await fs.readFile(path.join(APP, 'generated', 'office-id.txt'), 'utf8')).trim(); const { createRequire } = await import('node:module'); const JSZip = createRequire(path.join(APP, 'server.mjs'))('jszip'); for (const f of ['start.docx', 'start.xlsx', 'start.pptx']) { const zip = await JSZip.loadAsync(await fs.readFile(path.join(STARTER_DIR, f))), name = Object.keys(zip.files).find(n => n.endsWith('/webextension1.xml')), xml = await zip.file(name).async('string'); assert.ok(xml.includes('id="' + id + '"'), f + '：' + xml); assert.doesNotMatch(xml, /\{\{/); } });
} else if (MODE === 'office-gone') {
  await step('卸载后：启动助手的登记和文件都没了', async () => { for (const h of HOSTS) await assert.rejects(reg('reg.exe', ['query', addinKey(h)]), h); for (const k of starterInproc) await assert.rejects(reg('reg.exe', ['query', k]), k); await assert.rejects(reg('reg.exe', ['query', 'HKCU\\Software\\Classes\\' + STARTER])); assert.equal(await exists(STARTER_DIR), false); });
  await step('卸载后：Office 里工具箱的登记没了，别的开发者加载项还在', async () => { const id = (await fs.readFile(path.join(APP, 'generated', 'office-id.txt'), 'utf8')).trim(); assert.equal(await regValue(DEVELOPER, id), null); await otherAddinKept(); });
} else if (MODE === 'older-seed') {
  const old = path.join(process.env.OLD_DIR, 'app');
  await step('以前那一份在运行，存进一张卡片、改了字号', async () => {
    await health(); assert.ok((await serverFolders()).some(f => sameText(f, old)), '跑着的不是以前那一份');
    await post('/api/cards', { block: { type: 'text', text: '以前存的卡片' }, sourceHost: 'wps' });
    const s = await (await fetch(BASE + '/api/settings', { headers: { 'X-Coach-Token': await token() } })).json();
    await post('/api/settings', { patch: { text: { size: 13 } }, expectedRevision: s.revision });
  });
} else if (MODE === 'older-moved') {
  const old = path.join(process.env.OLD_DIR, 'app');
  await step('以前那一份的服务停了，跑着的是新版', async () => { await health(); const list = await serverFolders(); assert.ok(list.length && list.every(f => sameText(f, APP + path.sep)), list.join(' | ')); });
  await step('卡片和设置搬过来了，界面语言没变', async () => { const headers = { 'X-Coach-Token': await token() }; assert.ok((await (await fetch(BASE + '/api/cards', { headers })).json()).cards.some(c => JSON.stringify(c).includes('以前存的卡片'))); const s = (await (await fetch(BASE + '/api/settings', { headers })).json()).settings; assert.equal(s.text.size, 13); assert.equal(s.ui.language, LANG === 'zh' ? 'auto' : LANG); });
  await step('以前那一份的数据还在原处', async () => { assert.ok((await fs.readFile(path.join(old, 'generated', 'cards.json'), 'utf8')).includes('以前存的卡片')); });
  await step('Office：只剩新版的登记，沿用同一个编号和证书', async () => {
    const id = (await fs.readFile(path.join(APP, 'generated', 'office-id.txt'), 'utf8')).trim(); assert.equal(id, (await fs.readFile(path.join(old, 'generated', 'office-id.txt'), 'utf8')).trim());
    const { stdout } = await reg('reg.exe', ['query', DEVELOPER]); assert.ok(sameText(await regValue(DEVELOPER, id), path.join(APP, 'generated', 'office-manifest.xml'))); assert.equal((stdout.match(/office-manifest\.xml/g) || []).length, 1, stdout);
    assert.equal(await fs.readFile(path.join(APP, 'generated', 'office-cert.thumb'), 'utf8'), await fs.readFile(path.join(old, 'generated', 'office-cert.thumb'), 'utf8'));
    for (const k of starterInproc) assert.ok(decodeURI(String(await regValue(k, 'CodeBase'))).replace(/\//g, '\\').toLowerCase().includes(STARTER_DIR.toLowerCase()), await regValue(k, 'CodeBase'));
  });
  await step('开机启动、右键菜单和桌面图标都指向新版', async () => { assert.ok(sameText(await regValue(RUN, 'OfficeToolbox'), path.join(APP, 'Launch.ps1'))); await menusRegistered(); await otherStartupKept(); });
} else if (MODE === 'cleanup') {
  await step('删掉安装前放的那条加载项登记', async () => { await reg('reg.exe', ['delete', DEVELOPER, '/v', OTHER_ADDIN, '/f']).catch(() => {}); await reg('reg.exe', ['delete', DEVELOPER + '\\' + OTHER_ADDIN, '/f']).catch(() => {}); assert.equal(await regValue(DEVELOPER, OTHER_ADDIN), null); });
  await step('删掉安装前放的那条开机启动项', async () => { if (await regValue(RUN, OTHER) !== null) await reg('reg.exe', ['delete', RUN, '/v', OTHER, '/f']); assert.equal(await regValue(RUN, OTHER), null); });
} else if (MODE === 'no-autostart') {
  await step('关掉开机启动安装：没有加开机启动那一条', async () => { assert.equal(await regValue(RUN, 'OfficeToolbox'), null); });
  await step('关掉开机启动安装：别的程序的开机启动项还在', otherStartupKept);
  await step('关掉开机启动安装：WPS 登记和右键菜单照常', async () => { await wpsRegistered(); await menusRegistered(); });
} else if (MODE === 'uninstall') {
  await step('卸载后：服务停了', async () => { await sleep(2000); let up = true; try { await fetch(BASE + '/api/health'); } catch { up = false; } assert.equal(up, false, '服务还在运行'); });
  await step('卸载后：WPS 登记里没有办公工具箱了，设置保留', async () => { assert.doesNotMatch(await fs.readFile(PUBLISH, 'utf8'), /WpsCoach/); assert.ok(await exists(path.join(APP, 'generated', 'settings.json'))); });
  await step('卸载后：桌面快捷方式删掉了', async () => { for (const n of ['Office Toolbox.lnk', ...Object.values(PDF_LINK)]) assert.equal(await exists(path.join(DESKTOP, n)), false, n); });
  await step('卸载后：开机启动里工具箱那一条删掉了', async () => { assert.equal(await regValue(RUN, 'OfficeToolbox'), null); });
  await step('卸载后：别的程序的开机启动项还在', otherStartupKept);
  await step('卸载后：右键菜单删掉了', async () => { for (const m of MENUS) assert.equal(await regValue(menuKey(m), ''), null, m.join(' ')); });
} else {
  await step('安装包里的说明文件名没有乱码', async () => { for (const f of LANG === 'en' ? ['README.txt', 'User Guide.pdf', 'User Guide.docx', 'Feature Reference.pdf', 'Deployment Guide.md'] : LANG === 'ja' ? ['はじめにお読みください.txt', '操作ガイド.pdf', '操作ガイド.docx', '機能リファレンス.pdf', '企業向け一括導入ガイド.md'] : ['README.txt', '使用说明书.pdf', '使用说明书.docx', '详细功能参考.pdf', '验收记录.md', '企业批量部署说明.md']) assert.ok(await exists(path.join(PKG, f)), f); for (const f of ['Start.cmd', 'Uninstall.cmd', 'Initialize.ps1']) assert.ok(await exists(path.join(PKG, f)), f); });
  await step('本机服务已启动，版本号和安装包一致', async () => { const h = await health(); const pkg = JSON.parse(await fs.readFile(path.join(APP, 'package.json'), 'utf8')); assert.equal(h.version, pkg.version); assert.equal(h.app, 'wps-ai-coach'); });
  await step('WPS 登记：publish.xml 里有文字、表格、演示三条', wpsRegistered);
  await step('桌面快捷方式建好了（工具箱和 PDF 工具）', async () => { assert.ok(await exists(path.join(DESKTOP, 'Office Toolbox.lnk'))); assert.ok(await exists(path.join(DESKTOP, PDF_LINK[LANG])), (await fs.readdir(DESKTOP)).join(' | ')); });
  await step('开机启动：加了工具箱自己的一条，指向这个安装目录', async () => { const own = await regValue(RUN, 'OfficeToolbox'); assert.ok(own && sameText(own, path.join(APP, 'Launch.ps1')), String(own)); });
  await step('开机启动：别的程序的开机启动项还在（没有被清掉）', otherStartupKept);
  await step('右键菜单：PDF 的三项和图片的三项登记了，指向这个安装目录', menusRegistered);
  await step('WPS 加载项文件和各个页面都能取到', async () => { for (const host of ['wps', 'et', 'wpp']) for (const f of ['index.html', 'main.js', 'ribbon.xml']) assert.equal((await fetch(`${BASE}/addon/${host}/${f}`)).status, 200, host + '/' + f); for (const f of ['/tools.html', '/start.html', '/settings.html', '/studio.html', '/workspace.html', '/workflow.html', '/pdf.html', '/ai-guide.html', '/i18n-ja.js', '/i18n-ja-extra.js', '/i18n-en.js', '/icons/toolbox.svg']) assert.equal((await fetch(BASE + f)).status, 200, f); });
  await step('默认界面语言（中文包在英文 Windows 上也是中文）', async () => { const s = await (await fetch(BASE + '/api/settings', { headers: { 'X-Coach-Token': await token() } })).json(); assert.equal(s.settings.ui.language, LANG === 'zh' ? 'auto' : LANG); if (LANG === 'zh') assert.equal(s.systemLanguage, 'zh'); });
  await step('日文分词（kuromoji 词典在安装包里）', async () => { const d = await post('/api/tools/ja-style', { paragraphs: ['本を読みます。'], to: 'plain' }); assert.ok(d.edits >= 1, JSON.stringify(d)); });
  await step('日本邮编数据在安装包里，能查', async () => { const d = await post('/api/tools/postal', { action: 'zip', items: ['100-0001'] }); assert.ok(d.results[0].candidates.length >= 1, JSON.stringify(d).slice(0, 200)); });
  await step('数据脱敏的对照表用 Windows 加密保存', async () => { const st = await post('/api/tools/mask', { action: 'state' }); assert.notEqual(st.protection, 'none', JSON.stringify(st).slice(0, 200)); console.log('   protection = ' + st.protection); });
  await step('功能列表', async () => { const r = await fetch(BASE + '/api/features', { headers: { 'X-Coach-Token': await token() } }); assert.equal(r.status, 200); assert.ok((await r.json()).features.some(f => f.id === 'dataMask')); });
}
if (failed) { for (const f of ['service-error.log', 'service.log']) try { console.log('---- ' + f + ' ----\n' + (await fs.readFile(path.join(APP, f), 'utf8')).split('\n').slice(-40).join('\n')); } catch {} console.log(`\n${failed} 项没通过。`); process.exit(1); }
console.log('\n全部通过。');
