// GitHub 的 Windows 机器上检查装好的 Windows 安装包（由 .github/workflows/test-windows-package.yml 调用）。
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh]            检查安装结果
//   node windows-check.mjs <解压后的安装包文件夹> [ja|zh] uninstall  检查卸载
// 用安装包自带的 runtime\node.exe 运行，顺便确认运行组件能用。机器上没有 WPS 和 Office，功能区按钮和侧栏里的操作测不到。
import fs from 'node:fs/promises';
import path from 'node:path';
import assert from 'node:assert/strict';

const [PKG, LANG = 'ja', MODE = ''] = process.argv.slice(2);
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

if (MODE === 'uninstall') {
  await step('卸载后：服务停了', async () => { await sleep(2000); let up = true; try { await fetch(BASE + '/api/health'); } catch { up = false; } assert.equal(up, false, '服务还在运行'); });
  await step('卸载后：WPS 登记里没有办公工具箱了，设置保留', async () => { assert.doesNotMatch(await fs.readFile(PUBLISH, 'utf8'), /WpsCoach/); assert.ok(await exists(path.join(APP, 'generated', 'settings.json'))); });
  await step('卸载后：桌面快捷方式删掉了', async () => { for (const n of ['Office Toolbox.lnk', 'PDF ツール.lnk', 'PDF 工具.lnk']) assert.equal(await exists(path.join(DESKTOP, n)), false, n); });
} else {
  await step('安装包里的说明文件名没有乱码', async () => { for (const f of LANG === 'ja' ? ['はじめにお読みください.txt', '操作ガイド.pdf', '企業向け一括導入ガイド.md'] : ['README.txt', '使用说明书.pdf']) assert.ok(await exists(path.join(PKG, f)), f); for (const f of ['Start.cmd', 'Uninstall.cmd', 'Initialize.ps1']) assert.ok(await exists(path.join(PKG, f)), f); });
  await step('本机服务已启动，版本号和安装包一致', async () => { const h = await health(); const pkg = JSON.parse(await fs.readFile(path.join(APP, 'package.json'), 'utf8')); assert.equal(h.version, pkg.version); assert.equal(h.app, 'wps-ai-coach'); });
  await step('WPS 登记：publish.xml 里有文字、表格、演示三条', async () => { const xml = await fs.readFile(PUBLISH, 'utf8'); for (const n of ['WpsCoachWriter', 'WpsCoachSheets', 'WpsCoachSlides']) assert.match(xml, new RegExp('name="' + n + '"')); });
  await step('桌面快捷方式建好了（工具箱和 PDF 工具）', async () => { assert.ok(await exists(path.join(DESKTOP, 'Office Toolbox.lnk'))); assert.ok(await exists(path.join(DESKTOP, LANG === 'ja' ? 'PDF ツール.lnk' : 'PDF 工具.lnk')), (await fs.readdir(DESKTOP)).join(' | ')); });
  await step('WPS 加载项文件和各个页面都能取到', async () => { for (const host of ['wps', 'et', 'wpp']) for (const f of ['index.html', 'main.js', 'ribbon.xml']) assert.equal((await fetch(`${BASE}/addon/${host}/${f}`)).status, 200, host + '/' + f); for (const f of ['/tools.html', '/start.html', '/settings.html', '/studio.html', '/workspace.html', '/workflow.html', '/pdf.html', '/ai-guide.html', '/i18n-ja.js', '/i18n-ja-extra.js', '/icons/toolbox.svg']) assert.equal((await fetch(BASE + f)).status, 200, f); });
  await step('默认界面语言', async () => { const s = await (await fetch(BASE + '/api/settings', { headers: { 'X-Coach-Token': await token() } })).json(); assert.equal(s.settings.ui.language, LANG === 'ja' ? 'ja' : 'auto'); });
  await step('日文分词（kuromoji 词典在安装包里）', async () => { const d = await post('/api/tools/ja-style', { paragraphs: ['本を読みます。'], to: 'plain' }); assert.ok(d.edits >= 1, JSON.stringify(d)); });
  await step('日本邮编数据在安装包里，能查', async () => { const d = await post('/api/tools/postal', { action: 'zip', items: ['100-0001'] }); assert.ok(d.results[0].candidates.length >= 1, JSON.stringify(d).slice(0, 200)); });
  await step('数据脱敏的对照表用 Windows 加密保存', async () => { const st = await post('/api/tools/mask', { action: 'state' }); assert.notEqual(st.protection, 'none', JSON.stringify(st).slice(0, 200)); console.log('   protection = ' + st.protection); });
  await step('功能列表', async () => { const r = await fetch(BASE + '/api/features', { headers: { 'X-Coach-Token': await token() } }); assert.equal(r.status, 200); assert.ok((await r.json()).features.some(f => f.id === 'dataMask')); });
}
if (failed) { for (const f of ['service-error.log', 'service.log']) try { console.log('---- ' + f + ' ----\n' + (await fs.readFile(path.join(APP, f), 'utf8')).split('\n').slice(-40).join('\n')); } catch {} console.log(`\n${failed} 项没通过。`); process.exit(1); }
console.log('\n全部通过。');
