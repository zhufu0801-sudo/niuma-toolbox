// GitHub 的 macOS 机器上检查装好的办公工具箱（先运行 scripts/ci/mac-install.sh）。
//   node scripts/ci/mac-check.mjs          检查安装结果
//   node scripts/ci/mac-check.mjs uninstall 检查卸载
// 装的是日文版时，最后加 ja；英文版加 en。
// 这台机器上没有 WPS 和 Office，所以只能测“不用界面”的部分：本机服务、登记文件、钥匙串、路径、Office 侧栏网页、卸载。
// 功能区按钮、侧栏里的操作还是要在真的 Mac 上点一遍。
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import https from 'node:https';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';

const HOME = os.homedir(), APP = path.join(HOME, 'Library', 'Application Support', 'OfficeToolbox', 'app'), BASE = 'http://127.0.0.1:39127';
const SERVICES = path.join(HOME, 'Library', 'Services'), { FINDER_ACTIONS: FINDER } = await import('../../lib/mac-finder.mjs');
const PLIST = path.join(HOME, 'Library', 'LaunchAgents', 'com.officetoolbox.server.plist');
const run = (cmd, args) => new Promise((ok, bad) => execFile(cmd, args, { encoding: 'utf8', timeout: 120000 }, (e, out, err) => e ? bad(Object.assign(e, { stderr: err })) : ok(out)));
const sleep = ms => new Promise(r => setTimeout(r, ms));
const exists = p => fs.stat(p).then(() => true, () => false);
const LANG = process.argv.slice(2).find(a => a === 'ja' || a === 'en') || 'zh', LANGS = ['zh', 'ja', 'en'], PDF_NAME = { zh: 'PDF 工具', ja: 'PDF ツール', en: 'PDF Tools' };
const PDF_APP = path.join(HOME, 'Applications', PDF_NAME[LANG] + '.app'), DESKTOP_START = path.join(HOME, 'Desktop', { zh: '办公工具箱', ja: 'オフィスツールボックス', en: 'Office Toolbox' }[LANG] + '.command');
let failed = 0;
async function step(name, fn) { try { await fn(); console.log('✓ ' + name); } catch (e) { failed++; console.log('✗ ' + name + '\n   ' + String(e && e.stack || e).split('\n').slice(0, 4).join('\n   ')); } }
async function health(ms = 30000) { const end = Date.now() + ms; let last; while (Date.now() < end) { try { const r = await fetch(BASE + '/api/health'); if (r.ok) return r.json(); last = 'HTTP ' + r.status; } catch (e) { last = e.message; } await sleep(1000); } throw Error('本机服务没有响应：' + last); }
async function restart() { const uid = String(process.getuid()); await run('launchctl', ['kickstart', '-k', `gui/${uid}/com.officetoolbox.server`]); await sleep(2000); return health(); }
async function token() { return (await (await fetch(BASE + '/api/session')).json()).token; }
async function mask(body) { const r = await fetch(BASE + '/api/tools/mask', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Coach-Token': await token() }, body: JSON.stringify(body) }); const d = await r.json(); if (!r.ok) throw Error(d.error || 'HTTP ' + r.status); return d; }
function getHttps(url) { return new Promise((ok, bad) => https.get(url, { rejectUnauthorized: false }, res => { let b = ''; res.setEncoding('utf8'); res.on('data', c => { b += c; }); res.on('end', () => ok({ status: res.statusCode, body: b })); }).on('error', bad)); }
async function showLog() { try { const log = await fs.readFile(path.join(APP, 'generated', 'server.log'), 'utf8'); console.log('---- server.log（最后 40 行）----\n' + log.split('\n').slice(-40).join('\n')); } catch { console.log('（没有 server.log）'); } }

if (process.argv[2] === 'uninstall') {
  await step('卸载：运行 uninstall.command', async () => { const pkg = (await fs.readdir('/tmp/unzip-check')).find(n => /macOS/.test(n)); await run('bash', [path.join('/tmp/unzip-check', pkg, 'uninstall.command')]); });
  await step('卸载后：自动启动项删掉了、服务停了', async () => { assert.equal(await exists(PLIST), false); await sleep(2000); let up = true; try { await fetch(BASE + '/api/health'); } catch { up = false; } assert.equal(up, false, '服务还在运行'); });
  await step('卸载后：访达右键菜单里的三项已移除，别的不动', async () => { const names = await fs.readdir(SERVICES).catch(() => []); assert.deepEqual(names.filter(n => FINDER.some(a => LANGS.some(l => n === a[l] + '.workflow'))), []); assert.ok(names.includes('CI-other.workflow'), '别人的“快速操作”被删了'); });
  await step('卸载后：独立 PDF 应用和桌面启动文件已移除', async () => { assert.equal(await exists(PDF_APP), false); assert.equal(await exists(DESKTOP_START), false); });
  await step('卸载后：WPS 登记里没有办公工具箱了，设置保留', async () => { const xml = await fs.readFile(path.join(HOME, '.kingsoft', 'wps', 'jsaddons', 'publish.xml'), 'utf8'); assert.doesNotMatch(xml, /WpsCoach/); assert.ok(await exists(path.join(APP, 'generated'))); });
} else {
  await step('独立 PDF 应用存在且启动器可执行', async () => { const executable=path.join(PDF_APP,'Contents','MacOS','pdf-toolbox');assert.ok((await fs.stat(executable)).mode & 0o111);assert.match(await fs.readFile(executable,'utf8'),/pdf\.html/); });
  await step('名字和界面的语言跟着安装包', async () => { for (const l of LANGS) if (l !== LANG) assert.equal(await exists(path.join(HOME, 'Applications', PDF_NAME[l] + '.app')), false, l); assert.ok(await exists(DESKTOP_START)); await health(); const lang = (await (await fetch(BASE + '/api/settings', { headers: { 'X-Coach-Token': await token() } })).json()).settings.ui.language; assert.equal(lang, LANG === 'zh' ? 'auto' : LANG); });
  await step('图片组件：Apple 芯片和 Intel 的都在，这台机器上能画图', async () => { for (const arch of process.env.MAC_ALL_CHIPS ? ['arm64', 'x64'] : [process.arch]) assert.ok((await fs.readdir(path.join(APP, 'node_modules', '@napi-rs', 'canvas-darwin-' + arch))).some(n => n.endsWith('.node')), arch); const { createRequire } = await import('node:module'); const { createCanvas } = createRequire(path.join(APP, 'package.json'))('@napi-rs/canvas'); const c = createCanvas(20, 20); c.getContext('2d').fillRect(0, 0, 20, 20); assert.ok(c.toBuffer('image/png').length > 50); });
  await step('本机服务由 launchd 自动启动，版本号正确', async () => { const h = await health(); const pkg = JSON.parse(await fs.readFile(path.join(APP, 'package.json'), 'utf8')); assert.equal(h.version, pkg.version); assert.match(await fs.readFile(PLIST, 'utf8'), /com\.officetoolbox\.server/); });
  await step('WPS 登记：publish.xml 里有文字、表格、演示三条', async () => { const xml = await fs.readFile(path.join(HOME, '.kingsoft', 'wps', 'jsaddons', 'publish.xml'), 'utf8'); for (const n of ['WpsCoachWriter', 'WpsCoachSheets', 'WpsCoachSlides']) assert.match(xml, new RegExp('name="' + n + '"')); });
  await step('WPS 加载项文件都能取到（功能区、脚本、图标、侧栏）', async () => { for (const host of ['wps', 'et', 'wpp']) for (const f of ['index.html', 'main.js', 'ribbon.xml']) { const r = await fetch(`${BASE}/addon/${host}/${f}`); assert.equal(r.status, 200, host + '/' + f); } for (const f of ['/tools.html', '/mask-engine.js', '/mask-host.js', '/mask-panel.js', '/icons/shield.svg']) assert.equal((await fetch(BASE + f)).status, 200, f); });
  await step('日文分词（kuromoji 词典在安装包里）', async () => { const r = await fetch(BASE + '/api/tools/ja-style', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Coach-Token': await token() }, body: JSON.stringify({ paragraphs: ['本を読みます。'], to: 'plain' }) }); const d = await r.json(); assert.equal(r.status, 200, d.error); assert.ok(d.edits >= 1, JSON.stringify(d)); });
  await step('日本邮编数据在安装包里，能查', async () => { const t = await token(), r = await fetch(BASE + '/api/tools/postal', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Coach-Token': t }, body: JSON.stringify({ action: 'zip', items: ['100-0001'] }) }); const d = await r.json(); assert.equal(r.status, 200, d.error); assert.equal(d.results[0].candidates[0].city, '千代田区'); });
  await step('钥匙串：对照表加密，重启服务后还能读出来', async () => {
    const st = await mask({ action: 'state' }); assert.equal(st.protection, 'keychain');
    await mask({ action: 'profiles', profiles: [{ name: 'CI', words: '张三' }] });
    const rec = (await mask({ action: 'save', record: { kind: 'doc', host: 'wps', name: 'CI.docx', mode: 'code', counts: { WORD: 1 }, total: 1, pairs: [{ original: '张三', masked: '【名称A】', type: 'WORD', count: 1 }], data: { seq: {} } } })).record;
    assert.doesNotMatch(await fs.readFile(path.join(APP, 'generated', 'masking.json'), 'utf8'), /张三/);
    await restart();
    assert.equal((await mask({ action: 'get', id: rec.id })).pairs[0].original, '张三');
    await mask({ action: 'delete', id: rec.id });
  });
  await step('中文和带空格的路径：副本文件名放在原文件旁边', async () => {
    const dir = path.join(HOME, 'Documents', '测试 文件夹 2026'); await fs.mkdir(dir, { recursive: true }); await fs.writeFile(path.join(dir, '合同 草稿.docx'), 'x');
    const t = await mask({ action: 'target', source: path.join(dir, '合同 草稿.docx'), name: '合同 草稿.docx' }); assert.equal(t.path, path.join(dir, '合同 草稿-脱敏.docx'));
    const j = await mask({ action: 'target', source: path.join(dir, '合同 草稿.docx'), name: '合同 草稿.docx', lang: 'ja' }); assert.equal(path.basename(j.path), '合同 草稿-マスキング.docx');
  });
  await step('Office 侧栏：生成本机证书、放入加载项清单，https 网页能打开', async () => {
    // 真实安装时 macOS 会要求输密码来信任证书；这里跳过“信任”这一步（GitHub 机器上没人输密码），其余照常。
    const fake = await fs.mkdtemp(path.join(os.tmpdir(), 'office-home-'));
    for (const a of ['Word', 'Excel', 'Powerpoint']) await fs.mkdir(path.join(fake, 'Library', 'Containers', 'com.microsoft.' + a, 'Data', 'Documents'), { recursive: true });
    const { registerOffice } = await import(path.join(APP, 'lib', 'mac-install.mjs'));
    const written = await registerOffice(APP, fake, (cmd, args) => cmd === 'security' ? Promise.resolve('') : run(cmd, args));
    assert.equal(written.length, 3); assert.match(await fs.readFile(written[0], 'utf8'), /<OfficeApp[\s\S]*https:\/\/localhost:39128/);
    await restart(); await sleep(1500);
    const page = await getHttps('https://localhost:39128/office/taskpane.html'); assert.equal(page.status, 200); assert.match(page.body, /mask-panel\.js/);
    for (const f of ['/mask-engine.js', '/mask-host.js', '/mask-panel.js']) assert.equal((await getHttps('https://localhost:39128' + f)).status, 200, f);
  });
  await step('访达右键菜单：三项都在，系统认得，点了会带着选中的文件打开 PDF 工具', async () => {
    const dir = path.join(HOME, 'Documents', '访达 测试'); await fs.mkdir(dir, { recursive: true }); await fs.mkdir(path.join(SERVICES, 'CI-other.workflow'), { recursive: true });
    const pdfs = ['2 合同.pdf', '10 合同.pdf'].map(n => path.join(dir, n)), pic = path.join(dir, '照片.png'); for (const f of [...pdfs, pic]) await fs.writeFile(f, 'x');
    for (const a of FINDER) {
      for (const l of LANGS) if (l !== LANG) assert.equal(await exists(path.join(SERVICES, a[l] + '.workflow')), false, l);
      const bundle = path.join(SERVICES, a[LANG] + '.workflow'), wflow = path.join(bundle, 'Contents', 'document.wflow'); await run('plutil', ['-lint', path.join(bundle, 'Contents', 'Info.plist'), wflow]);
      const command = JSON.parse(await run('plutil', ['-convert', 'json', '-o', '-', wflow])).actions[0].action.ActionParameters.COMMAND_STRING, files = a.action === 'images-to-pdf' ? [pic] : [...pdfs].reverse();
      const out = await new Promise((ok, bad) => execFile('/bin/bash', ['-c', command, 'bash', ...files], { encoding: 'utf8', env: { ...process.env, TOOLBOX_PRINT_URL: '1' }, timeout: 90000 }, (e, o, err) => e ? bad(Object.assign(e, { stderr: err })) : ok(o))), url = new URL(out.trim());
      assert.equal(url.searchParams.get('action'), a.action); assert.deepEqual(JSON.parse(url.searchParams.get('files')), a.action === 'images-to-pdf' ? [pic] : pdfs);
      // 用系统自带的“自动操作”真的运行一遍（和在访达里点一样，会在浏览器里打开）。
      await run('automator', ['-i', files[0], bundle]);
    }
  });
  await step('关掉自动启动、服务也没在运行时，桌面的启动文件能把它叫起来', async () => {
    const uid = String(process.getuid()); assert.match(await fs.readFile(DESKTOP_START, 'utf8'), /mac-open\.mjs" --root .* --page settings/);
    await run('launchctl', ['bootout', 'gui/' + uid, PLIST]); await sleep(1500); let up = true; try { await fetch(BASE + '/api/health'); } catch { up = false; } assert.equal(up, false);
    await run('bash', [DESKTOP_START]); await health(5000);
    await run('pkill', ['-f', path.join(APP, 'server.mjs')]); await sleep(1500); await run('launchctl', ['bootstrap', 'gui/' + uid, PLIST]); await health();
  });
  await step('从网页里重启服务（更新后会用到）', async () => {
    const pid = async () => ((await run('launchctl', ['print', `gui/${process.getuid()}/com.officetoolbox.server`])).match(/\bpid = (\d+)/) || [])[1], before = await pid(); assert.ok(before);
    const r = await fetch(BASE + '/api/service/restart', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Coach-Token': await token() }, body: '{}' }); assert.equal(r.status, 200);
    let after = before; for (let i = 0; i < 30 && (!after || after === before); i++) { await sleep(1000); after = await pid().catch(() => ''); } assert.ok(after && after !== before, '进程没有换'); await health();
  });
  const canvas = async () => { const { createRequire } = await import('node:module'); return createRequire(path.join(APP, 'package.json'))('@napi-rs/canvas').createCanvas; };
  const post = async (url, body) => { const r = await fetch(BASE + url, { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Coach-Token': await token() }, body: JSON.stringify(body) }), d = await r.json(); assert.equal(r.status, 200, JSON.stringify(d)); return d; };
  // 画字用的字体要真的写得出这些字：云端的 Mac 上画布找不到“苹方”，会把“议、时、间”画成方框。
  const FONT = '"Hiragino Sans GB", "Heiti SC", "Songti SC", "Hiragino Sans"';
  await step('图片转文字（系统自带的识别）：中文、日文', async () => {
    const createCanvas = await canvas();
    for (const [lang, text, want] of [['zh', '会议时间：星期三下午', /会议时间.*星期三下午/], ['ja', '会議は水曜日の午後です', /会議は水曜日の午後です/]]) {
      const c = createCanvas(1200, 200), g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, 1200, 200); g.fillStyle = '#000'; g.font = '64px ' + FONT; g.fillText(text, 40, 120);
      const d = await post('/api/tools/ocr', { image: c.toBuffer('image/png').toString('base64'), lang }); console.log('   ' + lang + ' → ' + d.text); assert.match(d.text.replace(/\s/g, ''), want);
    }
  });
  await step('剪贴板：读得到，新复制的能自动记下来', async () => {
    const { readClipboardText, watchClipboard } = await import(path.join(APP, 'lib', 'clipboard-watch.mjs')), copy = t => new Promise((ok, bad) => { const p = execFile('pbcopy', [], { env: { ...process.env, LC_CTYPE: 'UTF-8' } }, e => e ? bad(e) : ok()); p.stdin.end(t); });
    await copy('第一段 テスト'); assert.equal(await readClipboardText(), '第一段 テスト');
    // 服务由 launchd 启动，没有语言设置，要从服务那边也读一次。
    const got = JSON.stringify(await post('/api/pastebar/clipboard', {})); assert.match(got, /第一段 テスト/);
    const seen = [], w = watchClipboard(t => seen.push(t), { interval: 300 }), keep = setInterval(() => {}, 1000); await sleep(1200); await copy('第二段'); await sleep(1500); w.stop(); clearInterval(keep); assert.deepEqual(seen, ['第二段']);
  });
  await step('PDF：图片转 PDF、合并、加页码、加中日文页眉、压缩，文件夹名带中文和空格', async () => {
    const createCanvas = await canvas(), dir = path.join(HOME, 'Documents', 'PDF 测试 2026'); await fs.mkdir(dir, { recursive: true });
    // 第二张像手机拍的照片：又大又细，压缩才有东西可压。
    const paths = []; for (const n of [1, 2]) { const w = n * 1300 - 700, h = n * 1700 - 900, c = createCanvas(w, h), g = c.getContext('2d'), im = g.createImageData(w, h); for (let i = 0; i < im.data.length; i++) im.data[i] = i % 4 === 3 || n === 1 ? 255 : 120 + Math.random() * 90; g.putImageData(im, 0, 0); g.fillStyle = '#c00'; g.fillRect(100, 100 * n, 200, 200); const f = path.join(dir, `发票 ${n}.jpg`); await fs.writeFile(f, c.toBuffer('image/jpeg', 95)); paths.push(f); }
    const pdf = body => post('/api/tools/pdf', body), pages = async p => (await pdf({ action: 'info', path: p })).pages;
    const one = await pdf({ action: 'images-to-pdf', paths }); assert.equal(await pages(one.path), 2);
    const two = await pdf({ action: 'merge', paths: [one.path, one.path] }); assert.equal(await pages(two.path), 4);
    const numbered = await pdf({ action: 'pageNumbers', path: two.path }), marked = await pdf({ action: 'watermark', text: '副本', path: numbered.path }), head = await pdf({ action: 'headerFooter', text: '内部资料 請求書', position: 'top-center', fontSize: 28, path: one.path }), small = await pdf({ action: 'compress', level: 'small', path: two.path });
    for (const [r, n] of [[numbered, 4], [marked, 4], [head, 2], [small, 4]]) assert.equal(await pages(r.path), n);
    console.log('   压缩：' + small.before + ' → ' + small.after); assert.ok(small.after < small.before * 0.8);
    // 加上去的中文、日文真的看得见：把这一页变成图片，再用系统的文字识别读一遍。
    const shot = await pdf({ action: 'to-images', path: head.path, pages: '1', dpi: 150 }); const png = await fs.readFile(path.isAbsolute(shot.files[0]) ? shot.files[0] : path.join(shot.folder, shot.files[0]));
    if (process.platform === 'darwin') { const d = await post('/api/tools/ocr', { image: png.toString('base64'), lang: 'ja' }); console.log('   页眉读出来是：' + d.text.replace(/\s+/g, ' ')); assert.match(d.text.replace(/\s/g, ''), /請求書/); }
    console.log('   ' + [one, two, numbered, marked, head, small].map(r => path.basename(r.path)).join(' / '));
  });
  await step('没装 WPS 时，生成的文件改用系统默认程序打开', async () => {
    const { openDocument } = await import(path.join(APP, 'lib', 'open-document.mjs')), file = path.join(HOME, 'Documents', '打开 测试.rtf'); await fs.writeFile(file, '{\\rtf1 test}');
    await assert.rejects(run('open', ['-b', 'com.kingsoft.wpsoffice.mac', file])); await openDocument(file, { prefer: 'wps' });
    let names = ''; for (let i = 0; i < 20 && !/TextEdit/.test(names); i++) { await sleep(1000); names = await run('ps', ['-axo', 'comm']); } assert.match(names, /TextEdit/);
  });
  await step('代理设置读得出来', async () => { const d = await (await fetch(BASE + '/api/environment', { headers: { 'X-Coach-Token': await token() } })).json(); assert.equal(typeof d.proxy.enabled, 'boolean'); assert.equal(typeof d.proxy.bypassLocal, 'boolean'); });
  await step('设置页和功能列表（常用组的重复按钮不在列表里）', async () => { assert.equal((await fetch(BASE + '/settings.html')).status, 200); const r = await fetch(BASE + '/api/features', { headers: { 'X-Coach-Token': await token() } }); assert.equal(r.status, 200); const ids = (await r.json()).features.map(f => f.id); assert.ok(ids.includes('dataMask')); assert.ok(!ids.some(id => /^c[wep]_/.test(id))); });
}
if (failed) { await showLog(); console.log(`\n${failed} 项没通过。`); process.exit(1); }
console.log('\n全部通过。');
