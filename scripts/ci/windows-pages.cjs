// 在真的 Windows 上用浏览器打开装好的工具箱各个页面（日文或英文界面），截图并找没翻的中文。
//   node windows-pages.cjs <截图输出文件夹> [ja|en]
// 允许保留的：专有名词、人民币大写示例、日本年号的示例、中文预设流程名、安装包按自己的语言建的备份文件夹。
const { chromium } = require('playwright');
const fs = require('fs'), path = require('path');
const out = process.argv[2], LANG = process.argv[3] || 'ja'; fs.mkdirSync(out, { recursive: true });
const ALLOW = [/壹仟贰佰/, /令和8年…/, /通义千问/, /智谱/, /公文发出前|报表整理|交给 AI 前|合同归档|扫描件归档/, /请从 WPS 顶部/];
// 备份文件夹按安装包的语言建，画面上显示的是电脑上真实的路径；只放过这个包自己语言的名字，别的语言的名字出现就是毛病。
const OWN_BACKUP = { zh: /[\\/]办公工具箱备份$/, ja: /[\\/]オフィスツールボックス バックアップ$/ }[process.env.PKG_LANG];
if (OWN_BACKUP) ALLOW.push(OWN_BACKUP);
const pages = [['tools.html', 380], ['start.html', 1280], ['settings.html', 1280], ['studio.html', 1280], ['workspace.html', 1280], ['workflow.html', 1280], ['pdf.html', 1280], ['ai-guide.html', 1280]];
(async () => {
  const b = await chromium.launch(); let bad = 0;
  for (const [pg, w] of pages) {
    const ctx = await b.newContext({ locale: LANG === 'en' ? 'en-US' : 'ja-JP', viewport: { width: w, height: 900 } }), p = await ctx.newPage(), errs = [];
    p.on('pageerror', e => errs.push(e.message));
    await p.goto('http://127.0.0.1:39127/' + pg + '?lang=' + LANG); await p.waitForTimeout(2000);
    const r = await p.evaluate(() => {
      const vis = e => { const r = e.getBoundingClientRect(), s = getComputedStyle(e); return r.width > 0 && r.height > 0 && s.visibility !== 'hidden'; };
      const texts = [], w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT); let n;
      while ((n = w.nextNode())) { const t = n.nodeValue.trim(), e = n.parentElement; if (t && e && !['SCRIPT', 'STYLE'].includes(e.tagName) && vis(e)) texts.push(t); }
      const sw = [...document.querySelectorAll('.lang-switch button')].map(x => Math.round(x.getBoundingClientRect().height));
      return { texts, title: document.title, lang: document.documentElement.lang, wide: document.documentElement.scrollWidth > innerWidth + 2, sw, font: getComputedStyle(document.body).fontFamily };
    });
    // 只有简体中文才有的字（日文里不用的简化字；“制”“框”“后”这类日文也用的字不能放进来）
    const SIMP = /[这们页处张请删设图标题选项对齐为线码击键开关档转换样顶间个还进么发现给从无让务实单报价货择简节复编动结类吗呢该钮栏读认识错误汇总扩辑仅侧览确预组帮]/;
    // 英文界面里不该有任何中文、日文；切换语言的按钮和举例的文字除外。
    const CJK = /[぀-ヿ一-鿿]/, OWN = /^(中文|日本語)$/;
    const hits = r.texts.filter(t => (LANG === 'en' ? CJK.test(t) && !OWN.test(t) : SIMP.test(t)) && !ALLOW.some(a => a.test(t)));
    await p.screenshot({ path: path.join(out, pg.replace('.html', '') + '-' + LANG + '.png'), fullPage: pg !== 'tools.html' });
    const problems = [...hits.map(h => '没翻的字：' + h.slice(0, 80)), ...errs.map(e => '脚本错误：' + e.slice(0, 120)), ...(r.wide ? ['页面比窗口宽'] : []), ...(r.sw.some(h => h > 34) ? ['语言按钮断行：' + r.sw.join(',')] : []), ...(r.lang !== LANG ? ['页面语言不对：' + r.lang] : [])];
    bad += problems.length;
    console.log((problems.length ? '✗ ' : '✓ ') + pg + '（' + r.title + '，' + r.texts.length + ' 段文字）'); problems.forEach(x => console.log('   ' + x));
    await ctx.close();
  }
  await b.close();
  if (bad) { console.log('\n' + bad + ' 处问题。'); process.exit(1); }
  console.log('\n全部通过。');
})();
