// 在真的 Windows 上用浏览器打开装好的工具箱各个页面（日文界面），截图并找只有中文才有的字。
//   node windows-pages.cjs <截图输出文件夹>
// 允许保留的：专有名词、人民币大写示例、中文预设流程名、备份文件夹名。
const { chromium } = require('playwright');
const fs = require('fs'), path = require('path');
const out = process.argv[2]; fs.mkdirSync(out, { recursive: true });
const ALLOW = [/壹仟贰佰/, /通义千问/, /智谱/, /办公工具箱备份/, /公文发出前|报表整理|交给 AI 前|合同归档|扫描件归档/, /请从 WPS 顶部/];
const pages = [['tools.html', 380], ['start.html', 1280], ['settings.html', 1280], ['studio.html', 1280], ['workspace.html', 1280], ['workflow.html', 1280], ['pdf.html', 1280], ['ai-guide.html', 1280]];
(async () => {
  const b = await chromium.launch(); let bad = 0;
  for (const [pg, w] of pages) {
    const ctx = await b.newContext({ locale: 'ja-JP', viewport: { width: w, height: 900 } }), p = await ctx.newPage(), errs = [];
    p.on('pageerror', e => errs.push(e.message));
    await p.goto('http://127.0.0.1:39127/' + pg + '?lang=ja'); await p.waitForTimeout(2000);
    const r = await p.evaluate(() => {
      const vis = e => { const r = e.getBoundingClientRect(), s = getComputedStyle(e); return r.width > 0 && r.height > 0 && s.visibility !== 'hidden'; };
      const texts = [], w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT); let n;
      while ((n = w.nextNode())) { const t = n.nodeValue.trim(), e = n.parentElement; if (t && e && !['SCRIPT', 'STYLE'].includes(e.tagName) && vis(e)) texts.push(t); }
      const sw = [...document.querySelectorAll('.lang-switch button')].map(x => Math.round(x.getBoundingClientRect().height));
      return { texts, title: document.title, lang: document.documentElement.lang, wide: document.documentElement.scrollWidth > innerWidth + 2, sw, font: getComputedStyle(document.body).fontFamily };
    });
    // 只有简体中文才有的字（日文里不用的简化字；“制”“框”“后”这类日文也用的字不能放进来）
    const SIMP = /[这们页处张请删设图标题选项对齐为线码击键开关档转换样顶间个还进么发现给从无让务实单报价货择简节复编动结类吗呢该钮栏读认识错误汇总扩辑仅侧览确预组帮]/;
    const hits = r.texts.filter(t => SIMP.test(t) && !ALLOW.some(a => a.test(t)));
    await p.screenshot({ path: path.join(out, pg.replace('.html', '') + '-ja.png'), fullPage: pg !== 'tools.html' });
    const problems = [...hits.map(h => '中文残留：' + h.slice(0, 80)), ...errs.map(e => '脚本错误：' + e.slice(0, 120)), ...(r.wide ? ['页面比窗口宽'] : []), ...(r.sw.some(h => h > 34) ? ['语言按钮断行：' + r.sw.join(',')] : []), ...(r.lang !== 'ja' ? ['页面语言不是日语：' + r.lang] : [])];
    bad += problems.length;
    console.log((problems.length ? '✗ ' : '✓ ') + pg + '（' + r.title + '，' + r.texts.length + ' 段文字）'); problems.forEach(x => console.log('   ' + x));
    await ctx.close();
  }
  await b.close();
  if (bad) { console.log('\n' + bad + ' 处问题。'); process.exit(1); }
  console.log('\n全部通过。');
})();
