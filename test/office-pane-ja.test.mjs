// Office 侧栏的日文界面不能夹中文：侧栏脚本里这些句子都要有日文（2026-12-28 渲染整个侧栏、再从源代码逐句核对时找到的漏网）。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import vm from 'node:vm';
const read=f=>fs.readFile(new URL('../public/'+f,import.meta.url),'utf8');
async function japanese(){
 const c={navigator:{language:'ja',languages:['ja']},localStorage:{getItem:()=>null,setItem(){}},location:{search:'?lang=ja'},URLSearchParams,setTimeout(){},setInterval(){},addEventListener(){}};c.window=c;vm.createContext(c);
 for(const f of ['i18n-ja.js','i18n-ja-extra.js','i18n.js'])vm.runInContext(await read(f),c);
 const own=(await read('office/taskpane.js')).split('\n').find(x=>/^\s*var JA=/.test(x));vm.runInContext(own.replace(/^\s*var JA=/,'window.OWN='),c);c.OfficeI18n.extend(c.OWN);
 return c;
}
// 日文 Windows 的字符集（Shift_JIS）里没有的汉字＝简体字，出现就是没翻。
const kanji=new Set();{const d=new TextDecoder('shift_jis');for(let a=0x81;a<=0xfc;a++)for(let b=0x40;b<=0xfc;b++){const x=d.decode(new Uint8Array([a,b]));if(x.length===1)kanji.add(x);}}
// “仿宋”是字体名，日文里也这样写。
const simplified=s=>[...s.replace(/仿宋/g,'')].filter(ch=>/[一-鿿]/.test(ch)&&!kanji.has(ch)).join('');
test('Office pane sentences that once stayed Chinese now have Japanese text',async()=>{
 const c=await japanese();
 for(const k of ['查看手动设置步骤','右边一列显示名次','清空所有页的演讲者备注','返回 / 金额列','取编号前 4 位 / 提取日期的年份'])assert.match(c.OfficeI18nJa[k]||'',/[ぁ-ん]/,k);
 const start=await read('start.js'),hint=/'(Office 版为试用版：[^']+)'/.exec(start)[1];assert.match(c.OfficeI18nJa[hint]||'',/数秒/);
 const welcome=await read('welcome.js'),first=/'(在 WPS 顶部找到[^']+)'/.exec(welcome)[1];assert.match(c.OfficeI18nJa[first]||'',/数秒/);
});
// 每个工具实际会拼出来的整句（数字、文件名是编的）。
const MESSAGES=[
  ['已把 1 段设为一级标题。',['1']],['已把 3 段设为二级标题。',['3']],['已把 1 段设为正文。',['1']],
  ['已把 2 张嵌入型图片统一为第一张的宽度（约 5.0 厘米），高度按各自比例变化，不会变形。',['2','5.0']],
  ['这个功能出错了，没有做完。请按 Ctrl+Z 检查文档；如果每次都这样，请更新工具箱。',['Ctrl+Z']],
  ['所选内容跨了两节以上，请只选一节里的内容。',[]],['这一节已经是横向，没有修改。',[]],['所选内容已单独成节，已改为横向。',[]],
  ['已把所选内容放进单独的一节并改为横向（插入了 2 个分节符）。页眉页脚沿用前一节；需要不同的页眉时，在页眉里取消“同前节”。',['2']],
  ['已按周围正文设置字体“游明朝”、12 号。',['游明朝','12']],['已按周围正文设置 12 号字。',['12']],
  ['整理出 2 节：“現状”、“点検の方法：毎週確認する”。\n1 个标题下面没有内容，已跳过。\n\n将生成新的 PPT 并打开（标题：設備更新の報告），原文档不变。是否继续？',['現状','点検の方法：毎週確認する','設備更新の報告']],
  ['将把 5 个空白单元格填成同列上方最近的内容（每列顶端的 2 个空白没有上一格，会跳过）。\n请先确认空白确实表示“同上”，而不是缺失或 0。是否执行？',['5','2','0']],
  ['已统一当前页 3 个文字框为“游ゴシック”，正文统一为 18 号，标题保持原有大小。',['3','游ゴシック','18']],
  ['小于 9 磅的段落：4。\nOffice 插件无法可靠读取实际分页，请在打印预览核对空白页、表格断行和页边距。',['9','4']],
  ['已美化 2 张表格：全框线、表头加粗加底色并在每页重复、内容上下居中、宽度适应页面。之后插图不撑宽请在“表格属性 → 选项”里取消“自动重调尺寸以适应内容”。',['2']],
  ['聚光灯已打开：当前行和列会跟着选中的单元格移动（需要保持侧栏打开）。再点一次关闭并清除高亮。',[]],
  ['将改名 3 个工作表，例如：4月 → 04月。是否执行？',['3','4月 → 04月']],
  ['将把公式写入 D2，其中 1 个单元格已有内容，会被覆盖。是否继续？',['D2','1']],
  ['已备份到：C:\\data\\見積 7月.xlsx\n备份的是最近一次保存的内容；有未保存的修改时，请先按 Ctrl+S 再备份。',['C:\\data\\見積 7月.xlsx','Ctrl+S']],
  ['AI 正在处理，已等待 12 秒，可以点“取消”。',['12']],
  ['将把第 2 页的 3 张图片 / 图表按原比例排整齐（大小协调、间距一致）。是否执行？',['2','3']],
  ['已排好第 2 页的 3 张图片 / 图表（左边文字、右边图片，1 行 × 3 列）。',['2','3']],
  ['已排好第 2 页的 4 张图片 / 图表（2 行 × 2 列）。',['2','4']],
  ['这一页放不下，请减少图片。',[]],
  ['将以第 1 页的标题为准（Meiryo、44 磅），统一其余 2 页标题的位置、大小、字体、颜色和对齐。封面和节标题页不动。是否执行？',['Meiryo','44']],
  ['已统一 3 页的标题（位置、字号、字体、颜色、对齐），以第 1 页为准。',['3','1']],
  ['有标题占位符的内容页不到两页。用文本框写的标题认不出来：请在“版式”里换成带标题的版式。',[]],
  ['只有一页，不需要统一。',[]],
  ['请先点一下要排版的那一页。',[]],
  ['将使用 サービスA。选中的文字会发送给该服务商；身份证号、手机号等会先自动隐藏。',['サービスA']],
 ['全部 8 页共 21 个文字框，用了 3 种字体：MS ゴシック ×4。\n将全部统一为“メイリオ”，字号和颜色不变（表格和组合里的文字 PowerPoint 插件改不到）。是否执行？',['8','21','メイリオ']],
 ['将修改 6 个单元格：英文字母和数字改成半角，半角片假名改成全角。\n例：ＡＢＣ１ → ABC1\n是否执行？',['6','ABC1']],
 ['将统一 4 个邮编，并设为文本格式。\n例：1000001 → 100-0001\n是否执行？',['4','100-0001']],
 ['已统一邮编 4 个单元格（可按 Ctrl+Z 撤销）。',['4']],
 ['已统一邮编 4 个单元格。',['4']],
 ['将删除 2 个整行都空的行，下面的行上移。\n不满意可以按 Ctrl+Z 撤销。\n是否执行？',['2','Ctrl+Z']],
 ['已替换 3 个单元格（可按 Ctrl+Z 撤销）。',['3']],['已替换 3 个单元格。Excel 的撤销不能还原这一步。',['3','Excel']],['已替换 3 个单元格。WPS 表格的撤销不能还原这一步。',['3','WPS']],
 ['将用结果覆盖选中的 3 个单元格。Excel 的撤销不能还原这一步。是否继续？',['3','Excel']],['将用结果覆盖选中的 3 个单元格。WPS 表格的撤销不能还原这一步。是否继续？',['3','WPS']],
 ['已美化 2 张表格：全框线、表头加粗加底色并在每页重复、内容上下居中、宽度适应页面。其中 1 张有些框线没画上，请选中表格再点“边框 → 所有框线”。之后插图不撑宽请在“表格属性 → 选项”里取消“自动重调尺寸以适应内容”。',['2','1']],
 ['将执行“清理空格”，修改当前文档或选区。不满意可以按 Ctrl+Z 撤销。是否继续？',['Ctrl+Z']],
 ['已在右侧写入 9 个读音公式。只有用日文输入法输入的文字才有读音信息。',['9']],
 ['将按国家标准 GB/T 9704-2012 排版整篇文档：页边距上 37 / 下 35 / 左 28 / 右 26 毫米，正文三号仿宋、每页 22 行，标题和各级小标题换成规定字体。Word 版不会自动加页码。可以按 Ctrl+Z 撤销。是否执行？',['GB/T 9704-2012']],
 ['已清除 7 个正文段落里的“段前分页 / 与下段同页 / 段中不分页”设置。标题的设置保留。',['7']],
 ['已关闭 7 个段落的“允许西文在单词中间换行”。',['7']],
 ['已把 2 个图片段落的固定行距改成单倍行距（不再只显示一条）。浮动图片请右键 →“环绕方式 → 嵌入型”，Word 版加载项不能直接修改。',['2']],
 ['已加粗 5 处行内标题（到冒号为止，后面的正文不变）。',['5']],
 ['已生成 6 页 PPT 并打开。\n想换样式或改内容：打开“PPT 版式工作室”，大纲已经填好。',['6']],
 ['两块区域大小不同，按第一列的值对照：只在第一块里有 2 行，只在第二块里有 3 行，同一项目内容不同 4 行。\n将把这些行填色标出。\nExcel 的撤销不能还原加载项写入的内容，重要文件请先“备份当前文件”。\n是否标出？',['2','3','4']]
];
test('Whole messages read as Japanese, with numbers and names kept',async()=>{
 const {OfficeI18n:I}=await japanese();
 for(const [zh,keep] of MESSAGES){const ja=I.t(zh);assert.equal(simplified(ja),'',ja);assert.match(ja,/[ぁ-ん]/);for(const k of keep)assert.ok(ja.includes(k),ja+' ← '+k);assert.equal(I.t(ja),ja,'已经是日文的句子再翻一次不能变');}
});
test('Every Chinese piece in the Office pane scripts has a Japanese counterpart',async()=>{
 const c=await japanese(),known=Object.keys(c.OfficeI18nJa).concat(c.OfficeI18nJaRules.map(r=>r[0].source.replace(/\\([^dsSwn])/g,'$1').replace(/\\n/g,'\n')),MESSAGES.map(m=>m[0])).join('\u0001');
 const names=new Set(['方正小标宋简体','仿宋_GB2312','仿宋','楷体_GB2312','黑体']);// 字体名原样使用
 const missing=[];
 for(const f of ['taskpane.js','office-tools.js','office-print.js','office-docplus.js','office-sheetplus.js','office-shim.js']){
  const code=(await read('office/'+f)).replace(/^\s*\/\/.*$/gm,'').replace(/^\s*var JA=.*$/m,'');
  for(const m of code.matchAll(/'((?:[^'\\\n]|\\.)*)'/g)){const s=m[1].replace(/\\n/g,'\n').replace(/\\(.)/g,'$1').trim();
   if(simplified(s)&&!/[ぁ-んァ-ヶ]/.test(s)&&!names.has(s)&&!known.includes(s))missing.push(f+'：'+s);}
 }
 assert.deepEqual(missing,[]);
});
