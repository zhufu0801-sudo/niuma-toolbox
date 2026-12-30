// 工具做完后的提示：英文、日文界面里不能夹着没翻的中文（2026-12-30 逐个工具对照时发现过几十句）。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs';import vm from 'node:vm';
const load=(lang,platform='Win32')=>{const c={navigator:{language:lang,languages:[lang],platform},location:{search:'?lang='+lang},localStorage:{getItem:()=>null,setItem(){}},addEventListener(){},setTimeout(){},URLSearchParams,console};c.window=c;vm.createContext(c);for(const f of ['i18n-ja.js','i18n-ja-extra.js','i18n-en.js','i18n.js'])vm.runInContext(fs.readFileSync(new URL('../public/'+f,import.meta.url),'utf8'),c);return c.OfficeI18n;};
const M=(i,s)=>s.replace(/\{\{(.*?)\}\}/g,(_,x)=>i.mark(x)),bare=s=>s.replace(/“[^”]*”|「[^」]*」/g,'');
// 日文里不会出现的简体字，出现就是漏翻。
const SIMPLIFIED=/[们这为说过还样对没进现发让给块删页张动单写选时会请图订标题复]/;
const SAY=[
 '已替换当前选区中的 2 处文字。\n有 1 处因为文字里有域或隐藏内容，位置对不上，没有改，请手动看一下。',
 'Wed, Dec 30, 2026 是工作日。\n填“结束日期”可以算两天之间有几个工作日；填“天数”可以算几个工作日以后是哪天。',
 '体检完成（选区 A1:D4），发现 2 类问题：\n● 有循环引用（A1）：公式直接或间接引用了自己，结果不可靠。\n● 计算方式是“手动”：改了数字公式不更新。到“公式 → 计算选项”改为“自动”。\n体检只查看，没有修改任何内容。',
 '已设为内容模块：4 行 × 4 列表格：{{AB-1}}。可在模块栏插入其他文档。',
 '把卡片“4 行 × 4 列表格：{{AB-1}}”插入当前表格文档？原内容不会被删除。',
 '将“2 行 × 2 列表格：{{AB-1}}”作为联动内容插入？以后在目标点击“更新联动内容”。\n会添加定位标记，请保存来源和目标文档以便下次继续使用。',
 '更新“{{AB-1}}”的这处联动内容？\n仅替换已定位且未被手动改动的内容，文档其他内容保留。',
 '打印检查：第 1 个表格允许跨页断行。\n第 2 个表格允许跨页断行。',
 '有 2 张图片的长宽比和身份证不符（应约为 1.59:1）。请先裁剪多余背景，再执行。',
 '已调整 1 张图片：按比例缩放到所在单元格内并居中。',
 '已把 3 张超出版心的图片缩到 14.6 厘米宽，比例不变。表格里的图片还受列宽限制，请另外检查。',
 '合计：23.5（3 个单元格，单位不统一：kg、g）。结果没有写进表格，需要的话请手动填写。',
 '将改名 2 个工作表，例如：Sheet1 → A；Sheet2 → B。是否执行？',
 '已在新工作表“{{Sum}}”里按月汇总 12 笔，共 3 个期间；3 行日期看不懂，没算进去。原表不变。',
 '当前 WPS 不支持联动名称。','模板不存在，请刷新后重试。','快捷键重复，请换一个组合。','请填写制作内容。','单条要点超过 500 字，请拆成多行。','流程不存在或仍在运行。'];
test('英文界面的提示没有夹着中文',()=>{const i=load('en');for(const s of SAY){const o=i.t(M(i,s));assert.doesNotMatch(bare(o),/[一-鿿]/,s+' → '+o);}});
test('日文界面的提示没有夹着中文',()=>{const i=load('ja');for(const s of SAY){const o=i.t(M(i,s));assert.doesNotMatch(o,SIMPLIFIED,s+' → '+o);assert.match(o,/[ぁ-んァ-ヶ]/,s+' → '+o);}});
test('用户自己的内容原样保留',()=>{const en=load('en');assert.match(en.t(M(en,'将按“{{姓名}}”拆成 3 张新工作表：{{张三}}、{{备注}}。原表不变。是否执行？')),/“姓名”.*张三, 备注/);
 assert.match(en.t('将按标题拆成 1 个文档：\n01-前言.docx\n保存到：C:\\out\n原文档不改。是否开始？'),/\n01-前言\.docx\n/);});
test('引号里用户的标题不会被拆开换词',()=>{const o=load('en').t('整理出 2 节：“现状”、“处理办法：每周检查一次主轴温度，并记录在表里。”。\n1 个标题下面没有内容，已跳过。\n\n将生成新的 PPT 并打开（标题：关于更新设备的报告），原文档不变。是否继续？');assert.match(o,/“处理办法：每周检查一次主轴温度，并记录在表里。”/);assert.match(o,/^2 sections found: “现状”/);assert.match(o,/no content: 1\./);assert.doesNotMatch(bare(o).replace('关于更新设备的报告',''),/[一-鿿]/,o);});
test('Mac 上不提 Windows 才有的菜单',()=>{for(const lang of ['zh','ja','en']){const i=load(lang,'MacIntel');for(const s of ['Excel 的插件接口不能直接导出 PDF。请用「文件 → 导出 → 创建 PDF/XPS」，文件名里加上日期，不会覆盖原文件。','Office 版请用 Excel 自带的：「数据 → 获取数据 → 来自文件 → 从文件夹」，选文件夹后点“合并”。WPS 版能直接选文件合并。','PowerPoint 插件不能删除备注。手动做法：“文件 → 信息 → 检查问题 → 检查文档”，勾选“演示文稿备注”，检查后点“全部删除”（建议先另存一份）。']){const o=i.t(s);assert.doesNotMatch(o,/XPS|从文件夹|From Folder|フォルダーから|检查问题|Check for Issues|問題のチェック/,lang+' '+o);}}});
