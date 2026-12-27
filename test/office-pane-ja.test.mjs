// Office 侧栏的日文界面不能夹中文：侧栏脚本里这些句子都要有日文（2026-12-28 渲染整个侧栏时找到的漏网）。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';import vm from 'node:vm';
test('Office pane sentences that once stayed Chinese now have Japanese text',async()=>{
 const c={navigator:{language:'ja'},localStorage:{getItem:()=>null,setItem(){}}};c.window=c;vm.createContext(c);
 for(const f of ['i18n-ja.js','i18n-ja-extra.js'])vm.runInContext(await fs.readFile(new URL('../public/'+f,import.meta.url),'utf8'),c);
 for(const k of ['查看手动设置步骤','右边一列显示名次','清空所有页的演讲者备注','返回 / 金额列','取编号前 4 位 / 提取日期的年份'])assert.match(c.OfficeI18nJa[k]||'',/[ぁ-ん]/,k);
 const start=await fs.readFile(new URL('../public/start.js',import.meta.url),'utf8'),hint=/'(Office 版为试用版：[^']+)'/.exec(start)[1];assert.match(c.OfficeI18nJa[hint]||'',/数秒/);
 const welcome=await fs.readFile(new URL('../public/welcome.js',import.meta.url),'utf8'),first=/'(在 WPS 顶部找到[^']+)'/.exec(welcome)[1];assert.match(c.OfficeI18nJa[first]||'',/数秒/);
});
