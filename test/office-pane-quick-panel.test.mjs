// Office 侧栏里没有 WPS 侧栏的标签栏（.view-tabs）。0.17.0 里快捷面板把搜索框挪去了标签栏旁边，
// Office 侧栏于是找不到搜索框，脚本中断，Excel 的工具列表整个是空的（2026-12-28 发现）。
import test from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs/promises';
const read=f=>fs.readFile(new URL('../public/'+f,import.meta.url),'utf8');
test('the quick panel moves its search box only when the pane has tabs',async()=>{
 const code=await read('quick-panel.js'),office=await read('office/taskpane.html'),pane=await read('office/taskpane.js');
 assert.ok(!office.includes('view-tabs'),'Office 侧栏没有标签栏');
 assert.match(pane,/quick-panel\.js/,'Office 侧栏用的就是这个面板');
 const move=code.indexOf('globalSearch.append(searchInput)'),guard=code.indexOf('if(nav){');
 assert.ok(guard>0&&move>guard,'搜索框只在有标签栏时才能挪走');
 assert.ok(code.slice(guard,move).indexOf('}')<0,'挪动要写在 if(nav) 里面');
});
