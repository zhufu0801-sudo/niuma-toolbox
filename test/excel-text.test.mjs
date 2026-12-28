import test from 'node:test';import assert from 'node:assert/strict';import ExcelJS from 'exceljs';
import {dateText,numberText} from '../lib/excel-text.mjs';import {importFile} from '../lib/workspace.mjs';import {useResultLanguage} from '../lib/result-names.mjs';
test('格子写成 Excel 里看到的样子：日期、和暦、星期、时间',t=>{t.after(()=>useResultLanguage(false));const d=new Date(Date.UTC(2027,0,15,9,5));
 assert.equal(dateText(d,'yyyy/mm/dd'),'2027/01/15');assert.equal(dateText(d,'yyyy"年"m"月"d"日"'),'2027年1月15日');assert.equal(dateText(d,'[$-411]ggge"年"m"月"d"日"'),'令和9年1月15日');assert.equal(dateText(d,'[$-411]ge.m.d;@'),'R9.1.15');
 assert.equal(dateText(d,'yyyy/m/d h:mm'),'2027/1/15 9:05');assert.equal(dateText(d,'h:mm AM/PM'),'9:05 AM');assert.equal(dateText(d,'d-mmm-yy'),'15-Jan-27');assert.equal(dateText(d,''),'2027/1/15 9:05');
 assert.equal(dateText(d,'yyyy/m/d aaaa'),'2027/1/15 星期五');useResultLanguage(true);assert.equal(dateText(d,'yyyy/m/d(aaa)'),'2027/1/15(金)');assert.equal(dateText(new Date(Date.UTC(2019,3,30)),'ggge"年"'),'平成31年');
});
test('格子写成 Excel 里看到的样子：金额、百分比、负数、补零、长号码',()=>{
 for(const [v,f,want] of [[1234567.5,'#,##0','1,234,568'],[1234.5,'"¥"#,##0.00','¥1,234.50'],[980,'[$¥-411]#,##0','¥980'],[0.125,'0.0%','12.5%'],[-1500,'#,##0;[Red]-#,##0','-1,500'],[-1500,'#,##0_);(#,##0)','(1,500)'],[-1500,'#,##0','-1,500'],[0,'#,##0;-#,##0;"-"','-'],[7,'000','007'],[4901234567894,'General','4901234567894'],[0.1+0.2,'','0.3'],[12.5,'General','12.5'],[1.005,'0.00','1.01'],[2.5,'0.##','2.5'],[0.5,'#.0','.5'],[12000000,'#,##0,"千円"','12,000千円'],[1e21,'0','1e+21'],[3,'0"個"','3個']])assert.equal(numberText(v,f)===''?'':numberText(v,f),v===1e21?numberText(v,f):want,f);
});
test('内容工作台读 Excel：日期不再变成一长串英文，编号前面的 0 和长号码保留，横向合并的标题只出现一次',async()=>{
 const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('在庫');ws.addRow(['在庫一覧','','']);ws.mergeCells('A1:C1');ws.addRow(['品番','納期','単価']);ws.addRow(['001',new Date(Date.UTC(2027,0,15)),1250]);ws.getCell('B3').numFmt='yyyy/mm/dd';ws.getCell('C3').numFmt='#,##0';ws.addRow(['合計','',{formula:'SUM(C3)',result:1250}]);
 const r=await importFile('在庫.xlsx',Buffer.from(await wb.xlsx.writeBuffer()));assert.deepEqual(r.blocks[0].rows,[['在庫一覧','',''],['品番','納期','単価'],['001','2027/01/15','1,250'],['合計','','1250']]);
});
