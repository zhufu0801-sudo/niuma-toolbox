// 编的英文周报：有批注、有表格，日期故意写得不一样。
import fs from 'node:fs/promises';
import {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,HeadingLevel,CommentRangeStart,CommentRangeEnd,CommentReference,WidthType} from 'docx';
const p=t=>new Paragraph(t),cell=t=>new TableCell({children:[p(t)],width:{size:2300,type:WidthType.DXA}}),row=(...c)=>new TableRow({children:c.map(cell)});
const note=(t)=>[new CommentRangeStart(0),new TextRun(t),new CommentRangeEnd(0),new TextRun({children:[new CommentReference(0)]})];
const d=new Document({comments:{children:[{id:0,author:'Lab',date:new Date('2026-12-21'),children:[p('Please check.')]}]},sections:[{children:[
 new Paragraph({text:'Weekly Report: Line 3 Maintenance',heading:HeadingLevel.TITLE}),new Paragraph({text:'1. Summary',heading:HeadingLevel.HEADING_1}),
 new Paragraph({children:[new TextRun('The pump on '),...note('line 3'),new TextRun(' was replaced on 2026/12/21.  Vibration dropped from 7.1 mm/s to 2.3 mm/s .')]}),
 p(''),p('We will check it again on 2027-01-08 ,and send the results to the customer.'),
 new Paragraph({text:'2. Open issues',heading:HeadingLevel.HEADING_1}),p('Spare bearing (part 001) is out of stock.'),p('The the alarm log needs a second look.'),
 new Table({rows:[row('Part','Name','Qty','Due'),row('001','Bearing','4','2027/01/08'),row('002','Belt','10','2027/01/09')],columnWidths:[2300,2300,2300,2300]}),
 new Paragraph({text:'3. Next steps',heading:HeadingLevel.HEADING_1}),p('Mr. Smith will confirm the delivery date with the supplier.')]}]});
await fs.writeFile('/tmp/lab/weekly.docx',await Packer.toBuffer(d));
