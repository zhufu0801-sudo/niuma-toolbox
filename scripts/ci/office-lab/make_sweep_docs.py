# 试验用：把 Office 版每个工具都点一遍时用的三份文件，内容全是编的。python3 scripts/ci/office-lab/make_sweep_docs.py
import datetime, io, os
from docx import Document
from docx.enum.text import WD_BREAK, WD_LINE_SPACING
from docx.shared import Cm, Pt
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Cm as PCm, Pt as PPt
here = os.path.dirname(os.path.abspath(__file__))
def picture(w, h, color):
    im = Image.new('RGB', (w, h), color); d = ImageDraw.Draw(im); d.rectangle([w // 8, h // 8, w * 7 // 8, h * 7 // 8], outline='white', width=6); d.line([0, h, w, 0], fill='white', width=4)
    b = io.BytesIO(); im.save(b, 'PNG'); b.seek(0); return b

d = Document(); d.core_properties.author = '采购科 李四'; d.core_properties.title = ''
TEXT = ['关于更新数控设备的报告', '一、现状', '本厂现有CNC设备12台，其中3台使用超过15年，Q3停机合计86小时。', '', '',
        '1、停机原因：主轴过热5次，换刀故障3次。', '（二）处理办法：每周检查一次主轴温度，并记录在表里。', '下列哪一项不是停机原因？', 'A. 过热 B. 断电 C. 换刀 D. 漏油',
        '请各部门按装新的防护罩，帐户信息已经已经确认,谢谢配合。', '設備は毎週点検します。異常があれば連絡してください。', '品名,数量,单价', '轴承座,40,85', '联轴器,12,260',
        'https://example.com/reports/2026/equipment-renewal-plan-for-the-machining-center-line-number-3.html']
for i, t in enumerate(TEXT):
    p = d.add_paragraph(t)
    if p.runs: p.runs[0].font.size = Pt(12)
    if i == 5: p.paragraph_format.page_break_before = False; p.paragraph_format.keep_with_next = True; p.paragraph_format.keep_together = True
    if i == 6: p.paragraph_format.keep_with_next = True
for w, h, cm, c in [(400, 300, 5, '#1F4E79'), (1200, 500, 21, '#9C5700')]:
    p = d.add_paragraph(); p.add_run().add_picture(picture(w, h, c), width=Cm(cm)); p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY; p.paragraph_format.line_spacing = Pt(18)
t = d.add_table(rows=0, cols=4)
for r in [['设备', '数量', '单价(万元)', '小计(万元)'], ['立式加工中心', '2', '48.6', '97.2'], ['刀库', '2', '6.8', '13.6'], ['安装调试', '1', '3.5', '3.5']]:
    c = t.add_row().cells
    for i, v in enumerate(r): c[i].text = v
d.add_paragraph('以上妥否，请批示。')
d.add_paragraph().add_run().add_break(WD_BREAK.PAGE); d.add_paragraph(''); d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
d.add_paragraph('附件：设备报价单')
d.save(os.path.join(here, 'sweep.docx'))

wb = Workbook(); ws = wb.active; ws.title = '订单'
for r in [['订单号', '客户', '品名', '数量', '单价', '金额'], ['A-1001', '东方机械', '轴承座', 40, 85, 3400], ['A-1002', '华星精工', '联轴器', 12, 260, 3120],
          ['A-1003', '三和工业', '导轨', 6, 1480, 8880], ['A-1002', '华星精工', '联轴器', 12, 260, 3120], ['A-1004', '东方机械', '丝杠', 4, 2350, 9400],
          ['A-1005', '新和贸易', '轴承座', 25, 85, 2125], ['A-1006', '华星精工', '密封圈', 300, 3.2, 960]]: ws.append(r)
s = wb.create_sheet('人员')  # A 姓名 | B 空 | C 身份证 | D 空 | E 手机 | F 空 | G 日文电话簿片假名 | H 日期 | I 空 | J 和历 | K 空 | L 邮编 | M 空 | N 文字数字 | O 带单位 | P 空 | Q 混合文字 | R 空 | S 金额 | T 空 | U 到期 | V 进度 | W 住所 | X 空
rows = [['姓名', '', '身份证号', '', '手机号', '', 'フリガナ', '入职日期', '', '和暦', '', '邮编', '', '数字文本', '重量', '', '备注', '', '金额', '', '到期日', '进度', '地址', ''],
        ['张三', '', '11010519491231002X', '', '13800000001', '', 'ﾔﾏﾀﾞ ﾀﾛｳ', datetime.date(2019, 4, 1), '', '令和元年5月1日', '', '1000001', '', '1,234', '12kg', '', '轴承6204（进口）x2', '', 1234.5, '', datetime.date(2026, 12, 1), 0.25, '東京都千代田区千代田', ''],
        ['欧阳小明', '', '110105194912310021', '', '1380000000', '', 'ｽｽﾞｷ ﾊﾅｺ', datetime.date(2021, 10, 15), '', '平成31年4月30日', '', '530-0001', '', '００１２', '3.5公斤', '', 'M8螺栓 100个', '', 10000, '', datetime.date(2027, 1, 10), 0.8, '大阪府大阪市北区梅田', ''],
        ['李四', '', '', '', '02012345678', '', 'ABC１２３', datetime.date(2024, 1, 9), '', '昭和64年1月7日', '', '100001', '', '2026/12/1', '8kg', '', '无', '', 0.05, '', datetime.date(2027, 6, 30), 1, '北海道札幌市中央区北一条西', '']]
for r in rows: s.append(r)
for r in range(2, 5):
    for c in 'EL': s[f'{c}{r}'].number_format = '@'
k = wb.create_sheet('考勤'); k.append(['姓名', '12/1', '12/2', '12/3', '12/4'])
for r in [['张三', '√', '√', '休', '√'], ['李四', '√', '迟', '√', '休'], ['王五', '√', '√', '√', '√']]: k.append(r)
m = wb.create_sheet('杂项')  # A 部门(合并) B 名称 C 数量 | E-F 对照 1 | H-I 对照 2 | K 一列记录 | M 多个内容 | O 公式
for r in [['部门', '名称', '数量'], ['一车间', '车床', 3], [None, '铣床', 2], ['二车间', None, 5], [None, '磨床', 1], ['', '', ''], ['三车间', '钻床', 4]]: m.append(r)
m.merge_cells('A2:A3'); m.merge_cells('A4:A5')
for i, (a, b, c, e) in enumerate([('轴承', 10, '轴承', 10), ('导轨', 6, '导轨', 8), ('丝杠', 4, '丝杠', 4)], 1): m[f'E{i}'] = a; m[f'F{i}'] = b; m[f'H{i}'] = c; m[f'I{i}'] = e
for i, v in enumerate(['张三', '13800000001', '北京', '李四', '13800000002', '上海', '王五', '13800000003'], 1): m[f'K{i}'] = v
for i, v in enumerate(['标签', '红、蓝、绿', '黑', '白/灰'], 1): m[f'M{i}'] = v
for i, v in enumerate(['=C2/0', '=C3*2', '=VLOOKUP("无",B1:C7,2,FALSE)'], 1): m[f'O{i}'] = v
m['Q1'] = ' 车床 '; m['Q2'] = '铣\u200b床'; m['Q3'] = '\ufeff磨床'
m['C2'].fill = m['C3'].fill = PatternFill('solid', fgColor='FFFF00'); m['C4'].fill = PatternFill('solid', fgColor='92D050')
for i in range(1, 13): m[f'S{i}'] = '编号' if i == 1 else i - 1; m[f'T{i}'] = '品名' if i == 1 else f'零件{i - 1}'
o = wb.create_sheet('订单2'); o.append(['订单号', '客户', '品名', '数量', '单价', '金额']); o.append(['B-2001', '北方重工', '齿轮', 8, 420, 3360])
wb.properties.creator = '仓库 王五'; wb.save(os.path.join(here, 'sweep.xlsx'))

pr = Presentation(); pr.core_properties.author = '生产科'
for i, (title, body) in enumerate([('三季度生产情况', '产量完成计划的 96%\n不良率 1.8%，比二季度低 0.4%'), ('停机原因', '主轴过热 5 次\n换刀故障 3 次'), ('四季度安排', '更换 2 台旧设备\n每周检查一次主轴温度')]):
    sl = pr.slides.add_slide(pr.slide_layouts[1]); sl.shapes.title.text = title; sl.placeholders[1].text = body
    sl.shapes.title.text_frame.paragraphs[0].runs[0].font.size = PPt([44, 32, 28][i]); sl.shapes.title.text_frame.paragraphs[0].runs[0].font.name = ['SimHei', 'KaiTi', 'Meiryo'][i]
    sl.notes_slide.notes_text_frame.text = '讲的时候先说结论。'
sl = pr.slides[1]; sl.shapes.add_picture(picture(600, 400, '#1F4E79'), PCm(3), PCm(9), width=PCm(8)); sl.shapes.add_picture(picture(500, 500, '#9C5700'), PCm(13), PCm(10), width=PCm(5))
pr.save(os.path.join(here, 'sweep.pptx'))
print('ok')
