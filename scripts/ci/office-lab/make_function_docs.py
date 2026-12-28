# 试验用的三份文件：像真的办公文件，内容全是编的。python3 scripts/ci/office-lab/make_function_docs.py
import datetime, os
from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Pt as PPt
here = os.path.dirname(os.path.abspath(__file__))
d = Document(); d.core_properties.author = 'lab'
for t in ['关于采购CNC加工中心的请示', '一、采购背景', '本厂现有CNC设备12台,其中3台使用超过15年,近半年停机合计86小时,影响了Q3的交货。',
          '二、方案与费用', '拟从供应商甲采购2台立式加工中心,含税单价48.6万元,交货期90天,质保24个月。', '三、付款方式',
          '合同签订后付30%,到货验收后付60%,质保期满付10%。']:
    p = d.add_paragraph(t); p.runs[0].font.size = Pt(12)
rows = [['设备', '数量', '单价(万元)', '小计(万元)'], ['立式加工中心', '2', '48.6', '97.2'], ['刀库', '2', '6.8', '13.6'], ['安装调试', '1', '3.5', '3.5']]
t = d.add_table(rows=0, cols=4)
for r in rows:
    c = t.add_row().cells
    for i, v in enumerate(r): c[i].text = v
d.add_paragraph('以上妥否,请批示。')
d.save(os.path.join(here, 'func.docx'))

wb = Workbook(); ws = wb.active; ws.title = '订单'
data = [['订单号', '客户', '品名', '数量', '单价', '金额'],
        ['A-1001', '东方机械', '轴承座', 40, 85, 3400], ['A-1002', '华星精工', '联轴器', 12, 260, 3120], ['A-1003', '三和工业', '导轨', 6, 1480, 8880],
        ['A-1002', '华星精工', '联轴器', 12, 260, 3120], ['A-1004', '东方机械', '丝杠', 4, 2350, 9400], ['A-1005', '新和贸易', '轴承座', 25, 85, 2125],
        ['A-1003', '三和工业', '导轨', 6, 1480, 8880], ['A-1006', '华星精工', '密封圈', 300, 3.2, 960]]
for r in data: ws.append(r)
wb.properties.creator = 'lab'; wb.save(os.path.join(here, 'func.xlsx'))

pr = Presentation(); pr.core_properties.author = 'lab'
for i, (title, body) in enumerate([('三季度生产情况', '产量完成计划的 96%\n不良率 1.8%,比二季度低 0.4%'), ('停机原因', '主轴过热 5 次\n换刀故障 3 次'), ('四季度安排', '更换 2 台旧设备\n每周检查一次主轴温度')]):
    s = pr.slides.add_slide(pr.slide_layouts[1]); s.shapes.title.text = title; s.placeholders[1].text = body
    s.shapes.title.text_frame.paragraphs[0].runs[0].font.size = PPt([44, 32, 28][i])
pr.save(os.path.join(here, 'func.pptx'))
print('ok')
