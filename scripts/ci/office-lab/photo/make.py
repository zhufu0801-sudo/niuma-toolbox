# 拍说明用截图的文件：内容全是编的。python3 scripts/ci/office-lab/photo/make.py
import os, json
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
here = os.path.dirname(os.path.abspath(__file__))
T = {
 'zh': dict(font='微软雅黑', word='设备更新报告', excel='十二月订单', sheet='订单',
  title='关于更新立式加工中心的报告', sub='生产技术科　2026 年 12 月',
  body=[('一、现在的情况', ['车间现有加工中心 12 台，其中 3 台使用超过 15 年。近半年因主轴过热和换刀故障停机 86 小时，影响了三季度的交货。']),
        ('二、方案和费用', ['拟更换 2 台立式加工中心，连同刀库和安装调试，合计 114.3 万元，明细如下。'])],
  table=[['设备', '数量', '单价（万元）', '小计（万元）'], ['立式加工中心', '2', '48.6', '97.2'], ['刀库', '2', '6.8', '13.6'], ['安装调试', '1', '3.5', '3.5']],
  after=[('三、进度', ['合同签订后 90 天交货，安装调试 10 天，2027 年 5 月投入使用。'])],
  head=['订单号', '客户', '品名', '数量', '单价', '金额', '交货日'],
  rows=[['A-1001', '东方机械', '轴承座', 40, 85], ['A-1002', '华星精工', '联轴器', 12, 260], ['A-1003', '三和工业', '直线导轨', 6, 1480], ['A-1004', '东方机械', '滚珠丝杠', 4, 2350], ['A-1005', '新和贸易', '轴承座', 25, 85], ['A-1006', '华星精工', '密封圈', 300, 3.2], ['A-1007', '南山设备', '主轴油封', 60, 18], ['A-1008', '三和工业', '联轴器', 8, 260], ['A-1009', '长青机电', '限位开关', 30, 46], ['A-1010', '东方机械', '直线导轨', 10, 1480]]),
 'ja': dict(font='Yu Gothic', word='設備更新報告書', excel='12月受注一覧', sheet='受注',
  title='立形マシニングセンタの更新について', sub='生産技術課　2026 年 12 月',
  body=[('1. 現状', ['工場には 12 台のマシニングセンタがあり、うち 3 台は導入から 15 年を超えています。この半年は主軸の過熱と工具交換の不具合で 86 時間停止し、第 3 四半期の納期に影響しました。']),
        ('2. 更新の内容と費用', ['立形マシニングセンタ 2 台を更新します。工具マガジンと据付調整を含めた費用は合計 2,286 万円です。内訳は次のとおりです。'])],
  table=[['設備', '数量', '単価（万円）', '小計（万円）'], ['立形マシニングセンタ', '2', '972', '1,944'], ['工具マガジン', '2', '136', '272'], ['据付・調整', '1', '70', '70']],
  after=[('3. 日程', ['契約から 90 日で納入、据付と調整に 10 日を見込み、2027 年 5 月の稼働を予定しています。'])],
  head=['注文番号', '取引先', '品名', '数量', '単価', '金額', '納期'],
  rows=[['A-1001', '東方機械', '軸受ハウジング', 40, 1700], ['A-1002', '華星精工', 'カップリング', 12, 5200], ['A-1003', '三和工業', 'リニアガイド', 6, 29600], ['A-1004', '東方機械', 'ボールねじ', 4, 47000], ['A-1005', '新和商事', '軸受ハウジング', 25, 1700], ['A-1006', '華星精工', 'シールリング', 300, 64], ['A-1007', '南山設備', '主軸オイルシール', 60, 360], ['A-1008', '三和工業', 'カップリング', 8, 5200], ['A-1009', '長青機電', 'リミットスイッチ', 30, 920], ['A-1010', '東方機械', 'リニアガイド', 10, 29600]]),
}
names = {}
for lang, v in T.items():
    d = Document(); d.core_properties.author = 'lab'
    s = d.sections[0]; s.page_width, s.page_height = Cm(21), Cm(29.7); s.left_margin = s.right_margin = Cm(2.5); s.top_margin = Cm(2)
    st = d.styles['Normal']; st.font.name = v['font']; st.font.size = Pt(11); st.element.rPr.rFonts.set(qn('w:eastAsia'), v['font'])
    lg = OxmlElement('w:lang'); lg.set(qn('w:val'), 'en-US'); lg.set(qn('w:eastAsia'), 'zh-CN' if lang == 'zh' else 'ja-JP'); st.element.rPr.append(lg)
    c = d.settings.element.find(qn('w:compat'))
    if c is None: c = OxmlElement('w:compat'); d.settings.element.append(c)
    cs = OxmlElement('w:compatSetting')
    for k, x in (('name', 'compatibilityMode'), ('uri', 'http://schemas.microsoft.com/office/word'), ('val', '15')): cs.set(qn('w:' + k), x)
    c.append(cs)
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run(v['title']); r.bold = True; r.font.size = Pt(18)
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run(v['sub']); r.font.size = Pt(10); r.font.color.rgb = RGBColor(90, 100, 115)
    def part(items):
        for h, ps in items:
            p = d.add_paragraph(); r = p.add_run(h); r.bold = True; r.font.size = Pt(13)
            for x in ps: d.add_paragraph(x)
    part(v['body'])
    t = d.add_table(rows=0, cols=4)
    for row in v['table']:
        cells = t.add_row().cells
        for i, x in enumerate(row): cells[i].text = x
    d.add_paragraph(); part(v['after'])
    d.save(os.path.join(here, lang + '.docx'))
    wb = Workbook(); ws = wb.active; ws.title = v['sheet']; ws.append(v['head'])
    for i, r in enumerate(v['rows'], 2): ws.append(r + [f'=D{i}*E{i}', f'2027/1/{8 + i}'])
    for row in ws.iter_rows():
        for c in row: c.font = Font(name=v['font'], size=11)
    for i, w in enumerate([10, 12, 18, 8, 9, 11, 12]): ws.column_dimensions['ABCDEFG'[i]].width = w
    for i in range(2, len(v['rows']) + 2): ws[f'E{i}'].number_format = '#,##0.0' if lang == 'zh' else '#,##0'; ws[f'F{i}'].number_format = '#,##0'
    wb.properties.creator = 'lab'; wb.save(os.path.join(here, lang + '.xlsx'))
    names[lang] = dict(word=v['word'], excel=v['excel'], hide='不再显示' if lang == 'zh' else '今後は表示しない')
json.dump(names, open(os.path.join(here, 'names.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
