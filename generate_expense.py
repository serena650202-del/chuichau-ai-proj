from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from datetime import date

doc = Document()

# 頁面設定（A4 直向）
section = doc.sections[0]
section.page_width = Cm(21.0)
section.page_height = Cm(29.7)
section.left_margin = Cm(1.5)
section.right_margin = Cm(1.5)
section.top_margin = Cm(1.5)
section.bottom_margin = Cm(1.5)

def set_cell_bg(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def set_cell_font(cell, text, bold=False, size=11, color=None, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = text
    para = cell.paragraphs[0]
    para.alignment = align
    run = para.runs[0] if para.runs else para.add_run(text)
    if para.runs:
        para.runs[0].text = text
    run = para.runs[0]
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor(*color)

# 標題
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run('支出零用金紀錄表')
run.bold = True
run.font.size = Pt(18)
run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

# 副標題資訊
info = doc.add_paragraph()
info.alignment = WD_ALIGN_PARAGRAPH.CENTER
run2 = info.add_run(f'年度：______　　月份：______　　負責人：______　　製表日期：{date.today()}')
run2.font.size = Pt(10)

doc.add_paragraph()

# 預算摘要列
summary_table = doc.add_table(rows=1, cols=4)
summary_table.style = 'Table Grid'
summary_headers = ['本月預算（元）', '本月總支出（元）', '本月結餘（元）', '累計結餘（元）']
for i, h in enumerate(summary_headers):
    cell = summary_table.rows[0].cells[i]
    set_cell_bg(cell, 'D6E4F0')
    set_cell_font(cell, h + '\n\n', bold=True, size=10)

doc.add_paragraph()

# 主要支出表格
headers = ['日期', '類別', '項目說明', '收入\n（元）', '支出\n（元）', '結餘\n（元）', '備註']
col_widths = [Cm(2.2), Cm(2.2), Cm(4.5), Cm(2.2), Cm(2.2), Cm(2.2), Cm(2.5)]

table = doc.add_table(rows=26, cols=len(headers))
table.style = 'Table Grid'

# 設定欄寬
for i, width in enumerate(col_widths):
    for row in table.rows:
        row.cells[i].width = width

# 標題列
header_colors = ['1F497D'] * len(headers)
for i, (h, color) in enumerate(zip(headers, header_colors)):
    cell = table.rows[0].cells[i]
    set_cell_bg(cell, '1F497D')
    set_cell_font(cell, h, bold=True, size=10, color=(255, 255, 255))

# 類別選項
categories = ['餐飲', '交通', '購物', '娛樂', '醫療', '教育', '日用品', '其他']

# 資料列（25列）
for row_idx in range(1, 26):
    row = table.rows[row_idx]
    bg = 'F2F7FB' if row_idx % 2 == 0 else 'FFFFFF'

    # 日期欄
    cell = row.cells[0]
    set_cell_bg(cell, bg)
    set_cell_font(cell, '', size=10)

    # 類別欄（加入下拉提示）
    cell = row.cells[1]
    set_cell_bg(cell, bg)
    set_cell_font(cell, '', size=10)

    # 項目說明
    cell = row.cells[2]
    set_cell_bg(cell, bg)
    set_cell_font(cell, '', size=10, align=WD_ALIGN_PARAGRAPH.LEFT)

    # 收入、支出、結餘
    for col in [3, 4, 5]:
        cell = row.cells[col]
        set_cell_bg(cell, bg)
        set_cell_font(cell, '', size=10)

    # 備註
    cell = row.cells[6]
    set_cell_bg(cell, bg)
    set_cell_font(cell, '', size=10, align=WD_ALIGN_PARAGRAPH.LEFT)

# 合計列
total_row = table.rows[25]
set_cell_bg(total_row.cells[0], 'FFE699')
set_cell_font(total_row.cells[0], '合計', bold=True, size=11)
total_row.cells[0].merge(total_row.cells[1])
total_row.cells[0].merge(total_row.cells[2])

for col in [3, 4, 5, 6]:
    cell = total_row.cells[col]
    set_cell_bg(cell, 'FFE699')
    set_cell_font(cell, '', bold=True, size=11)

doc.add_paragraph()

# 類別說明
cat_para = doc.add_paragraph()
run = cat_para.add_run('【類別參考】')
run.bold = True
run.font.size = Pt(10)
cat_para2 = doc.add_paragraph()
run2 = cat_para2.add_run('　'.join([f'□ {c}' for c in categories]))
run2.font.size = Pt(10)

doc.add_paragraph()

# 簽核欄
sign_table = doc.add_table(rows=2, cols=4)
sign_table.style = 'Table Grid'
sign_headers = ['製表人', '審核人', '核准人', '備註']
for i, h in enumerate(sign_headers):
    cell = sign_table.rows[0].cells[i]
    set_cell_bg(cell, 'D6E4F0')
    set_cell_font(cell, h, bold=True, size=10)
for i in range(4):
    cell = sign_table.rows[1].cells[i]
    set_cell_font(cell, '\n\n', size=10)

output_path = '/home/user/chuichau-ai-proj/支出零用金紀錄表.docx'
doc.save(output_path)
print(f'已儲存：{output_path}')
