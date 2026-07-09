from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import date

doc = Document()

# 標題
title = doc.add_heading('會議紀錄', 0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

# 基本資訊
doc.add_paragraph()
info_table = doc.add_table(rows=4, cols=2)
info_table.style = 'Table Grid'
cells = info_table.rows[0].cells
cells[0].text = '會議日期'
cells[1].text = str(date.today())
cells = info_table.rows[1].cells
cells[0].text = '會議主題'
cells[1].text = '風機馬達採購與供料討論'
cells = info_table.rows[2].cells
cells[0].text = '出席人員'
cells[1].text = '語者1、語者2'
cells = info_table.rows[3].cells
cells[0].text = '紀錄來源'
cells[1].text = '雅婷逐字稿語音轉文字'

doc.add_paragraph()

# 討論內容
doc.add_heading('一、討論內容', level=1)

points = [
    ('風機馬達供料方式', '語者1 表示將提供馬達給風機廠商，確認由供料方提供馬達。'),
    ('委外供料模式', '語者2 確認此為委外廠商供料模式。說明馬達有時依客戶要求，以指定規格單一單價先行採購進料，舉例型號：100馬達（110101）。'),
    ('馬達報價確認', '語者2 表示需確認馬達報價是否合理，希望給廠商公道價格。'),
    ('廠商資料提供', '語者2 討論是否需要正式提供規格文件或資料給廠商。'),
]

for i, (title_text, content) in enumerate(points, 1):
    p = doc.add_paragraph()
    run = p.add_run(f'{i}. {title_text}')
    run.bold = True
    doc.add_paragraph(content)

doc.add_paragraph()

# 待辦事項
doc.add_heading('二、待辦事項', level=1)

todo_table = doc.add_table(rows=3, cols=3)
todo_table.style = 'Table Grid'
header = todo_table.rows[0].cells
header[0].text = '編號'
header[1].text = '負責人'
header[2].text = '待辦事項'
for cell in header:
    for para in cell.paragraphs:
        for run in para.runs:
            run.bold = True

row1 = todo_table.rows[1].cells
row1[0].text = '1'
row1[1].text = '語者2'
row1[2].text = '確認馬達型號 110101 的合理報價'

row2 = todo_table.rows[2].cells
row2[0].text = '2'
row2[1].text = '語者2'
row2[2].text = '準備正式規格文件提供給廠商'

doc.add_paragraph()

# 備註
doc.add_heading('三、備註', level=1)
doc.add_paragraph('部分逐字稿內容不清晰（如型號與人名），建議會後與出席人員再次確認細節。')

doc.add_paragraph()
p = doc.add_paragraph('紀錄製作：Claude AI　　　　日期：' + str(date.today()))
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

output_path = '/home/user/chuichau-ai-proj/會議紀錄.docx'
doc.save(output_path)
print(f'已儲存：{output_path}')
