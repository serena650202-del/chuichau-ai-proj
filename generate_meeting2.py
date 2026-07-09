from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from datetime import date

doc = Document()

# 設定字型
style = doc.styles['Normal']
style.font.name = 'Microsoft JhengHei'
style.element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft JhengHei')

# 標題
title = doc.add_heading('技術工作坊會議紀錄', 0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph()

# 基本資訊表格
info_table = doc.add_table(rows=5, cols=2)
info_table.style = 'Table Grid'
rows_data = [
    ('會議日期', str(date.today())),
    ('會議性質', 'AI 輔助開發工具技術工作坊'),
    ('主要主題', 'SDV 開發方法論 / OpenSpec / Claude Code 實作演練'),
    ('出席人員', '講師、學員若干人'),
    ('紀錄來源', '語音逐字稿（雅婷）'),
]
for i, (k, v) in enumerate(rows_data):
    cells = info_table.rows[i].cells
    cells[0].text = k
    cells[1].text = v
    for run in cells[0].paragraphs[0].runs:
        run.bold = True

doc.add_paragraph()

# 一、課程背景與工具介紹
doc.add_heading('一、課程背景與工具介紹', level=1)

intro_points = [
    ('工具演變說明',
     '講師說明某平台將原本品牌拆分為兩個產品，導致使用者初期不熟悉操作，'
     '在無明確引導的情況下容易迷失操作方向，直到週末才逐步修正。'),
    ('Claude Code 介面說明',
     '介面設計：左側為對話歷史紀錄，中間為主要對話區，右側為語言模型選擇區。'
     '可自由切換不同語言模型。整體設計邏輯與桌面應用程式類似。'),
    ('框架升級的陣痛',
     '提到 Angular（v1→v3）、Flutter（Beta→2.0）等框架大版本升級，'
     '底層架構翻新導致現有專案需大幅重構，開發者需重新建置環境，過程相當痛苦。'),
]

for title_text, content in intro_points:
    p = doc.add_paragraph()
    run = p.add_run(f'▌ {title_text}')
    run.bold = True
    doc.add_paragraph(content)

doc.add_paragraph()

# 二、SDV 開發方法論
doc.add_heading('二、SDV（規格驅動開發）方法論', level=1)

doc.add_paragraph(
    'SDV（Spec-Driven Development）是一種以規格文件為核心驅動開發的方法論，'
    '廣義而言是一種開發流程，強調先定義清楚需求與規則，再與 AI 互動完成實作。'
)

doc.add_paragraph()
p = doc.add_paragraph()
run = p.add_run('核心流程：')
run.bold = True

steps = [
    '定義需求與規格文件（明確說明要做什麼）',
    '與 AI 模型互動（可使用 Claude、ChatGPT 等）',
    '透過工具收斂需求，避免 AI 自行發散或產出不必要功能',
    '逐步拆解任務為可執行的子項目，逐一完成',
]
for i, step in enumerate(steps, 1):
    doc.add_paragraph(f'{i}. {step}', style='List Number')

doc.add_paragraph()

# 三、OpenSpec (opsx) 工具說明
doc.add_heading('三、OpenSpec（opsx）工具介紹', level=1)

doc.add_paragraph('OpenSpec 是一個相對簡單的 SDV 開發工具，核心概念如下：')

opsx_steps = [
    ('Explore（討論）', '先與 AI 討論要做的內容，釐清需求方向'),
    ('Clarify（確認）', '確認需求是否可行，讓 AI 協助釐清模糊之處'),
    ('Propose（提案）', 'AI 生成完整規劃書（含技術選型、架構設計）'),
    ('Apply（實作）', 'AI 依照規劃逐步執行，產出可運行的程式'),
    ('Verify（驗證）', '確認成果是否符合需求，有問題再請 AI 調整'),
    ('Archive（歸檔）', '將完整成果寫回規格文件存檔'),
]

table = doc.add_table(rows=len(opsx_steps) + 1, cols=2)
table.style = 'Table Grid'
header = table.rows[0].cells
header[0].text = '指令'
header[1].text = '說明'
for cell in header:
    for run in cell.paragraphs[0].runs:
        run.bold = True

for i, (cmd, desc) in enumerate(opsx_steps, 1):
    row = table.rows[i].cells
    row[0].text = cmd
    row[1].text = desc

doc.add_paragraph()

# 四、Specky 工具說明
doc.add_heading('四、Specky 工具說明', level=1)

doc.add_paragraph('Specky（上週介紹）流程較為詳細，包含以下步驟：')

specky_steps = [
    'Explore → 與 AI 討論初步想法',
    'Specify → 撰寫規格文件',
    'Plan → 制定開發計劃書',
    'Checklist → 將計劃拆解為可執行的議題清單',
    'Analyze → 分析規格、計劃、議題的一致性，避免 AI 產出預期外內容',
]
for step in specky_steps:
    doc.add_paragraph(f'• {step}')

doc.add_paragraph()
p = doc.add_paragraph()
run = p.add_run('注意事項：')
run.bold = True
doc.add_paragraph('請勿同時使用兩種工具框架（如 OpenSpec + Specky），會導致 AI 指令混亂，建議擇一使用。')

doc.add_paragraph()

# 五、Claude Code 安裝與使用說明
doc.add_heading('五、Claude Code 安裝與環境設置', level=1)

install_items = [
    ('安裝方式', '從 GitHub 複製安裝指令，在終端機執行即可'),
    ('Windows 注意事項', '部分 Windows 環境需先安裝 WSL（Windows Subsystem for Linux）才能正常運行'),
    ('相依工具', 'Git、Node.js / npm 需先安裝，缺少時 Claude Code 會提示並協助處理'),
    ('授權設置', '首次啟動需選擇並綁定語言模型，建議選擇 Claude'),
]

for k, v in install_items:
    p = doc.add_paragraph()
    run = p.add_run(f'▌ {k}：')
    run.bold = True
    p.add_run(v)

doc.add_paragraph()

# 六、CLAUDE.md 設定說明
doc.add_heading('六、CLAUDE.md 設定重點', level=1)

doc.add_paragraph('CLAUDE.md 是告訴 AI 模型「這個專案環境定義與規則」的設定檔，重要設定包含：')

claude_md_items = [
    '技術框架與語言設定（前端、後端、資料庫等）',
    '輸出語言設定：務必明確指定「臺灣繁體中文」及「臺灣慣用技術術語」',
    '開發規範：告知 AI 哪些事情可以做、哪些不應該做',
    '否定規範（不做事項）需明確寫出，否則 AI 可能在之後忘記限制',
]
for item in claude_md_items:
    doc.add_paragraph(f'• {item}')

doc.add_paragraph()
p = doc.add_paragraph()
run = p.add_run('繁體中文輸出技巧：')
run.bold = True
doc.add_paragraph(
    '除了在 CLAUDE.md 設定外，也可直接告訴 AI：「請在你的全域記憶裡加入臺灣繁體中文的設定」，'
    '可有效避免輸出簡體中文或非臺灣用語。'
)

doc.add_paragraph()

# 七、.gitignore 說明
doc.add_heading('七、.gitignore 安全設定', level=1)

doc.add_paragraph(
    '為避免 API Key 等敏感資訊不小心被上傳至 GitHub 公開儲存庫，'
    '需在專案根目錄建立 .gitignore 檔案，並加入不想被版本控管的檔案路徑。'
)
doc.add_paragraph('範例：將含有 API Key 的設定檔加入 .gitignore，使其不被 Git 追蹤。')
doc.add_paragraph(
    '補充：即使檔案在 .gitignore 中，AI 仍可透過「複製相對路徑」的方式讀取，'
    '不影響 AI 的存取，僅防止檔案被推送至遠端。'
)

doc.add_paragraph()

# 八、Claude Code 三大功能比較
doc.add_heading('八、Claude App 三大功能比較', level=1)

compare_table = doc.add_table(rows=4, cols=3)
compare_table.style = 'Table Grid'
headers = ['功能', '說明', '記憶特性']
for i, h in enumerate(headers):
    compare_table.rows[0].cells[i].text = h
    for run in compare_table.rows[0].cells[i].paragraphs[0].runs:
        run.bold = True

data = [
    ('Chat（對話）', '一般對話模式，適合一問一答', '可跨 session 保留記憶（需設定）'),
    ('Projects（專案）', '整合筆記與對話，可上傳檔案', '有上下文長度限制'),
    ('Code（程式）', '桌面/CLI 版，權限最大，可直接操作本機環境', '每次啟動為全新記憶，無跨 session 記憶'),
]

for i, (a, b, c) in enumerate(data, 1):
    row = compare_table.rows[i].cells
    row[0].text = a
    row[1].text = b
    row[2].text = c

doc.add_paragraph()

# 九、待辦事項
doc.add_heading('九、待辦事項 / 課後作業', level=1)

todo_table = doc.add_table(rows=5, cols=3)
todo_table.style = 'Table Grid'
todo_headers = ['編號', '負責人', '事項']
for i, h in enumerate(todo_headers):
    todo_table.rows[0].cells[i].text = h
    for run in todo_table.rows[0].cells[i].paragraphs[0].runs:
        run.bold = True

todos = [
    ('1', '所有學員', '完成本機 Claude Code 環境安裝（含 Git、Node.js/npm）'),
    ('2', 'Windows 用戶', '若 npm 安裝失敗，改用 WSL 重新安裝'),
    ('3', '所有學員', '建立練習專案，設定 CLAUDE.md 並完成繁體中文輸出設定'),
    ('4', '所有學員', '依 SDV 流程，實作一個簡單的飲食日誌應用程式作為練習'),
]

for i, (num, who, what) in enumerate(todos, 1):
    row = todo_table.rows[i].cells
    row[0].text = num
    row[1].text = who
    row[2].text = what

doc.add_paragraph()

# 十、重要提醒
doc.add_heading('十、重要提醒', level=1)

reminders = [
    '工具框架只選一個：OpenSpec 或 Specky 擇一使用，切勿混用',
    'AI 記憶有限：規則要明確寫在設定檔，口頭說過不算數',
    'API Key 安全：務必加入 .gitignore，避免推送至公開儲存庫',
    'Token 消耗注意：使用 Chat 模式累積大量對話時，會快速消耗 Token 額度',
    '逐步拆解任務：複雜任務分成 5 大步驟、每步驟再拆 3 小步，共約 15 個子任務依序執行',
]
for r in reminders:
    doc.add_paragraph(f'⚠ {r}')

doc.add_paragraph()
p = doc.add_paragraph('備註：部分逐字稿因語音辨識誤差，專有名詞（如工具名稱、型號）請與講師確認後修正。')
p.alignment = WD_ALIGN_PARAGRAPH.LEFT

doc.add_paragraph()
p = doc.add_paragraph(f'紀錄整理：Claude AI　　　　日期：{date.today()}')
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

output_path = '/home/user/chuichau-ai-proj/技術工作坊會議紀錄.docx'
doc.save(output_path)
print(f'已儲存：{output_path}')
