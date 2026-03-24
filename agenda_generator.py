# -*- coding: utf-8 -*-
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Border, Side, Alignment

# 議程數據
agenda_items = [
    {"time": "09:00~09:30", "content": "報到", "speaker": "無"},
    {"time": "09:30~09:50", "content": "開場致詞", "speaker": "周院長"},
    {"time": "09:50~10:20", "content": "從 4G 到 5G：行動通訊網路演進與關鍵技術", "speaker": "吳教授"},
    {"time": "10:20~10:50", "content": "邊緣運算在智慧交通系統中的應用實踐", "speaker": "蔡教授"},
    {"time": "10:50~11:10", "content": "Break", "speaker": "無"},
    {"time": "11:10~11:40", "content": "軟體定義網路與網路功能虛擬化技術探討", "speaker": "實驗團隊"},
    {"time": "11:40~12:10", "content": "5G 核心網路服務化架構設計與部署", "speaker": "實驗團隊"},
    {"time": "12:10~13:30", "content": "Lunch", "speaker": "無"},
    {"time": "13:30~14:00", "content": "智慧農業場域中的物聯網與無線感測應用", "speaker": "實驗團隊"},
    {"time": "14:00~14:30", "content": "異質網路環境下的頻譜共享與干擾管理", "speaker": "許教授"},
    {"time": "14:30~14:50", "content": "Break", "speaker": "無"},
    {"time": "14:50~15:30", "content": "O-RAN 非即時控制器 rApp 開發與部署實戰", "speaker": "實驗團隊"},
    {"time": "15:30~16:00", "content": "綜合座談與交流", "speaker": "實驗團隊"},
    {"time": "16:00~16:20", "content": "Break", "speaker": "無"},
    {"time": "16:20~17:00", "content": "Multi-Access Edge Computing for Low-Latency Industrial Applications", "speaker": "王博士"},
    {"time": "17:00~17:40", "content": "Graph Neural Networks for Wireless Network Optimization", "speaker": "王博士"},
    {"time": "17:40~18:10", "content": "Dinner", "speaker": "無"},
    {"time": "18:10~18:50", "content": "Semantic Communication in Next-Generation Wireless Networks", "speaker": "林教授"},
    {"time": "18:50~19:30", "content": "Reconfigurable Intelligent Surfaces for 6G Coverage Enhancement", "speaker": "林教授"},
    {"time": "19:30~20:00", "content": "Panel Discussion and Closing Remarks", "speaker": "實驗團隊"},
]

# 創建工作簿
wb = Workbook()
ws = wb.active
ws.title = "Agenda"

# 定義粗線邊框
thick_border = Border(left=Side(style='thick'), right=Side(style='thick'), top=Side(style='thick'), bottom=Side(style='thick'))

# 設置列寬
ws.column_dimensions['A'].width = 15
ws.column_dimensions['B'].width = 60
ws.column_dimensions['C'].width = 15

# 寫入標題
ws['A1'] = "時間"
ws['B1'] = "內容"
ws['C1'] = "講者"
# 設置標題居中對齊
ws['A1'].alignment = Alignment(horizontal='center')
ws['B1'].alignment = Alignment(horizontal='center')
ws['C1'].alignment = Alignment(horizontal='center')

# 寫入數據
row = 2
for item in agenda_items:
    ws['A{}'.format(row)] = item['time']
    ws['B{}'.format(row)] = item['content']
    ws['C{}'.format(row)] = item['speaker']
    # 如果內容是Break, Lunch, Dinner，或報到，置中對齊
    if item['content'] in ['Break', 'Lunch', 'Dinner', '報到']:
        ws['B{}'.format(row)].alignment = Alignment(horizontal='center')
    row += 1

# 處理水平合併：當講者為"無"時，合併B和C欄位
for r in range(2, row):
    if ws['C{}'.format(r)].value == "無":
        ws.merge_cells('B{}:C{}'.format(r, r))

# 處理垂直合併：相鄰講者相同時，合併C欄位
current_speaker = None
start_row = None
for r in range(2, row):
    speaker = ws['C{}'.format(r)].value
    if speaker and speaker != "無":
        if speaker == current_speaker:
            # 繼續組
            pass
        else:
            # 結束前一個組並合併
            if start_row is not None and start_row < r - 1:
                ws.merge_cells('C{}:C{}'.format(start_row, r-1))
            start_row = r
            current_speaker = speaker
    else:
        # 結束前一個組
        if start_row is not None and start_row < r - 1:
            ws.merge_cells('C{}:C{}'.format(start_row, r-1))
        start_row = None
        current_speaker = None

# 最後一個組
if start_row is not None and start_row < row - 1:
    ws.merge_cells('C{}:C{}'.format(start_row, row-1))

# 設置所有單元格的粗線邊框
for row_num in range(1, row):
    for col in ['A', 'B', 'C']:
        cell = ws['{}{}'.format(col, row_num)]
        cell.border = thick_border

# 保存文件
wb.save('agenda.xlsx')
print("agenda.xlsx 已生成")