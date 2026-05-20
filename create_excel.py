import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

wb = openpyxl.Workbook()

# ---------- 样式 ----------
header_font = Font(name='微软雅黑', bold=True, size=11, color='FFFFFF')
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

cell_font = Font(name='微软雅黑', size=10)
cell_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)

thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

title_font = Font(name='微软雅黑', bold=True, size=14, color='333333')

def style_header(ws, row, cols):
    for col in range(1, cols + 1):
        c = ws.cell(row=row, column=col)
        c.font = header_font
        c.fill = header_fill
        c.alignment = header_align
        c.border = thin_border

def style_data(ws, start_row, end_row, cols, left_cols=None):
    if left_cols is None:
        left_cols = []
    for r in range(start_row, end_row + 1):
        for col in range(1, cols + 1):
            c = ws.cell(row=r, column=col)
            c.font = cell_font
            c.alignment = left_align if col in left_cols else cell_align
            c.border = thin_border

# ==================== 工作表1: 大型双选会企业 ====================
ws1 = wb.active
ws1.title = '秋季双选会代表企业'

ws1.merge_cells('A1:C1')
ws1.cell(row=1, column=1, value='四川工程职业技术大学 —— 秋季双选会代表企业（133家中的代表）')
ws1['A1'].font = title_font
ws1['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws1.row_dimensions[1].height = 30

headers1 = ['企业名称', '所属行业', '招聘来源']
for i, h in enumerate(headers1, 1):
    ws1.cell(row=3, column=i, value=h)
style_header(ws1, 3, 3)

data1 = [
    ['中国航空工业集团四川凌峰航空液压机械有限公司', '航空航天', '秋季双选会'],
    ['一汽解放汽车有限公司四川分公司', '汽车制造', '秋季双选会'],
    ['四川九州电子科技股份有限公司', '电子信息', '秋季双选会'],
    ['中国化学工程第七建设有限公司', '化工/工程', '秋季双选会'],
    ['成都好利来食品有限公司', '食品/零售', '秋季双选会'],
    ['中建材（上海）航空技术有限公司', '航空航天/新材料', '秋季双选会'],
    ['德阳三环科技有限公司', '电子信息', '秋季双选会'],
    ['四川英杰电气股份有限公司', '电气/新能源', '秋季双选会'],
    ['特变电工（德阳）电缆股份有限公司', '电气制造', '秋季双选会'],
    ['东方电气集团东方电机有限公司', '能源装备', '秋季双选会'],
    ['东方电气集团东方汽轮机有限公司', '能源装备', '秋季双选会'],
    ['中国第二重型机械集团公司', '重型装备', '秋季双选会'],
    ['四川宏华石油设备有限公司', '石油装备', '秋季双选会'],
    ['德阳思远重工有限公司', '装备制造', '秋季双选会'],
    ['四川明日宇航工业有限责任公司', '航空航天', '秋季双选会'],
]

for i, row in enumerate(data1, 4):
    for j, val in enumerate(row, 1):
        ws1.cell(row=i, column=j, value=val)

style_data(ws1, 4, 4 + len(data1) - 1, 3, left_cols=[1])
ws1.column_dimensions['A'].width = 48
ws1.column_dimensions['B'].width = 22
ws1.column_dimensions['C'].width = 18

# ==================== 工作表2: 专场招聘会 ====================
ws2 = wb.create_sheet('各学院专场招聘')

ws2.merge_cells('A1:E1')
ws2.cell(row=1, column=1, value='四川工程职业技术大学 —— 各学院专场招聘会')
ws2['A1'].font = title_font
ws2['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws2.row_dimensions[1].height = 30

headers2 = ['企业名称', '所属行业', '面向学院', '招聘时间', '招聘形式']
for i, h in enumerate(headers2, 1):
    ws2.cell(row=3, column=i, value=h)
style_header(ws2, 3, 5)

data2 = [
    ['万洋建设集团', '建筑工程', '建筑工程学院', '2025年9月', '专场招聘'],
    ['中咨公路工程监理有限公司', '交通工程', '建筑工程学院', '2025年9月', '专场招聘'],
    ['长江水利水电开发集团', '水利水电', '建筑工程学院', '2025年9月', '专场招聘'],
    ['康定木格措旅游发展有限公司', '文旅', '旅游管理学院', '2025年10月', '专场招聘'],
    ['成都欢乐谷', '文旅', '旅游管理学院', '2025年10月', '专场招聘'],
    ['成都AC酒店', '酒店管理', '旅游管理学院', '2025年10月', '专场招聘'],
    ['中核苏阀科技实业股份有限公司', '核工业/制造', '材料工程学院', '2025年10月', '专场招聘'],
    ['成都三可实业有限公司', '机械制造', '机械工程学院', '2025年11月', '专场招聘'],
    ['四川霖发建筑科技有限公司', '建筑科技', '建筑工程学院', '2025年', '订单培养'],
    ['四川文旅企业联合招聘（多家）', '文旅综合', '旅游管理学院', '2025年10月', '专场招聘'],
]

for i, row in enumerate(data2, 4):
    for j, val in enumerate(row, 1):
        ws2.cell(row=i, column=j, value=val)

style_data(ws2, 4, 4 + len(data2) - 1, 5, left_cols=[1])
ws2.column_dimensions['A'].width = 36
ws2.column_dimensions['B'].width = 18
ws2.column_dimensions['C'].width = 20
ws2.column_dimensions['D'].width = 16
ws2.column_dimensions['E'].width = 14

# ==================== 工作表3: 整体数据汇总 ====================
ws3 = wb.create_sheet('整体数据汇总')

ws3.merge_cells('A1:B1')
ws3.cell(row=1, column=1, value='四川工程职业技术大学 2026届毕业生招聘数据汇总')
ws3['A1'].font = title_font
ws3['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws3.row_dimensions[1].height = 30

headers3 = ['统计项目', '数据']
for i, h in enumerate(headers3, 1):
    ws3.cell(row=3, column=i, value=h)
style_header(ws3, 3, 2)

data3 = [
    ['秋季双选会参会企业', '133 家'],
    ['秋季双选会提供岗位', '4,062 个'],
    ['秋季双选会参与学生', '3,958 人'],
    ['秋季双选会投递简历', '2,287 份'],
    ['秋季双选会初步达成意向', '720 人'],
    ['2026届累计招聘会场次', '217 场'],
    ['2026届累计到校企业', '358 家'],
    ['2026届累计提供岗位', '约 11,820 个'],
    ['覆盖主要行业', '智能制造、航空航天、电子信息、新能源、新材料、建筑、文旅'],
    ['学校特色服务', 'AI智能招聘、职业指导、三支一扶、征兵入伍、青春留德等 8 大功能服务区'],
]

for i, row in enumerate(data3, 4):
    for j, val in enumerate(row, 1):
        ws3.cell(row=i, column=j, value=val)

style_data(ws3, 4, 4 + len(data3) - 1, 2, left_cols=[1, 2])

# 合并最后几行让长文本好看
ws3.column_dimensions['A'].width = 42
ws3.column_dimensions['B'].width = 60

# ---------- 保存 ----------
output_path = r'D:\林初\zuomian\测试ai\项目1\四川工程职业技术大学招聘企业汇总.xlsx'
wb.save(output_path)
print('Excel 已生成:', output_path)
