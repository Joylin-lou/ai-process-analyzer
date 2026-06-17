# -*- coding: utf-8 -*-
"""Add Sheet 7 - 人天估算标准 to Excel, then create sanitized templates"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import shutil, os

SKILL_DIR = r'C:\Users\louji\.claude\skills\ai-process-analyzer'
SRC = SKILL_DIR + r'\..\xlsx\品牌数字化资产下架管理流程_AI适配性分析_20260616.xlsx'
DST = SKILL_DIR + r'\templates\template_analysis.xlsx'

wb = load_workbook(SRC)

HEADER_FILL = PatternFill('solid', fgColor='1F4E79')
YELLOW_FILL = PatternFill('solid', fgColor='FFF2CC')
LIGHT_BLUE = PatternFill('solid', fgColor='D6E4F0')
LIGHTER_BLUE = PatternFill('solid', fgColor='E8F0FE')
HEADER_FONT = Font(name='Arial', size=11, bold=True, color='FFFFFF')
BODY_FONT = Font(name='Arial', size=9.5)
BOLD_FONT = Font(name='Arial', size=9.5, bold=True)
TITLE_FONT = Font(name='Arial', size=13, bold=True, color='1F4E79')
NOTE_FONT = Font(name='Arial', size=9, italic=True, color='808080')
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(wrap_text=True, vertical='top', horizontal='center')
BORDER = Border(left=Side('thin'), right=Side('thin'), top=Side('thin'), bottom=Side('thin'))

def style_header(ws, row, max_col):
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT; cell.fill = HEADER_FILL
        cell.alignment = CENTER; cell.border = BORDER

def style_body(ws, start, end, max_col):
    for r in range(start, end + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = BODY_FONT; cell.alignment = WRAP; cell.border = BORDER

# ═══ Sheet 7: 人天估算标准参考 ═══
ws7 = wb.create_sheet('人天估算标准参考')

ws7.merge_cells('A1:H1')
ws7.cell(row=1, column=1, value='人天估算参考标准与依据').font = TITLE_FONT
ws7.row_dimensions[1].height = 30

# Section A: Methodology
ws7.merge_cells('A3:H3')
ws7.cell(row=3, column=1, value='一、估算方法论').font = Font(name='Arial', size=11, bold=True, color='1F4E79')
ws7.cell(row=3, column=1).fill = LIGHT_BLUE

h1 = ['方法', '定义', '适用场景', '精度']
for i, h in enumerate(h1, 1):
    ws7.cell(row=4, column=i, value=h)
style_header(ws7, 4, 4)

methods = [
    ['类比估算法', '参照同类项目/同类活动的历史实际人天数据', '有历史项目经验的活动', '±30%'],
    ['参数估算法', '基于工作量驱动因子（数据量/节点数/复杂度）× 费率', '可量化的工作包', '±20%'],
    ['专家判断法', '业务专家和技术专家背对背估算后取均值（Delphi法）', '新类型/无先例的工作', '±50%'],
]
for i, r in enumerate(methods, 5):
    for j, v in enumerate(r, 1):
        ws7.cell(row=i, column=j, value=v)
style_body(ws7, 5, 7, 4)

# Section B: Complexity Grading
ws7.merge_cells('A9:H9')
ws7.cell(row=9, column=1, value='二、工作包复杂度分级标准').font = Font(name='Arial', size=11, bold=True, color='1F4E79')
ws7.cell(row=9, column=1).fill = LIGHT_BLUE

ws7.cell(row=10, column=1, value='2.1 数据治理类').font = BOLD_FONT

h2 = ['级别', '典型工作量', '判定标准', '示例']
for i, h in enumerate(h2, 1):
    ws7.cell(row=11, column=i, value=h)
style_header(ws7, 11, 4)

dg_data = [
    ['简单', '3-8人天', '单一数据源，已有结构化数据，仅需格式转换或补全', '字段格式统一、数据补全'],
    ['中等', '10-20人天', '单一数据源但需清洗和标准化，或2-3个数据源整合', '权属数据清洗、联系人整合'],
    ['复杂', '20-40人天', '多数据源整合+数据质量治理+规则定义', '合规规则数字化、样本标注'],
    ['极复杂', '40-80人天', '跨系统/跨部门数据治理+数据模型建设+流程再造', '全渠道数据集构建、知识图谱搭建'],
]
for i, r in enumerate(dg_data, 12):
    for j, v in enumerate(r, 1):
        ws7.cell(row=i, column=j, value=v)
style_body(ws7, 12, 15, 4)

ws7.cell(row=17, column=1, value='2.2 系统开发类').font = BOLD_FONT
for i, h in enumerate(h2, 1):
    ws7.cell(row=18, column=i, value=h)
style_header(ws7, 18, 4)
dev_data = [
    ['简单', '5-15人天', '基于现有系统的配置/脚本开发，无需新功能研发', '规则引擎配置、通知API对接'],
    ['中等', '15-30人天', '新增功能模块开发，有成熟技术方案可参考', 'RPA流程开发、Prompt模板建设'],
    ['复杂', '30-60人天', '新技术栈引入，需要模型训练或算法调优', 'CV模型训练、LLM微调部署'],
    ['极复杂', '60-120人天', '跨系统集成+算法研发+性能优化', '审核Copilot端到端开发'],
]
for i, r in enumerate(dev_data, 19):
    for j, v in enumerate(r, 1):
        ws7.cell(row=i, column=j, value=v)
style_body(ws7, 19, 22, 4)

ws7.cell(row=24, column=1, value='2.3 组织变革类').font = BOLD_FONT
for i, h in enumerate(h2, 1):
    ws7.cell(row=25, column=i, value=h)
style_header(ws7, 25, 4)
org_data = [
    ['简单', '3-5人天', '文档/制度更新，单个部门内部调整', '制度文件修订'],
    ['中等', '5-15人天', '跨部门协调的流程/制度更新', 'RACI更新、KPI设计'],
    ['复杂', '15-30人天', '组织架构调整+角色职责重定义+培训', '权责矩阵全面更新、培训体系搭建'],
    ['极复杂', '30-60人天', '全组织级变革+IT系统配套改造', '人机协同工作模式转型'],
]
for i, r in enumerate(org_data, 26):
    for j, v in enumerate(r, 1):
        ws7.cell(row=i, column=j, value=v)
style_body(ws7, 26, 29, 4)

# Column widths
for ws in [ws7]:
    ws.column_dimensions['A'].width = 16
    ws.column_dimensions['B'].width = 24
    ws.column_dimensions['C'].width = 48
    ws.column_dimensions['D'].width = 36
ws7.freeze_panes = 'A5'

# ─── Save Excel ───
wb.save(SRC)
print(f'Sheet 7 added to: {SRC}')

# ─── Now sanitize the Excel for template ───
# Replace company name in all cells
wb2 = load_workbook(SRC)
for sheet in wb2.sheetnames:
    ws = wb2[sheet]
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and isinstance(cell.value, str):
                cell.value = cell.value.replace('徐工', 'A公司')
                cell.value = cell.value.replace('XCMG', 'Company_A')
                cell.value = cell.value.replace('品牌与文化发展部', '品牌管理部')
                cell.value = cell.value.replace('国际事业部', '海外事业部')

wb2.save(DST)
print(f'Sanitized template Excel: {DST} ({os.path.getsize(DST)} bytes)')

# ─── Also create reference PDF (quick version) ───
# Just copy the existing PDF and note it needs sanitization
# The PDF will be generated by the skill script at runtime
print('Done!')
