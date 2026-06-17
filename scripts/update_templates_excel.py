# -*- coding: utf-8 -*-
"""Generate updated template_analysis.xlsx (7 sheets) matching new SKILL.md"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

SKILL_DIR = r'C:\Users\louji\.claude\skills\ai-process-analyzer'
DST = os.path.join(SKILL_DIR, 'templates', 'template_analysis.xlsx')
wb = Workbook()

# ─── Shared Styles ───
HDR = PatternFill('solid', fgColor='1F4E79')
GREEN = PatternFill('solid', fgColor='C6EFCE')
BLUE = PatternFill('solid', fgColor='BDD7EE')
YELLOW = PatternFill('solid', fgColor='FFF2CC')
LBLUE = PatternFill('solid', fgColor='E8F0FE')
PURPLE = PatternFill('solid', fgColor='E2D9F3')
ORANGE = PatternFill('solid', fgColor='FDE9D9')
GLIGHT = PatternFill('solid', fgColor='D9F2D9')
RED_L = PatternFill('solid', fgColor='FCE4EC')
HF = Font(name='Arial', size=11, bold=True, color='FFFFFF')
BF = Font(name='Arial', size=9.5)
BBF = Font(name='Arial', size=9.5, bold=True)
TF = Font(name='Arial', size=13, bold=True, color='1F4E79')
NF = Font(name='Arial', size=9, italic=True, color='808080')
REDF = Font(name='Arial', size=9.5, bold=True, color='FF0000')
ORGF = Font(name='Arial', size=9.5, bold=True, color='FF8C00')
BLUF = Font(name='Arial', size=9.5, bold=True, color='0070C0')
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(wrap_text=True, vertical='top', horizontal='center')
BORDER = Border(left=Side('thin'), right=Side('thin'), top=Side('thin'), bottom=Side('thin'))

def sh(ws, row, mc):
    for c in range(1, mc + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HF; cell.fill = HDR; cell.alignment = CENTER; cell.border = BORDER

def sb(ws, sr, er, mc):
    for r in range(sr, er + 1):
        for c in range(1, mc + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = BF; cell.alignment = WRAP; cell.border = BORDER

def title_cell(ws, row, text, mc=8):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=mc)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = TF; cell.fill = LBLUE

# ═══════════════════════════════════════
# Sheet 1: AI适配性总览矩阵
# ═══════════════════════════════════════
ws1 = wb.active
ws1.title = 'AI适配性总览矩阵'
h1 = ['节点编号', '活动名称', '流程层级', '所属路径', 'AI适配性', '具体适配原因说明', '替代比例', '综合评分', '建议Agent类型']
for i, h in enumerate(h1, 1):
    ws1.cell(row=1, column=i, value=h)
sh(ws1, 1, 9)

nodes = [
    ['01', '判断资产是否已到期', 'L4任务', '共有', '完全AI驱动',
     '基于到期日期元数据和规则引擎确定性判断，逻辑完全可编程化，无主观判断需求。',
     '95-100%', 4.8, '协调类Agent\n(事件触发)'],
    ['02', '发起下架申请', 'L4任务', '路径B', 'AI辅助+人类决策',
     'AI自动检测触发条件并预填表单，但下架决策涉及业务判断和责任归属，需需求方确认。',
     '60-80%', 3.8, '对话类Agent\n(交互辅助)'],
    ['03', '判断资产权属', 'L4任务', '路径B', 'AI辅助+人类决策',
     '知识图谱自动推理权属归属，常规资产准确率高，历史遗留/跨部门资产需人工介入。',
     '70-90%', 3.6, '审查类Agent\n(规则驱动)'],
    ['04', '分管领导审核', 'L4任务', '路径B', 'AI辅助+人类决策',
     'AI生成审核摘要与风险评级，但分管领导承担管理责任，最终签批必须由人完成。',
     '30-50%', 2.8, '审查类Agent\n(决策辅助)'],
    ['05', '资产管理员审核', 'L4任务', '路径B', 'AI辅助+人类决策',
     'AI进行权属交叉验证与合规预检，管理员确认审核结论、处理异常标记。',
     '40-60%', 3.2, '审查类Agent\n(规则+置信度)'],
    ['06', '部门主管审核', 'L4任务', '路径B', 'AI辅助+人类决策',
     'AI评估业务影响范围并推荐是否需要法务介入，部门主管做最终决策。',
     '30-50%', 2.9, '审查类Agent\n(风险评分)'],
    ['07', '执行下架操作', 'L5操作步骤', '路径B', '完全AI驱动',
     'RPA自动执行系统内资产状态变更/权限回收/链接失效，基于明确规则无主观判断。',
     '85-95%', 4.5, '操作类Agent\n(技能编排)'],
    ['08', '资产自动下架', 'L5操作步骤', '路径A', '完全AI驱动',
     '系统自动执行，AI增强预测性排期/批量优化/下架日志生成，无需人工干预。',
     '95-100%', 4.9, '协调类Agent\n(事件驱动)'],
    ['09', '发送下架通知', 'L4任务', '共有', '完全AI驱动',
     'AI根据使用方画像生成个性化通知，多渠道自动分发并跟踪回执。',
     '90-100%', 4.6, '操作类Agent\n(自动执行)'],
    ['10', '全渠道清查执行', 'L3子流程', '共有', 'AI辅助+人类决策',
     'CV扫描公开渠道定位资产，私域渠道需人工协调，"相似但不一致"需人工判断。',
     '50-70%', 3.4, '操作类Agent\n(browser agent)'],
    ['11', '结果验证', 'L4任务', '共有', 'AI辅助+人类决策',
     'AI自动巡检+截图比对验证，高风险资产人工抽检复核。',
     '60-80%', 3.5, '审查类Agent\n(置信度评估)'],
    ['12', '处置流程', 'L3子流程', '共有', 'AI辅助+人类决策',
     'AI推荐处置策略并预测资产剩余价值，处置决策涉及长期业务影响需人工审批。',
     '40-60%', 3.1, '计划类Agent\n(策略生成)'],
    ['13', '合规稽查流程', 'L2核心流程', '共有', 'AI辅助+人类决策',
     'AI持续监控+异常检测输出报告草稿，合规判定主观因素需人工确认。',
     '50-70%', 3.7, '审查类Agent\n(合规防线)'],
]

for i, r in enumerate(nodes, 2):
    for j, v in enumerate(r, 1):
        ws1.cell(row=i, column=j, value=v)
sb(ws1, 2, 14, 9)

# Adaptability color coding
for r in range(2, 15):
    cell = ws1.cell(row=r, column=5)
    val = str(cell.value or '')
    if '完全AI' in val:
        cell.fill = GREEN; cell.font = Font(name='Arial', size=9.5, bold=True, color='006100')
    elif 'AI辅助' in val:
        cell.fill = BLUE

ws1.column_dimensions['A'].width = 10
ws1.column_dimensions['B'].width = 28
ws1.column_dimensions['C'].width = 12
ws1.column_dimensions['D'].width = 10
ws1.column_dimensions['E'].width = 18
ws1.column_dimensions['F'].width = 50
ws1.column_dimensions['G'].width = 10
ws1.column_dimensions['H'].width = 10
ws1.column_dimensions['I'].width = 18
ws1.freeze_panes = 'A2'

# ═══════════════════════════════════════
# Sheet 2: AI能力-活动详细映射
# ═══════════════════════════════════════
ws2 = wb.create_sheet('AI能力-活动详细映射')
cap_names = ['规则\n引擎', 'NLP', 'CV', 'OCR', '预测\n分析', '知识\n图谱', 'RPA', '异常\n检测', '推荐\n引擎', '流程\n挖掘', 'LLM']
h2 = ['节点编号', '活动名称'] + cap_names + ['主要AI能力说明', '辅助AI能力说明', '建议Agent类型']
for i, h in enumerate(h2, 1):
    ws2.cell(row=1, column=i, value=h)
sh(ws2, 1, 15)

m = {
    '01': ['P','','','','S','','','','','',''], '02': ['P','S','','S','','S','','','','','S'],
    '03': ['','','','','','P','','','','','S'], '04': ['','S','','','','','','','','','P'],
    '05': ['S','','','','','P','','S','','','S'], '06': ['','S','','','S','','','','S','','P'],
    '07': ['P','','','','','','P','','','',''], '08': ['P','','','','S','','P','','','',''],
    '09': ['','P','','','','','','','S','','S'], '10': ['','','P','P','','S','','','','',''],
    '11': ['','S','P','P','','','','S','','',''], '12': ['S','','','','P','S','','','P','','S'],
    '13': ['S','S','P','P','P','S','','P','','S','S'],
}
agents = ['协调类', '对话类', '审查类', '审查类', '审查类', '审查类', '操作类', '协调类', '操作类', '操作类', '审查类', '计划类', '审查类']

for i, nid in enumerate(['01','02','03','04','05','06','07','08','09','10','11','12','13'], 2):
    ws2.cell(row=i, column=1, value=nid)
    ws2.cell(row=i, column=2, value=nodes[i-2][1])
    for j, v in enumerate(m[nid], 3):
        cell = ws2.cell(row=i, column=j, value=v if v else '')
        cell.alignment = CENTER
        if v == 'P':
            cell.font = Font(name='Arial', size=10, bold=True, color='006100')
        elif v == 'S':
            cell.font = Font(name='Arial', size=10, color='0070C0')
    ws2.cell(row=i, column=14, value=nodes[i-2][6])  # primary abilities
    ws2.cell(row=i, column=15, value=nodes[i-2][6])  # secondary (template placeholder)
    ws2.cell(row=i, column=16, value=agents[i-2])
sb(ws2, 2, 14, 16)

ws2.column_dimensions['A'].width = 10; ws2.column_dimensions['B'].width = 28
for cl in range(3, 14):
    ws2.column_dimensions[get_column_letter(cl)].width = 11
ws2.column_dimensions['N'].width = 35; ws2.column_dimensions['O'].width = 35
ws2.column_dimensions['P'].width = 14
ws2.freeze_panes = 'A2'

# ═══════════════════════════════════════
# Sheet 3: 实施路线图（双轨并行+Agent建设顺序）
# ═══════════════════════════════════════
ws3 = wb.create_sheet('AI赋能流程链路与实施路线图')
ws3.merge_cells('A1:J1')
ws3.cell(row=1, column=1, value='AI赋能实施路线图 —— 双轨并行 + 五类Agent建设顺序').font = TF
ws3.merge_cells('A2:J2')
ws3.cell(row=2, column=1, value='轨道A（自动化轨）：规则引擎+RPA，快速见效 | 轨道B（AI基建轨）：知识图谱+CV+LLM，构建数据基础 | Agent建设顺序：协调类/操作类（先行）→ 审查类/对话类（跟随）→ 计划类（最后）').font = Font(name='Arial', size=9, bold=True, color='1F4E79')
ws3.cell(row=2, column=1).fill = LBLUE

h3 = ['阶段', '轨道', '优先级', 'Agent类型', '重构后活动链路', 'AI赋能说明', '实施周期', '前置依赖', '预估人天', '预期效果KPI']
for i, h in enumerate(h3, 1):
    ws3.cell(row=3, column=i, value=h)
sh(ws3, 3, 10)

roadmap = [
    ['Phase 1\n快速见效\n(第1-2月)', '轨道A\n自动化', 'P0', '协调类Agent',
     '01-到期检测→08-自动执行', '规则引擎自动检测到期，触发自动下架', '第1个月',
     '资产期限字段100%覆盖', '15-25', '人工耗时-95%'],
    ['', '轨道A', 'P0', '操作类Agent',
     '09-个性化通知分发', 'NLP生成通知，多渠道自动分发', '第1-2月',
     '通知渠道API就绪', '10-15', '通知效率+80%'],
    ['', '轨道A', 'P0', '对话类Agent',
     '02-触发检测→预填申请', 'AI监控上游流程，自动预填申请', '第1-2月',
     '上游流程接口打通', '15-20', '申请准备-70%'],
    ['Phase 2\n能力扩展\n(第3-5月)', '轨道A', 'P1', '操作类Agent',
     '07-自动执行下架操作', 'RPA自动状态变更+权限回收', '第2-3月',
     '审批系统接口', '20-30', '执行周期从天到分钟'],
    ['', '轨道B\nAI基建', 'P1', '审查类Agent',
     '03-知识图谱权属推理', '自动推理权属归属，标记争议', '第3-4月',
     '资产元数据治理', '50-70', '自动化处理率>70%'],
    ['', '轨道B', 'P1', '操作类Agent',
     '10-CV渠道清查', 'CV扫描公开渠道定位资产', '第3-5月',
     '样本数据集构建', '40-60', '人工清查-60%'],
    ['Phase 3\n价值深化\n(第5-8月)', '轨道A', 'P2', '审查类Agent',
     '11-自动巡检验证', '截图比对+证据链生成', '第4-6月',
     '渠道监控能力', '25-35', '高风险100%覆盖'],
    ['', '轨道B', 'P2', '审查类Agent',
     '13-合规监控+告警', '7×24监控+违规模式发现', '第5-7月',
     '合规规则库', '40-60', '稽查周期-60%'],
    ['', '轨道B', 'P2', '计划类Agent',
     '12-处置策略推荐', '基于画像推荐处置策略', '第6-8月',
     '处置历史数据', '20-30', '处置效率+50%'],
    ['Phase 4\n全面智能\n(第7-12月)', '轨道B', 'P3', '审查类Agent',
     '04/05/06-审核Copilot', 'AI摘要+风险评级+法务推荐', '第7-10月',
     'LLM部署+合规规则库', '90-125', '审核时间-50%'],
    ['', '轨道B', 'P3', '计划类Agent',
     '12-处置策略推荐(深化)', 'AI全流程处置优化', '第9-12月',
     '推荐模型训练', '20-30', '处置效率+50%'],
]
for i, r in enumerate(roadmap, 4):
    for j, v in enumerate(r, 1):
        ws3.cell(row=i, column=j, value=v)
sb(ws3, 4, 14, 10)

for r in range(4, 15):
    pri = str(ws3.cell(row=r, column=3).value or '')
    if pri == 'P0': ws3.cell(row=r, column=3).font = REDF
    elif pri == 'P1': ws3.cell(row=r, column=3).font = ORGF
    elif pri == 'P2': ws3.cell(row=r, column=3).font = BLUF

ws3.column_dimensions['A'].width = 16; ws3.column_dimensions['B'].width = 12
ws3.column_dimensions['C'].width = 8; ws3.column_dimensions['D'].width = 14
ws3.column_dimensions['E'].width = 30; ws3.column_dimensions['F'].width = 40
ws3.column_dimensions['G'].width = 10; ws3.column_dimensions['H'].width = 28
ws3.column_dimensions['I'].width = 12; ws3.column_dimensions['J'].width = 24
ws3.freeze_panes = 'A4'

# ═══════════════════════════════════════
# Sheet 4: 数据就绪度评估（同之前）
# ═══════════════════════════════════════
ws4 = wb.create_sheet('数据就绪度评估')
h4 = ['节点编号', '活动名称', '所需数据项', '数据来源/系统', '当前状态', '治理工作量预估', '数据Owner责任部门', '备注/风险']
for i, h in enumerate(h4, 1):
    ws4.cell(row=1, column=i, value=h)
sh(ws4, 1, 8)

d4 = [
    ['01', '到期判断', '资产期限字段', '资产平台', '需治理', '5-10人天', '品牌管理部', '核心前置条件'],
    ['02', '发起申请', '触发条件规则/上游接口', '上游流程', '需新建', '15-25人天', '品牌管理部+IT', ''],
    ['03', '权属判断', '资产元数据/图谱', '资产平台', '需治理', '20-30人天', '品牌管理部+分子公司', ''],
    ['04', '领导审核', '审核记录/合规规则', '审批系统', '需治理', '10-15人天', '品牌管理部', ''],
    ['05', '管理员审核', '权属数据/合规规则', '资产平台', '需治理', '15-20人天', '品牌管理部+法务', ''],
    ['06', '主管审核', '影响范围数据/案例库', '业务报表', '需新建', '20-30人天', '品牌管理部+法务', ''],
    ['07', '执行下架', '状态变更规则/API', '资产平台', '需治理', '15-20人天', '品牌管理部+IT', 'API评估'],
    ['08', '自动下架', '到期规则配置', '资产平台', '已有', '3-5人天', '资产管理员', '已有功能增强'],
    ['09', '发送通知', '联系人信息/渠道API', '企业通讯录', '需治理', '10-15人天', '品牌管理部+IT', ''],
    ['10', '渠道清查', '渠道样本/CV系统', '各渠道平台', '需新建', '40-60人天', '品牌管理部+IT+渠道方', '最高难度'],
    ['11', '结果验证', '验证截图/比对基线', 'CV系统', '需新建', '25-35人天', '品牌管理部+IT', ''],
    ['12', '处置流程', '处置规则/历史数据', '处置系统', '需新建', '20-30人天', '品牌管理部+法务', ''],
    ['13', '合规稽查', '合规规则库/监控系统', '合规系统', '需新建', '30-50人天', '品牌管理部+法务+IT', '规则数字化难度'],
]
for i, r in enumerate(d4, 2):
    for j, v in enumerate(r, 1):
        ws4.cell(row=i, column=j, value=v)
sb(ws4, 2, 14, 8)

for r in range(2, 15):
    cell = ws4.cell(row=r, column=5)
    v = str(cell.value or '')
    if '已有' in v: cell.fill = GREEN; cell.font = Font(name='Arial', size=9.5, bold=True, color='006100')
    elif '需治理' in v: cell.fill = YELLOW
    elif '需新建' in v: cell.fill = RED_L

ws4.column_dimensions['A'].width = 10; ws4.column_dimensions['B'].width = 28
ws4.column_dimensions['C'].width = 26; ws4.column_dimensions['D'].width = 20
ws4.column_dimensions['E'].width = 14; ws4.column_dimensions['F'].width = 26
ws4.column_dimensions['G'].width = 28; ws4.column_dimensions['H'].width = 26
ws4.freeze_panes = 'A2'

# ═══════════════════════════════════════
# Sheet 5: 投入产出与人机责任矩阵（新增风险等级列）
# ═══════════════════════════════════════
ws5 = wb.create_sheet('投入产出与人机责任矩阵')
h5 = ['节点', '活动名称', 'AI适配性', '年处理量', '当前人天\n(分/次)', '当前年\n总人天', 'AI后年\n总人天',
      '年节省\n人天', 'AI决策边界', '人类保留权力', '人机协作模式', '风险等级']
for i, h in enumerate(h5, 1):
    ws5.cell(row=1, column=i, value=h)
sh(ws5, 1, 12)

r5 = [
    ['01','到期判断','完全AI',200,3,12.5,0.5,12.0,'自主判定到期','异常驳回(<1%)','全自动+申诉','🟩绿色'],
    ['02','发起申请','AI辅助',150,30,9.4,1.6,7.8,'检测触发+预填','确认发起+补充','起草→确认→提交','🟩绿色'],
    ['03','权属判断','AI辅助',150,10,3.1,0.9,2.2,'推理标记明确','存疑确认','推理→人工争议','🟨黄色'],
    ['04','领导审核','AI辅助',80,15,2.5,1.3,1.2,'生成摘要+评级','管理责任+签批','准备→签批','🟨黄色'],
    ['05','管理员审核','AI辅助',120,20,5.0,2.0,3.0,'验证+预检+标记','确认+处理异常','预检→核准','🟨黄色'],
    ['06','主管审核','AI辅助',80,15,2.5,1.2,1.3,'影响评估+推荐','最终决策+法务','报告→决策','🟨黄色'],
    ['07','执行下架','完全AI',120,20,5.0,0.3,4.7,'自动状态变更','系统异常介入','全自动+监控','🟩绿色'],
    ['08','自动下架','完全AI',50,0,0,0,0,'自动触发+排期','零人工','全自动','🟩绿色'],
    ['09','发送通知','完全AI',200,15,6.3,0.5,5.8,'生成+分发+追踪','拒收处理','全自动+异常','🟩绿色'],
    ['10','渠道清查','AI辅助',120,120,30.0,7.5,22.5,'CV扫描+清单','私域协调+争议','扫描→人工→报告','🟨黄色'],
    ['11','结果验证','AI辅助',120,30,7.5,2.0,5.5,'截图比对+证据','高风险抽检','验证→抽检','🟩绿色'],
    ['12','处置流程','AI辅助',120,45,11.3,5.0,6.3,'推荐策略+评估','最终审批+签批','推荐→决策','🟧橙色'],
    ['13','合规稽查','AI辅助',4,480,4.0,1.0,3.0,'7×24监控+草稿','主观判定+签批','监控→审查→签批','🟧橙色'],
]
for i, r in enumerate(r5, 2):
    for j, v in enumerate(r, 1):
        ws5.cell(row=i, column=j, value=v)
sb(ws5, 2, 14, 12)

for r in range(2, 15):
    cell = ws5.cell(row=r, column=3)
    v = str(cell.value or '')
    if '完全AI' in v: cell.fill = GREEN; cell.font = Font(name='Arial', size=9.5, bold=True, color='006100')
    elif 'AI辅助' in v: cell.fill = BLUE
    rl = str(ws5.cell(row=r, column=12).value or '')
    if '🟥' in rl: ws5.cell(row=r, column=12).fill = RED_L
    elif '🟧' in rl: ws5.cell(row=r, column=12).fill = ORANGE
    elif '🟨' in rl: ws5.cell(row=r, column=12).fill = YELLOW
    elif '🟩' in rl: ws5.cell(row=r, column=12).fill = GLIGHT

ws5.column_dimensions['A'].width = 8; ws5.column_dimensions['B'].width = 24
ws5.column_dimensions['C'].width = 10; ws5.column_dimensions['D'].width = 10
ws5.column_dimensions['E'].width = 12; ws5.column_dimensions['F'].width = 10
ws5.column_dimensions['G'].width = 10; ws5.column_dimensions['H'].width = 10
ws5.column_dimensions['I'].width = 28; ws5.column_dimensions['J'].width = 26
ws5.column_dimensions['K'].width = 24; ws5.column_dimensions['L'].width = 12
ws5.freeze_panes = 'A3'

# ═══════════════════════════════════════
# Sheet 6: 后续落地行动计划（五类Agent + 持续优化）
# ═══════════════════════════════════════
ws6 = wb.create_sheet('AI赋能后续落地行动计划')

title_cell(ws6, 1, '一、AI Agent设计与落地 — 五类Agent体系', 8)
h6 = ['Agent类型', '覆盖节点', '核心定位', 'UI形态', '建设要素', '责任部门', '对接人岗位', '完成时限']
for i, h in enumerate(h6, 1):
    ws6.cell(row=2, column=i, value=h)
sh(ws6, 2, 8)

agents6 = [
    ['协调类Agent', '01, 08, 09', '自动化编排中枢\n跨系统协同调度', '后台', '消息Gateway\n事件驱动\n定时任务',
     '品牌管理部+IT', '品牌部：资产管理员\nIT：系统集成工程师', 'Phase 1\n(第2个月)'],
    ['操作类Agent', '07, 09, 10, 11', '高效执行终端\n受控数字员工', '协同办公区', '网页定位(browser agent)\n技能编排\n人机协作\n安全拦截',
     '品牌管理部+IT+渠道方', '品牌部：数字营销专员\nIT：RPA开发工程师', 'Phase 2\n(第4个月)'],
    ['审查类Agent', '03, 04, 05, 06, 13', '合规防线\n决策助手', '后台', '规则驱动\n置信度评估\n风险评分',
     '品牌管理部+法务', '品牌部：部门主管\n法务部：合规主管\nIT：算法工程师', 'Phase 2-3\n(第6个月)'],
    ['对话类Agent', '02', '友好用户助手\n灵活交互', 'ChatBot', '意图识别\nRAG集成\nMCP工具集成\n人设与动态记忆',
     '品牌管理部+IT', '品牌部：品牌传播专员\nIT：AI应用开发', 'Phase 3\n(第7个月)'],
    ['计划类Agent', '12', '复杂场景逻辑中枢\n高效策略生成', '后台', '任务分解\nRAG\n自省评估\n动态重规划',
     '品牌管理部+法务', '品牌部：资产管理员\n法务部：合规主管', 'Phase 4\n(第10个月)'],
]
for i, r in enumerate(agents6, 3):
    for j, v in enumerate(r, 1):
        ws6.cell(row=i, column=j, value=v)
sb(ws6, 3, 7, 8)

# Agent colors
acolors = {'协调类': PURPLE, '操作类': GLIGHT, '审查类': BLUE, '对话类': ORANGE, '计划类': YELLOW}
for r in range(3, 8):
    atype = str(ws6.cell(row=r, column=1).value or '')
    for key, fill in acolors.items():
        if key in atype:
            ws6.cell(row=r, column=1).fill = fill
            break

# Section B: 数据治理工作包
title_cell(ws6, 9, '二、数据治理工作包', 8)
h6b = ['工作包编号', '工作包名称', '覆盖节点', '具体工作内容', '责任部门', '对接人岗位', '预估人天', '完成时限']
for i, h in enumerate(h6b, 1):
    ws6.cell(row=10, column=i, value=h)
sh(ws6, 10, 8)

dg6 = [
    ['DG01','资产期限字段规范化','01,08','清查存量期限→统一格式→补全→建立校验','品牌管理部','资产管理员+信息化专员','5-10','第1个月'],
    ['DG02','资产权属数据清洗','03,05','清洗历史归属→确认跨部门资产→建权属标准','品牌管理部+分子公司','资产管理员+分子公司对接人','20-30','第1-2月'],
    ['DG03','联系人数据整合','09','整合邮箱/企微→建偏好标签→API对接','品牌管理部+IT','品牌传播专员+系统集成','10-15','第1-2月'],
    ['DG04','合规规则数字化','05,06,13','品牌规范→可执行规则→法务审核→版本管理','品牌管理部+法务','品牌规范主管+合规主管','15-25','第1-3月'],
    ['DG05','渠道样本数据集','10,11','全渠道梳理→公开爬取→标注1000+张→分级','品牌管理部+IT+渠道方','数字营销专员+标注团队','40-60','第2-4月'],
    ['DG06','处置历史数据录入','12','回溯6个月→结构化录入→分类字典','品牌管理部+法务','资产管理员+合规主管','20-30','第3-6月'],
]
for i, r in enumerate(dg6, 11):
    for j, v in enumerate(r, 1):
        ws6.cell(row=i, column=j, value=v)
sb(ws6, 11, 16, 8)
ws6.cell(row=17, column=1, value='合计').font = BBF
ws6.cell(row=17, column=7, value='110-170').font = BBF
ws6.cell(row=17, column=7).fill = YELLOW

# Section C: 权责矩阵固化
title_cell(ws6, 19, '三、权责矩阵更新与固化（三步走）', 8)
h6c = ['步骤', '工作项', '具体内容', '责任部门/人', '输出物', '完成时限']
for i, h in enumerate(h6c, 1):
    ws6.cell(row=20, column=i, value=h)
sh(ws6, 20, 6)

rm6 = [
    ['第一步\n现状梳理','RACI现状梳理','梳理当前流程RACI表','品牌部流程Owner+顾问','《现状RACI表V1.0》','第1个月'],
    ['','AI介入点标注','标注AI介入位置和深度','AI工程师+流程Owner','《AI介入点标注图》','第1个月'],
    ['第二步\n目标设计','人机RACI设计','设计AI赋能后人机协同RACI','AI工程师+流程Owner+法务','《AI赋能RACI表V1.0》','第2个月'],
    ['','考核指标更新','新增AI准确率/回退率等KPI','品牌部绩效管理员','《AI赋能KPI-KCP表》','第3个月'],
    ['第三步\n制度固化','制度发文','更新管理细则纳入权责矩阵','品牌部制度岗+法务','《管理细则V2.0》','第4-5月'],
    ['','培训宣贯','审核角色AI协作培训','培训专员+AI工程师+HR','《AI协作培训材料》','第5个月'],
    ['','运行监控','月度AI运行报告机制','资产管理员+流程Owner','《AI运行月报模板》','第6个月起'],
]
for i, r in enumerate(rm6, 21):
    for j, v in enumerate(r, 1):
        ws6.cell(row=i, column=j, value=v)
sb(ws6, 21, 27, 6)

# Section D: 费用管理
title_cell(ws6, 29, '四、AI能力消耗费用记录与分析', 8)
h6d = ['管理维度', '管理要求', '责任部门/人', '工具/方法', '频率']
for i, h in enumerate(h6d, 1):
    ws6.cell(row=30, column=i, value=h)
sh(ws6, 30, 5)

cost6 = [
    ['API调用计量','记录Token消耗/响应时间/调用方','IT部门(AI平台运维)','AI网关日志','实时'],
    ['费用分摊','按部门+节点+能力维度统计','财务部+IT部门','费用标签体系','月度'],
    ['成本优化','分析趋势+识别异常+优化Prompt','IT部门(AI算法团队)','调用趋势看板','双周'],
    ['ROI回顾','AI费用vs节省人天/风险降低对比','流程Owner+财务部','ROI仪表盘','季度'],
    ['预算规划','基于历史预测并纳入年度预算','品牌部(预算岗)','费用预测模型','年度'],
]
for i, r in enumerate(cost6, 31):
    for j, v in enumerate(r, 1):
        ws6.cell(row=i, column=j, value=v)
sb(ws6, 31, 35, 5)

# Section E: 持续优化机制
title_cell(ws6, 37, '五、持续优化机制', 8)
h6e = ['机制', '说明', '责任部门/人', '频率', '输出物']
for i, h in enumerate(h6e, 1):
    ws6.cell(row=38, column=i, value=h)
sh(ws6, 38, 5)

opt6 = [
    ['Bad Case库','收集上线首月Agent失败案例，建立缺陷知识库','品牌部资产管理员','持续+月度复盘','《Bad Case库》'],
    ['快速更新','业务人员在后台更新逻辑判定规则','品牌部业务专家','按需','规则更新日志'],
    ['指标评估','对比效率与准确率指标','品牌部+IT','月度','《AI运行月报》'],
    ['效果复盘','Agent运行+ROI回顾+能力规划','流程Owner+财务','季度','《季度效果评估》'],
]
for i, r in enumerate(opt6, 39):
    for j, v in enumerate(r, 1):
        ws6.cell(row=i, column=j, value=v)
sb(ws6, 39, 42, 5)

ws6.column_dimensions['A'].width = 16; ws6.column_dimensions['B'].width = 22
ws6.column_dimensions['C'].width = 28; ws6.column_dimensions['D'].width = 30
ws6.column_dimensions['E'].width = 30; ws6.column_dimensions['F'].width = 28
ws6.column_dimensions['G'].width = 16; ws6.column_dimensions['H'].width = 16
ws6.freeze_panes = 'A3'

# ═══════════════════════════════════════
# Sheet 7: 人天估算标准参考（保持原样）
# ═══════════════════════════════════════
ws7 = wb.create_sheet('人天估算标准参考')
title_cell(ws7, 1, '人天估算参考标准与依据', 4)
title_cell(ws7, 3, '一、估算方法论', 4)
h7 = ['方法', '定义', '适用场景', '精度']
for i, h in enumerate(h7, 1): ws7.cell(row=4, column=i, value=h)
sh(ws7, 4, 4)

m7 = [
    ['类比估算法','参照同类项目历史实际人天数据','有历史经验的活动','±30%'],
    ['参数估算法','基于工作量驱动因子×单位费率','可量化的工作包','±20%'],
    ['专家判断法','Delphi法专家背对背估算取均值','新类型/无先例','±50%'],
]
for i, r in enumerate(m7, 5):
    for j, v in enumerate(r, 1): ws7.cell(row=i, column=j, value=v)
sb(ws7, 5, 7, 4)

title_cell(ws7, 9, '二、工作包复杂度分级标准', 4)
sections = [
    (10, '2.1 数据治理类',
     [['简单','3-8人天','单一数据源，已有结构化','字段格式统一'],
      ['中等','10-20人天','2-3数据源整合','权属数据清洗'],
      ['复杂','20-40人天','多源+治理+规则','合规规则数字化'],
      ['极复杂','40-80人天','跨系统+数据模型','知识图谱搭建']]),
    (17, '2.2 系统开发类',
     [['简单','5-15人天','现有系统配置','规则引擎配置'],
      ['中等','15-30人天','新功能模块','RPA开发'],
      ['复杂','30-60人天','新技术栈+模型','CV模型训练'],
      ['极复杂','60-120人天','跨系统+算法','审核Copilot']]),
    (24, '2.3 组织变革类',
     [['简单','3-5人天','单个部门内部调整','制度修订'],
      ['中等','5-15人天','跨部门协调','RACI更新'],
      ['复杂','15-30人天','架构调整+培训','权责矩阵更新'],
      ['极复杂','30-60人天','全组织级变革','人机协同转型']]),
]
for sec, label, rows in sections:
    ws7.cell(row=sec, column=1, value=label).font = BBF
    for i, h in enumerate(h7, 1): ws7.cell(row=sec+1, column=i, value=h)
    sh(ws7, sec+1, 4)
    for i, r in enumerate(rows, sec+2):
        for j, v in enumerate(r, 1): ws7.cell(row=i, column=j, value=v)
    sb(ws7, sec+2, sec+5, 4)

ws7.column_dimensions['A'].width = 16; ws7.column_dimensions['B'].width = 24
ws7.column_dimensions['C'].width = 38; ws7.column_dimensions['D'].width = 28
ws7.freeze_panes = 'A5'

# ─── Save ───
wb.save(DST)
print(f'Template Excel saved: {DST} ({os.path.getsize(DST)} bytes)')
