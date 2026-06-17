# -*- coding: utf-8 -*-
"""Generate updated template_report.pdf matching new SKILL.md (11 chapters, 5 appendices, Agent blueprint)"""
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.colors import HexColor, white
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import os

FONT_DIR = 'C:/Windows/Fonts'
YaHei = None
for ttc, name in [('msyh.ttc','YaHei'),('msyhbd.ttc','YaHeiBold')]:
    p = os.path.join(FONT_DIR, ttc)
    if os.path.exists(p):
        try:
            pdfmetrics.registerFont(TTFont(name, p, subfontIndex=0))
            globals()[name] = name
        except: pass
F = 'YaHei' if YaHei else 'Helvetica'
FB = 'YaHeiBold' if YaHei else 'Helvetica-Bold'

PRI = HexColor('#1F4E79')
SEC = HexColor('#2E75B6')
GRAY = HexColor('#808080')
LBLUE = HexColor('#E8F0FE')
MARGIN = 2.0*cm
PW, PH = A4
CO = "A公司"
DP = "品牌管理部"

sT = ParagraphStyle('T', fontName=FB, fontSize=26, leading=36, textColor=PRI, alignment=TA_CENTER)
sSub = ParagraphStyle('S', fontName=F, fontSize=13, leading=18, textColor=SEC, alignment=TA_CENTER)
sInfo = ParagraphStyle('I', fontName=F, fontSize=10, leading=14, textColor=HexColor('#333'), alignment=TA_CENTER)
sH1 = ParagraphStyle('H1', fontName=FB, fontSize=16, leading=22, textColor=PRI, spaceBefore=16, spaceAfter=8)
sH2 = ParagraphStyle('H2', fontName=FB, fontSize=12, leading=17, textColor=SEC, spaceBefore=10, spaceAfter=6)
sH3 = ParagraphStyle('H3', fontName=FB, fontSize=11, leading=15, textColor=HexColor('#333'), spaceBefore=6, spaceAfter=4)
sB = ParagraphStyle('B', fontName=F, fontSize=9.5, leading=15, textColor=HexColor('#333'), spaceAfter=4, alignment=TA_JUSTIFY)
sBb = ParagraphStyle('Bb', fontName=FB, fontSize=9.5, leading=15, textColor=HexColor('#333'), spaceAfter=2)
sSm = ParagraphStyle('Sm', fontName=F, fontSize=8, leading=11, textColor=GRAY)
sC = ParagraphStyle('C', fontName=F, fontSize=8, leading=12, textColor=HexColor('#333'))
sCb = ParagraphStyle('Cb', fontName=FB, fontSize=8, leading=12, textColor=HexColor('#333'))
sHC = ParagraphStyle('HC', fontName=FB, fontSize=8.5, leading=12, textColor=white)
sCT = ParagraphStyle('CT', fontName=FB, fontSize=22, leading=30, textColor=SEC, alignment=TA_CENTER)

def H1(t): return [Paragraph(t, sH1)]
def H2(t): return [Paragraph(t, sH2)]
def H3(t): return [Paragraph(t, sH3)]
def P(t, s=sB): return [Paragraph(t, s)]
def Pb(t): return [Paragraph(f'<b>{t}</b>', sBb)]
def sp(h=6): return [Spacer(1, h)]

def mt(data, cw, hr=1):
    t = Table(data, colWidths=cw, repeatRows=hr)
    cmds = [('FONTNAME',(0,0),(-1,-1),F),('FONTSIZE',(0,0),(-1,-1),8),
            ('VALIGN',(0,0),(-1,-1),'TOP'),('LEFTPADDING',(0,0),(-1,-1),4),
            ('RIGHTPADDING',(0,0),(-1,-1),4),('TOPPADDING',(0,0),(-1,-1),3),
            ('BOTTOMPADDING',(0,0),(-1,-1),3),('GRID',(0,0),(-1,-1),0.5,HexColor('#BFBFBF')),
            ('BACKGROUND',(0,0),(-1,hr-1),PRI),('TEXTCOLOR',(0,0),(-1,hr-1),white)]
    for i in range(hr, len(data)):
        if i%2==0: cmds.append(('BACKGROUND',(0,i),(-1,i),LBLUE))
    t.setStyle(TableStyle(cmds))
    return t

def hf(canvas, doc):
    if doc.page>1:
        canvas.saveState()
        canvas.setStrokeColor(PRI); canvas.setLineWidth(0.5)
        canvas.line(MARGIN, PH-1.2*cm, PW-MARGIN, PH-1.2*cm)
        canvas.setFont(F, 7); canvas.setFillColor(GRAY)
        canvas.drawString(MARGIN, PH-1.0*cm, f'{CO} 品牌数字化资产项目')
        canvas.drawRightString(PW-MARGIN, PH-1.0*cm, 'AI适配性分析报告 | 模板V2.0')
        canvas.setFont(F, 8)
        canvas.drawCentredString(PW/2, 0.8*cm, f'- {doc.page} -')
        canvas.restoreState()

out = r'C:\Users\louji\.claude\skills\ai-process-analyzer\templates\template_report.pdf'
doc = SimpleDocTemplate(out, pagesize=A4, leftMargin=MARGIN, rightMargin=MARGIN,
                        topMargin=2.5*cm, bottomMargin=2.0*cm, title='AI适配性分析报告模板')
story = []

# ── Cover ──
story.append(Spacer(1, 80))
story.append(Paragraph(f'{CO} 品牌数字化资产下架管理流程', sT))
story.append(Spacer(1, 8))
story.append(Paragraph('AI适配性分析报告', sCT))
story.append(Spacer(1, 16))
story.append(Paragraph('基于AI First原则 + Agent蓝图设计方法论', sSub))
story.append(Spacer(1, 40))
story.append(Paragraph('模板版本：V2.0（脱敏示例）', sInfo))
story.append(Paragraph('日期：2026年6月', sInfo))
story.append(Spacer(1, 60))
story.append(Paragraph(f'{CO}  |  {DP}', ParagraphStyle('O', fontName=FB, fontSize=12, leading=16, textColor=PRI, alignment=TA_CENTER)))
story.append(Paragraph('【内部文档·注意保密】', ParagraphStyle('C2', fontName=F, fontSize=9, color=HexColor('#CC0000'), alignment=TA_CENTER)))
story.append(PageBreak())

# ── TOC ──
story.append(Paragraph('目  录', ParagraphStyle('TC', fontName=FB, fontSize=18, leading=26, textColor=PRI, alignment=TA_CENTER, spaceAfter=16)))
toc = [[Paragraph('章', sHC), Paragraph('标题', sHC), Paragraph('页', sHC)]]
items = [('1','执行摘要'),('2','流程概述与L1-L5分解'),('3','三维度评估总览'),('4','AI适配性分析总览'),
         ('5','逐节点详细分析'),('6','AI能力映射矩阵'),('7','Agent蓝图设计'),('8','实施路线图'),
         ('9','数据就绪度评估'),('10','投入产出与人机责任'),('11','风险与持续优化'),
         ('A','评估方法详细说明'),('B','人天估算标准'),('C','五类Agent术语表'),('D','参考文档'),('E','版本记录')]
for ch, title in items:
    toc.append([Paragraph(ch, sCb), Paragraph(title, sC), Paragraph('-', sC)])
story.append(mt(toc, [30, 280, 30]))
story.append(PageBreak())

# ── Ch1: Executive Summary ──
story.extend(H1('第1章  执行摘要'))
story.extend(P(f'本报告基于AI First原则和Agent蓝图设计方法论，对{CO}《品牌数字化资产下架管理流程》进行系统性AI适配性评估。识别流程活动节点中AI技术的介入机会，设计五类Agent蓝图，为品牌数字化资产管理平台的智能化升级提供决策依据。'))

story.extend(H2('核心发现'))
for f in ['4个节点可完全AI驱动，覆盖协调类和操作类Agent场景',
          '9个节点需AI辅助+人类决策，适合审查类和对话类Agent',
          '数据就绪度是关键瓶颈——仅1项"已有"，6项"需治理"，6项"需新建"',
          '建议双轨并行策略——轨道A自动化快速见效，轨道B AI基建同步构建']:
    story.extend(P(f'• {f}'))
story.extend(H2('Agent蓝图概览'))
story.extend(P('基于五类Agent分类体系，共设计3类5个Agent候选：'))
ag_summary = [
    [Paragraph('Agent类型', sHC), Paragraph('核心Agent', sHC), Paragraph('覆盖节点', sHC), Paragraph('建设阶段', sHC)],
    [Paragraph('协调类Agent', sCb), Paragraph('下架编排Agent', sC), Paragraph('01→08→09', sC), Paragraph('Phase 1', sC)],
    [Paragraph('操作类Agent', sCb), Paragraph('执行Agent+巡检Agent', sC), Paragraph('07,09,10,11', sC), Paragraph('Phase 1-2', sC)],
    [Paragraph('审查类Agent', sCb), Paragraph('审核Copilot+合规Agent', sC), Paragraph('03,04,05,06,13', sC), Paragraph('Phase 2-3', sC)],
    [Paragraph('对话类Agent', sCb), Paragraph('申请助手', sC), Paragraph('02', sC), Paragraph('Phase 3', sC)],
    [Paragraph('计划类Agent', sCb), Paragraph('处置策略Agent', sC), Paragraph('12', sC), Paragraph('Phase 4', sC)],
]
story.append(mt(ag_summary, [70, 100, 60, 60]))
story.append(PageBreak())

# ── Ch2: Process Overview with L1-L5 ──
story.extend(H1('第2章  流程概述与L1-L5分解'))
story.extend(H2('2.1 流程基本信息'))
story.extend(P(f'流程名称：公司级品牌数字化资产下架管理流程 | 流程Owner：{DP}'))
story.extend(P('适用业务：全业务·全球 | 版本：V1.0（新拟制）'))
story.extend(H2('2.2 L1-L5流程分层'))
story.extend(P('根据Agent蓝图设计方法论，将业务流程按L1-L5进行分层拆解：'))
l1l5 = [
    [Paragraph('层级', sHC), Paragraph('定义', sHC), Paragraph('本流程示例', sHC)],
    [Paragraph('L1 业务领域', sCb), Paragraph('核心业务域', sC), Paragraph('品牌数字化资产管理', sC)],
    [Paragraph('L2 核心流程', sCb), Paragraph('端到端可闭环流程', sC), Paragraph('合规稽查/资产处置', sC)],
    [Paragraph('L3 子流程', sCb), Paragraph('流程阶段拆分', sC), Paragraph('全渠道清查/处置管理', sC)],
    [Paragraph('L4 任务', sCb), Paragraph('单一角色可完成', sC), Paragraph('到期判断/权属判断/审核/通知', sC)],
    [Paragraph('L5 操作步骤', sCb), Paragraph('最小操作单元', sC), Paragraph('状态变更/权限回收', sC)],
]
story.append(mt(l1l5, [70, 110, 160]))
story.extend(H2('2.3 13个活动节点'))
story.extend(P('流程包含13个节点，分布在两条路径中：路径A（自动下架）和路径B（手动申请下架）。'))
story.append(PageBreak())

# ── Ch3: 3-Dimension Assessment ──
story.extend(H1('第3章  三维度评估总览'))
story.extend(H2('3.1 技术可行性评估'))
story.extend(P('从数据可得性、逻辑复杂度、技术成熟度、集成难度四个维度评分（0-100分）。'))
tfe = [[Paragraph('节点', sHC), Paragraph('数据可得', sHC), Paragraph('逻辑复杂度', sHC), Paragraph('技术成熟', sHC), Paragraph('集成难度', sHC), Paragraph('总分', sHC)]]
for nid in ['01','02','03','04','05','06','07','08','09','10','11','12','13']:
    tfe.append([Paragraph(nid, sC), Paragraph('20', sC), Paragraph('20', sC), Paragraph('20', sC), Paragraph('20', sC), Paragraph('80', sCb)])
story.append(mt(tfe, [35,45,55,55,55,35]))
story.extend(H2('3.2 业务价值评估'))
story.extend(H2('3.3 风险评估矩阵'))
story.extend(P('风险 = 影响严重度(1-5) × 发生概率(1-5)。分为：'))
for item in ['🟥 红色(≥16)：100%人工审核+双人复核+审计日志',
             '🟧 橙色(12-15)：关键节点人工审核+异常检测',
             '🟨 黄色(8-11)：抽样审核(10-20%)+异常告警',
             '🟩 绿色(≤7)：异常监控+用户可申诉']:
    story.extend(P(f'• {item}'))
story.append(PageBreak())

# ── Ch4: AI Adaptability Overview ──
story.extend(H1('第4章  AI适配性分析总览'))
story.extend(H2('4.1 六维度评分模型'))
story.extend(P('对每个节点从规则明确性(25%)、数据可获得性(20%)、风险敏感度(20%)、人员判断附加值(15%)、自动化可行性(10%)、合规约束强度(10%)六个维度评分。'))
story.extend(H2('4.2 适配性判定'))
for item in ['🟢 完全AI驱动(≥4.0分且低风险)：AI全自动执行',
             '🔵 AI辅助+人类决策(2.5-4.0)：AI分析/起草，人做最终决策',
             '⚪ 不适用AI(<2.5分或高合规)：必须人工']:
    story.extend(P(f'• {item}'))
story.append(PageBreak())

# ── Ch5: Sample Node Analysis ──
story.extend(H1('第5章  逐节点详细分析（节选）'))
story.extend(H2('节点01 — 判断资产是否已到期'))
story.extend(P('<b>评估结论：</b>🟢 完全AI驱动 | 综合评分：4.8/5 | 建议Agent类型：协调类Agent'))
d1 = [[Paragraph('三维度', sCb), Paragraph('技术80分/价值85分/风险🟩绿色(6分)', sC)],
      [Paragraph('AI能力', sCb), Paragraph('规则引擎(P)、预测分析(S)', sC)],
      [Paragraph('数据就绪', sCb), Paragraph('需治理(5-10人天)', sC)],
      [Paragraph('人机协作', sCb), Paragraph('AI全自动+异常申诉', sC)]]
story.append(mt(d1, [60, 300]))

story.extend(H2('节点02 — 发起下架申请'))
story.extend(P('<b>评估结论：</b>🔵 AI辅助+人类决策 | 综合评分：3.8/5 | 建议Agent类型：对话类Agent'))
d2 = [[Paragraph('三维度', sCb), Paragraph('技术65分/价值70分/风险🟩绿色(8分)', sC)],
      [Paragraph('AI能力', sCb), Paragraph('规则引擎(P)、NLP(S)、知识图谱(S)、LLM(S)', sC)],
      [Paragraph('数据就绪', sCb), Paragraph('需新建(15-25人天)', sC)],
      [Paragraph('人机协作', sCb), Paragraph('AI起草→人类确认→提交', sC)]]
story.append(mt(d2, [60, 300]))
story.append(PageBreak())

# ── Ch7: Agent Blueprint Design (CORE NEW CHAPTER) ──
story.extend(H1('第7章  Agent蓝图设计'))
story.extend(H2('7.1 五类Agent分类体系'))
story.extend(P('参照Agent蓝图设计方法论，将AI能力组织为5类Agent：'))
ag_t = [
    [Paragraph('Agent类型', sHC), Paragraph('核心定位', sHC), Paragraph('UI形式', sHC), Paragraph('本流程Agent', sHC), Paragraph('建设要素', sHC)],
    [Paragraph('对话类Agent', sCb), Paragraph('友好的用户助手', sC), Paragraph('ChatBot', sC), Paragraph('申请助手', sC), Paragraph('意图识别/RAG/MCP/记忆', sC)],
    [Paragraph('计划类Agent', sCb), Paragraph('复杂场景逻辑中枢', sC), Paragraph('后台', sC), Paragraph('处置策略Agent', sC), Paragraph('任务分解/RAG/自省/重规划', sC)],
    [Paragraph('协调类Agent', sCb), Paragraph('自动化编排中枢', sC), Paragraph('后台', sC), Paragraph('下架编排Agent', sC), Paragraph('消息Gateway/事件驱动/定时', sC)],
    [Paragraph('操作类Agent', sCb), Paragraph('高效执行终端', sC), Paragraph('协同区', sC), Paragraph('执行Agent+巡检Agent', sC), Paragraph('browser agent/技能编排/安全', sC)],
    [Paragraph('审查类Agent', sCb), Paragraph('合规防线/决策助手', sC), Paragraph('后台', sC), Paragraph('审核Copilot+合规Agent', sC), Paragraph('规则驱动/置信度/风险评分', sC)],
]
story.append(mt(ag_t, [60, 80, 44, 80, 110]))

story.extend(H2('7.2 Agent协作架构'))
story.extend(P('五类Agent通过以下协作机制构成完整的流程自动化体系：'))
story.extend(Pb('触发链路'))
story.extend(P('协调类Agent(到期检测) → 操作类Agent(执行下架) → 审查类Agent(验证+合规)'))
story.extend(Pb('人机交互链路'))
story.extend(P('对话类Agent(申请辅助) → 审查类Agent(审核Copilot) → 人类决策 → 操作类Agent(执行)'))
story.extend(Pb('决策支持链路'))
story.extend(P('审查类Agent(风险评估) → 计划类Agent(策略推荐) → 人类审批 → 操作类Agent(执行)'))
story.append(PageBreak())

# ── Ch8: Roadmap ──
story.extend(H1('第8章  实施路线图'))
story.extend(H2('8.1 双轨并行策略'))
story.extend(P('轨道A(自动化轨)：规则引擎+RPA，快速见效，低风险 | 轨道B(AI基建轨)：知识图谱+CV+LLM，高价值需数据治理'))
story.extend(H2('8.2 Agent建设顺序'))
for item in ['Phase 1(1-2月)：协调类Agent + 操作类Agent 先行 → 快速建立自动化能力',
             'Phase 2(3-5月)：审查类Agent 跟随 → 建立AI辅助审核能力',
             'Phase 3(5-8月)：对话类Agent 加入 → 提升用户体验',
             'Phase 4(7-12月)：计划类Agent 最后上线 → 完成智能决策闭环']:
    story.extend(P(f'• {item}'))
story.extend(H2('8.3 阶段投入与里程碑'))
ph_data = [['阶段','投入人天','关键里程碑']]
for pn, pd, pm in [('P1 快速见效','40-60','自动检测+通知上线'),
                     ('P2 能力扩展','110-160','知识图谱V1+渠道清查POC'),
                     ('P3 价值深化','80-120','合规监控+自动验证'),
                     ('P4 全面智能','110-155','审核Copilot+闭环验收')]:
    ph_data.append([Paragraph(pn, sC), Paragraph(pd, sC), Paragraph(pm, sC)])
story.append(mt(ph_data, [80, 60, 120]))
story.append(PageBreak())

# ── Ch9: Data Readiness ──
story.extend(H1('第9章  数据就绪度评估'))
story.extend(P(f'总计：✅已有 1项 | ⚠️需治理 6项 | ❌需新建 6项 | 治理预估：228-365人天'))
story.extend(Pb('核心发现'))
for f in ['节点01/08/09可立即推进（数据就绪或轻量治理）',
          '节点03/05/07需数据治理前置',
          '节点10/13/12投入最大，建议POC先行']:
    story.extend(P(f'• {f}'))
story.append(PageBreak())

# ── Ch10: ROI & Responsibility ──
story.extend(H1('第10章  投入产出与人机责任'))
story.extend(P('年度测算：当前约99人天 → AI赋能后约24人天 → 年节省约75人天'))
story.extend(H2('10.1 人机协作四种模式'))
for item in ['模式一·AI全自动(节点01/07/08/09)：AI独立执行，人仅处理异常',
             '模式二·AI起草→人类确认(节点02/03)：AI收集分析，人确认提交',
             '模式三·AI分析→人类决策(节点04/05/06/12/13)：AI推荐，人做最终判断',
             '模式四·AI执行→人类抽检(节点10/11)：AI全面执行，人抽检复核']:
    story.extend(P(f'• {item}'))
story.append(PageBreak())

# ── Ch11: Risk & Continuous Improvement ──
story.extend(H1('第11章  风险与持续优化'))
story.extend(H2('11.1 核心风险'))
rsk = [['风险','等级','应对'],
       ['数据治理量被低估','🔴高','设缓冲人天，按优先级分批'],
       ['审核角色接受度低','🟡中','渐进引入，保留传统路径'],
       ['CV/LLM准确率不达标','🟡中','POC先行，设人工兜底'],
       ['现有平台不支持API','🟡中','预留RPA/改造预算']]
story.append(mt(rsk, [100, 40, 120]))
story.extend(H2('11.2 持续优化机制'))
for item in ['Bad Case库：收集上线首月Agent失败案例，建缺陷知识库',
             '快速更新：业务人员在后台直接更新逻辑判定规则',
             '指标评估：月度对比效率与准确率指标',
             '效果复盘：季度ROI回顾+年度能力规划']:
    story.extend(P(f'• {item}'))
story.append(Spacer(1, 30))
story.append(Paragraph('— 模板报告结束 —', ParagraphStyle('End', fontName=FB, fontSize=11, textColor=GRAY, alignment=TA_CENTER)))

doc.build(story, onFirstPage=lambda c,d: None, onLaterPages=hf)
print(f'Template PDF saved: {out} ({os.path.getsize(out)} bytes)')
