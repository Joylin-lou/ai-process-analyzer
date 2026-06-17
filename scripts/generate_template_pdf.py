# -*- coding: utf-8 -*-
"""Generate sanitized PDF template for the skill"""
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.colors import HexColor, white
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, PageBreak,
                                Table, TableStyle)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import os

# ─── Fonts ───
FONT_DIR = 'C:/Windows/Fonts'
YaHei = None
for ttc, name in [('msyh.ttc', 'YaHei'), ('msyhbd.ttc', 'YaHeiBold')]:
    p = os.path.join(FONT_DIR, ttc)
    if os.path.exists(p):
        try:
            pdfmetrics.registerFont(TTFont(name, p, subfontIndex=0))
            globals()[name] = name
        except:
            pass
FONT = 'YaHei' if YaHei else 'Helvetica'
FONT_B = 'YaHeiBold' if YaHei else 'Helvetica-Bold'

PRIMARY = HexColor('#1F4E79')
SECONDARY = HexColor('#2E75B6')
GRAY = HexColor('#808080')
LIGHT_BLUE = HexColor('#E8F0FE')
WHITE = white
MARGIN = 2.0 * cm
PAGE_W, PAGE_H = A4
COMPANY = "A公司"
DEPT = "品牌管理部"

# ─── Styles ───
s_t = ParagraphStyle('T', fontName=FONT_B, fontSize=26, leading=36, textColor=PRIMARY, alignment=TA_CENTER)
s_sub = ParagraphStyle('S', fontName=FONT, fontSize=13, leading=18, textColor=SECONDARY, alignment=TA_CENTER)
s_info = ParagraphStyle('I', fontName=FONT, fontSize=10, leading=14, textColor=HexColor('#333333'), alignment=TA_CENTER)
s_h1 = ParagraphStyle('H1', fontName=FONT_B, fontSize=16, leading=22, textColor=PRIMARY, spaceBefore=16, spaceAfter=8)
s_h2 = ParagraphStyle('H2', fontName=FONT_B, fontSize=12, leading=17, textColor=SECONDARY, spaceBefore=10, spaceAfter=6)
s_body = ParagraphStyle('B', fontName=FONT, fontSize=9.5, leading=15, textColor=HexColor('#333333'), spaceAfter=4, alignment=TA_JUSTIFY)
s_bold = ParagraphStyle('BD', fontName=FONT_B, fontSize=9.5, leading=15, textColor=HexColor('#333333'), spaceAfter=2)
s_small = ParagraphStyle('SM', fontName=FONT, fontSize=8, leading=11, textColor=GRAY)
s_cell = ParagraphStyle('C', fontName=FONT, fontSize=8, leading=12, textColor=HexColor('#333333'))
s_cell_b = ParagraphStyle('CB', fontName=FONT_B, fontSize=8, leading=12, textColor=HexColor('#333333'))
s_hcell = ParagraphStyle('HC', fontName=FONT_B, fontSize=8.5, leading=12, textColor=WHITE)

def H1(t): return [Paragraph(t, s_h1)]
def H2(t): return [Paragraph(t, s_h2)]
def P(t, s=s_body): return [Paragraph(t, s)]
def sp(h=6): return [Spacer(1, h)]

def make_table(data, col_widths, header_rows=1):
    t = Table(data, colWidths=col_widths, repeatRows=header_rows)
    cmds = [
        ('FONTNAME', (0,0), (-1,-1), FONT), ('FONTSIZE', (0,0), (-1,-1), 8),
        ('VALIGN', (0,0), (-1,-1), 'TOP'), ('LEFTPADDING', (0,0), (-1,-1), 4),
        ('RIGHTPADDING', (0,0), (-1,-1), 4), ('TOPPADDING', (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3), ('GRID', (0,0), (-1,-1), 0.5, HexColor('#BFBFBF')),
        ('BACKGROUND', (0,0), (-1, header_rows-1), PRIMARY),
        ('TEXTCOLOR', (0,0), (-1, header_rows-1), WHITE),
    ]
    for i in range(header_rows, len(data)):
        if i % 2 == 0:
            cmds.append(('BACKGROUND', (0,i), (-1,i), LIGHT_BLUE))
    t.setStyle(TableStyle(cmds))
    return t

def header_footer(canvas, doc):
    if doc.page > 1:
        canvas.saveState()
        canvas.setStrokeColor(PRIMARY)
        canvas.setLineWidth(0.5)
        canvas.line(MARGIN, PAGE_H - 1.2*cm, PAGE_W - MARGIN, PAGE_H - 1.2*cm)
        canvas.setFont(FONT, 7)
        canvas.setFillColor(GRAY)
        canvas.drawString(MARGIN, PAGE_H - 1.0*cm, f'{COMPANY} 品牌文化与营销数字化资产项目')
        canvas.drawRightString(PAGE_W - MARGIN, PAGE_H - 1.0*cm, 'AI适配性分析报告  |  模板V1.0')
        canvas.setFont(FONT, 8)
        canvas.drawCentredString(PAGE_W / 2, 0.8*cm, f'- {doc.page} -')
        canvas.restoreState()

# ─── Build ───
out = r'C:\Users\louji\.claude\skills\ai-process-analyzer\templates\template_report.pdf'
doc = SimpleDocTemplate(out, pagesize=A4, leftMargin=MARGIN, rightMargin=MARGIN,
                        topMargin=2.5*cm, bottomMargin=2.0*cm,
                        title='AI适配性分析报告模板', author=f'{COMPANY} {DEPT}')
story = []

# Cover
story.append(Spacer(1, 80))
story.append(Paragraph(f'{COMPANY} 品牌数字化资产下架管理流程', s_t))
story.append(Spacer(1, 8))
story.append(Paragraph('AI适配性分析报告', ParagraphStyle('T2', fontName=FONT_B, fontSize=22,
    leading=30, textColor=SECONDARY, alignment=TA_CENTER)))
story.append(Spacer(1, 16))
story.append(Paragraph('基于AI First原则的组织流程赋能', s_sub))
story.append(Spacer(1, 40))
story.append(Paragraph('模板版本：V1.0（脱敏示例）', s_info))
story.append(Paragraph('日期：2026年6月', s_info))
story.append(Spacer(1, 60))
story.append(Paragraph(f'{COMPANY}  |  {DEPT}', ParagraphStyle('O', fontName=FONT_B,
    fontSize=12, leading=16, textColor=PRIMARY, alignment=TA_CENTER)))
story.append(Paragraph('【内部文档·注意保密】', ParagraphStyle('C', fontName=FONT,
    fontSize=9, leading=13, textColor=HexColor('#CC0000'), alignment=TA_CENTER)))
story.append(PageBreak())

# TOC
story.append(Paragraph('目  录', ParagraphStyle('TOC-T', fontName=FONT_B,
    fontSize=18, leading=26, textColor=PRIMARY, alignment=TA_CENTER, spaceAfter=16)))
toc = [[Paragraph('章节', s_hcell), Paragraph('标题', s_hcell), Paragraph('页码', s_hcell)]]
toc_items = [('1','执行摘要'),('2','流程概述'),('3','AI适配性分析总览'),('4','逐节点详细分析'),
             ('5','AI能力映射矩阵'),('6','实施路线图'),('7','数据就绪度评估'),
             ('8','投入产出与人机责任'),('9','风险与建议'),('10','后续落地行动计划')]
for ch, title in toc_items:
    toc.append([Paragraph(ch, s_cell_b), Paragraph(title, s_cell), Paragraph('-', s_cell)])
story.append(make_table(toc, col_widths=[50, 300, 50]))
story.append(PageBreak())

# Chapter 1 - Executive Summary
story.extend(H1('第1章  执行摘要'))
story.extend(P(f'本报告基于AI First原则，对{COMPANY}《品牌数字化资产下架管理流程》进行系统性AI适配性评估。报告识别流程中各活动节点中AI技术的介入机会、介入深度及实施路径，为品牌数字化资产管理平台的智能化升级提供决策依据。'))
story.append(Spacer(1, 8))
story.append(Paragraph('<b>核心发现</b>', s_bold))
findings = [
    '节点中部分活动可完全AI驱动，覆盖"到期判断→自动/手动执行→通知分发"的核心链路',
    '部分节点需AI辅助+人类决策，核心逻辑是"AI做分析准备，人类做最终签批"',
    '数据就绪度是关键瓶颈，需作为独立工作包前置推进',
    '建议采用"双轨并行"策略——轨道A(自动化轨)与轨道B(AI基建轨)互不阻塞',
]
for f in findings:
    story.extend(P(f'• {f}', s_body))
story.append(PageBreak())

# Chapter 4 - Sample node analysis (one node as template example)
story.extend(H1('第4章  逐节点详细分析'))
story.extend(H2('节点01 — 判断资产是否已到期'))
story.extend(P('<b>评估结论：</b>🟢 完全AI驱动  |  <b>替代比例：</b>90-100%  |  <b>综合评分：</b>4.8/5'))
detail = [
    [Paragraph('适配原因', s_cell_b), Paragraph('资产创建时已设定存储期限，基于到期日期元数据和规则引擎进行确定性比对判断，逻辑完全可编程化。无主观判断需求，数据源已存在于系统中。', s_cell)],
    [Paragraph('AI能力', s_cell_b), Paragraph('规则引擎(主要)、预测分析(辅助)', s_cell)],
    [Paragraph('数据就绪度', s_cell_b), Paragraph('需治理（5-10人天）', s_cell)],
    [Paragraph('人机协作', s_cell_b), Paragraph('AI全自动+异常申诉', s_cell)],
]
story.append(make_table(detail, col_widths=[70, 330]))
story.append(Spacer(1, 12))

story.extend(H2('节点02 — 发起品牌数字化资产下架申请'))
story.extend(P('<b>评估结论：</b>🔵 AI辅助+人类决策  |  <b>替代比例：</b>60-80%  |  <b>综合评分：</b>3.8/5'))
detail2 = [
    [Paragraph('适配原因', s_cell_b), Paragraph('AI可自动检测触发条件（到期预警/合规稽查异常/品牌版本更新），从上游流程获取资产清单和原因，预填申请表单。但下架决策涉及业务判断和责任归属，需需求方确认。', s_cell)],
    [Paragraph('AI能力', s_cell_b), Paragraph('规则引擎(P)、NLP(S)、知识图谱(S)、LLM(S)', s_cell)],
    [Paragraph('数据就绪度', s_cell_b), Paragraph('需新建（15-25人天）', s_cell)],
    [Paragraph('人机协作', s_cell_b), Paragraph('AI起草→人类确认→提交', s_cell)],
]
story.append(make_table(detail2, col_widths=[70, 330]))
story.append(PageBreak())

# Chapter 6 - Roadmap
story.extend(H1('第6章  实施路线图'))
story.extend(H2('6.1 双轨并行策略'))
story.extend(P('为避免串行依赖导致项目周期过长，建议采用"双轨并行"策略：'))
story.append(Spacer(1, 4))
rt = [
    [Paragraph('', s_cell_b), Paragraph('<b>轨道A：自动化轨</b>', s_cell_b), Paragraph('<b>轨道B：AI基建轨</b>', s_cell_b)],
    [Paragraph('定位', s_cell_b), Paragraph('规则引擎+RPA，快速见效，建立信任', s_cell), Paragraph('知识图谱+CV+LLM，构建数据基础', s_cell)],
    [Paragraph('数据依赖', s_cell_b), Paragraph('低——依赖现有结构化数据', s_cell), Paragraph('高——需要数据治理和样本标注', s_cell)],
    [Paragraph('可见收益', s_cell_b), Paragraph('1-2个月', s_cell), Paragraph('3-6个月', s_cell)],
]
story.append(make_table(rt, col_widths=[60, 170, 170]))
story.append(Spacer(1, 10))

story.extend(H2('6.2 四阶段实施计划'))
phases = [
    ('Phase 1 快速见效（第1-2月）：P0节点，投入约40-60人天', '到期自动检测上线 | 智能通知上线 | 第一阶段节省约50人天/年'),
    ('Phase 2 能力扩展（第3-5月）：P1节点，投入约110-160人天', '自动执行上线 | 渠道清查POC完成 | 知识图谱V1上线'),
    ('Phase 3 价值深化（第5-8月）：P2节点，投入约80-120人天', '合规监控上线 | 自动验证上线 | 累计节省>100人天/年'),
    ('Phase 4 全面智能（第7-12月）：P3节点，投入约110-155人天', '审核Copilot上线 | 全面AI赋能闭环 | 年节省预计>140人天'),
]
for pname, milestone in phases:
    story.extend(P(f'<b>{pname}</b>', s_bold))
    story.extend(P(f'  里程碑：{milestone}', s_body))
story.append(PageBreak())

# Appendix B - Person-day estimation reference
story.extend(H1('附录B  人天估算标准参考'))
story.extend(H2('B.1 估算方法论'))
ref_t = [
    [Paragraph('方法', s_hcell), Paragraph('定义', s_hcell), Paragraph('适用场景', s_hcell), Paragraph('精度', s_hcell)],
    [Paragraph('类比估算法', s_cell_b), Paragraph('参照同类项目历史实际人天数据', s_cell), Paragraph('有历史经验的活动', s_cell), Paragraph('±30%', s_cell)],
    [Paragraph('参数估算法', s_cell_b), Paragraph('基于工作量驱动因子×单位费率', s_cell), Paragraph('可量化的工作包', s_cell), Paragraph('±20%', s_cell)],
    [Paragraph('专家判断法', s_cell_b), Paragraph('专家背对背估算后取均值', s_cell), Paragraph('新类型/无先例工作', s_cell), Paragraph('±50%', s_cell)],
]
story.append(make_table(ref_t, col_widths=[80, 140, 100, 50]))

story.extend(H2('B.2 复杂度分级'))
story.extend(P('<b>数据治理类：</b>简单3-8人天 / 中等10-20人天 / 复杂20-40人天 / 极复杂40-80人天', s_body))
story.extend(P('<b>系统开发类：</b>简单5-15人天 / 中等15-30人天 / 复杂30-60人天 / 极复杂60-120人天', s_body))
story.extend(P('<b>组织变革类：</b>简单3-5人天 / 中等5-15人天 / 复杂15-30人天 / 极复杂30-60人天', s_body))

story.append(Spacer(1, 12))
story.extend(P('<b>估算说明：</b>本报告采用三种方法相互校验。Phase 1精度较高(±20%)，Phase 2中等(±30%)，Phase 3-4较低(±50%)。AI赋能后人天 = 当前人天 × (1 - 替代比例 × 0.85) + 固定运维人天。', s_body))
story.append(Spacer(1, 30))
story.append(Paragraph('— 模板报告结束 —', ParagraphStyle('End', fontName=FONT_B,
    fontSize=11, textColor=GRAY, alignment=TA_CENTER)))

doc.build(story, onFirstPage=lambda c,d: None, onLaterPages=header_footer)
print(f'Template PDF generated: {out} ({os.path.getsize(out)} bytes)')
