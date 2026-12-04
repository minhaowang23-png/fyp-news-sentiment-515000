#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成三方法情绪 one-way 分析整合文档（Word 版）
内容与 整合文档.html 一致：对比表 + 六张图 + 分组均值 + 结论 + 数据来源
"""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
import os

BASE = r'C:\Users\98097\Desktop\mth301_三方法情绪one-way分析_2026上半年'
IMG = os.path.join(BASE, '图片')
OUT = os.path.join(BASE, '三方法情绪one-way分析整合文档.docx')

# 配色
ACCENT = RGBColor(0x1D, 0x4E, 0xD8)
INK = RGBColor(0x1A, 0x1D, 0x23)
MUTED = RGBColor(0x5B, 0x64, 0x72)

doc = Document()

# 默认中文字体
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)
style._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')


def set_cn_font(run, name='微软雅黑', size=None, bold=None, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def add_para(text, size=11, bold=False, color=None, align=None, space_after=6):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    set_cn_font(r, size=size, bold=bold, color=color)
    return p


def add_heading(text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(8)
    r = p.add_run(text)
    if level == 1:
        set_cn_font(r, size=15, bold=True, color=ACCENT)
    else:
        set_cn_font(r, size=12, bold=True, color=INK)
    return p


def add_bullet(text, bold_prefix=None):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(3)
    if bold_prefix:
        r = p.add_run(bold_prefix)
        set_cn_font(r, size=11, bold=True)
    r2 = p.add_run(text)
    set_cn_font(r2, size=11)
    return p


def add_table(headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ''
        p = hdr[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        set_cn_font(r, size=10.5, bold=True)
        tcPr = hdr[i]._tc.get_or_add_tcPr()
        shd = tcPr.makeelement(qn('w:shd'), {qn('w:val'): 'clear', qn('w:fill'): 'EAF0F8'})
        tcPr.append(shd)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ''
            p = cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(str(v))
            set_cn_font(r, size=10.5)
    return t


def add_figure(path, caption):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run()
    run.add_picture(path, width=Cm(14.5))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_after = Pt(14)
    r = cap.add_run(caption)
    set_cn_font(r, size=9.5, color=MUTED)


# ============ 标题 ============
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.paragraph_format.space_after = Pt(4)
r = title.add_run('三方法情绪因子 One-way 分析整合文档')
set_cn_font(r, size=20, bold=True, color=INK)

sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
sub.paragraph_format.space_after = Pt(16)
r = sub.add_run('样本期：2026-01-01 ~ 2026-06-30（半年）· 有效观测：116 个交易日 · 因变量：515000 科技 ETF 日度超额收益（滞后一期）')
set_cn_font(r, size=10, color=MUTED)

# ============ 一、研究问题与分析方法 ============
add_heading('一、研究问题与分析方法', 1)
add_para('研究问题：科技新闻情绪能否预测 515000 科技 ETF 的超额收益？', bold=True)
add_para('三方法打分：对每一条科技新闻做情绪打分（score），再按交易日聚合为「日度情绪因子」（当天所有新闻打分的均值）。三种方法分别是：')
add_bullet('基于 jieba 分词 + 金融情感词典，数正负词求情绪值（纯算术，零随机）。', '词典法 —— ')
add_bullet('判别式预训练模型，输出 positive/neutral/negative 概率（推理期关 dropout、关梯度，可复现）。', 'FinBERT —— ')
add_bullet('生成式大语言模型，按统一提示词输出 label + score + reason（temperature=0，可复现）。', 'DeepSeek —— ')
add_para('One-way 分析（单因素）：只考察「情绪因子 → 超额收益」这一条最朴素的关系，不控制其他资产定价因子：')
add_bullet('横轴 = t 日情绪因子，纵轴 = t+1 日超额收益，OLS 拟合一条线，看是否有线性关系。', '散点图：')
add_bullet('按 t 日情绪因子分 5 组（Q1 最负面 → Q5 最正面），比较各组 t+1 日超额收益的分布与均值。', '箱型图：')
add_para('⚠️ 前视偏差控制：情绪因子在 t 日收盘后计算，只能预测 t+1 及之后的收益，故两图均为 sentiment(t) 对 excess_return(t+1)（滞后一期）。', color=MUTED, size=10)

# ============ 二、三方法核心结果对比 ============
add_heading('二、三方法核心结果对比', 1)
add_table(
    ['方法', '有效观测', '拟合斜率', 't 值', 'p 值', 'R²', '多空差 Q5−Q1'],
    [
        ['词典法', '116', '−0.00989', '−0.409', '0.6832', '0.0015', '−0.002816'],
        ['FinBERT', '116', '−0.00997', '−0.483', '0.6303', '0.0020', '−0.002653'],
        ['DeepSeek', '116', '+0.00471', '+0.147', '0.8837', '0.0002', '−0.001748'],
    ],
)
add_para('说明：多空差 = 最正面组(Q5)超额收益均值 − 最负面组(Q1)超额收益均值。三方法的 p 值均远大于 0.05，R² 均趋近于 0，多空差均接近 0 且方向不一 —— 三种方法在半年样本内均未发现统计上显著的情绪预测力。', color=MUTED, size=10)

# ============ 三、散点图 ============
add_heading('三、散点图 + 拟合线（三方法）', 1)
add_figure(os.path.join(IMG, '1_词典法_散点图.png'), '图 1 · 词典法：斜率 −0.0099，p=0.683，R²=0.0015 —— 拟合线近乎水平，无线性关系')
add_figure(os.path.join(IMG, '3_FinBERT_散点图.png'), '图 2 · FinBERT：斜率 −0.0100，p=0.630，R²=0.0020 —— 同样无线性关系')
add_figure(os.path.join(IMG, '5_DeepSeek_散点图.png'), '图 3 · DeepSeek：斜率 +0.0047，p=0.884，R²=0.0002 —— 拟合线几乎水平略向上，无显著关系')

# ============ 四、箱型图 ============
add_heading('四、箱型图（按情绪 5 分组，三方法）', 1)
add_figure(os.path.join(IMG, '2_词典法_箱型图.png'), '图 4 · 词典法：五组箱体重叠，均值折线不单调，Q5−Q1 = −0.0028')
add_figure(os.path.join(IMG, '4_FinBERT_箱型图.png'), '图 5 · FinBERT：箱体重叠，均值折线先升后降，Q5−Q1 = −0.0027')
add_figure(os.path.join(IMG, '6_DeepSeek_箱型图.png'), '图 6 · DeepSeek：箱体重叠，均值折线无明显单调，Q5−Q1 = −0.0017')

# ============ 五、分组均值表 ============
add_heading('五、分组超额收益均值（详细数据）', 1)
add_table(
    ['分组（情绪由负到正）', '词典法 均值', 'FinBERT 均值', 'DeepSeek 均值'],
    [
        ['Q1（最负面）', '0.003439', '0.004879', '0.007874'],
        ['Q2', '0.007285', '0.007001', '0.001057'],
        ['Q3', '0.002847', '0.006601', '0.002743'],
        ['Q4', '0.010381', '0.003806', '0.006582'],
        ['Q5（最正面）', '0.000623', '0.002226', '0.006126'],
    ],
)
add_para('各组样本数约 23~24 个交易日（116 ÷ 5）。三方法的 Q1→Q5 均未呈现「情绪越正面、收益越高」的单调阶梯。', color=MUTED, size=10)

# ============ 六、结论 ============
add_heading('六、结论', 1)
add_para('核心结论：在 2026 年上半年样本期内，科技新闻情绪对 515000 科技 ETF 次日超额收益没有统计上可检测的预测力 —— 词典法、FinBERT、DeepSeek 三种原理不同的打分方法，在单因素（one-way）分析中一致呈现「不显著」的结果。', bold=True)
add_para('一致性的意义：三套方法分别是「数词法 / 判别式模型 / 生成式大模型」，原理互不相干，却都得到近乎为零的预测力，说明这一负结果并非某一种打分方法的技术缺陷，而更可能是「日度新闻情绪对次日指数 ETF 收益的即时预测力本身很弱」这一真实特征。')
add_para('与前期工作的关系：该结果与前期「人工校验（三分类 Kappa 0.615，方向性一致 99%）」配合 —— 打分本身是可靠的（Kappa 已证明），但可靠的情绪因子依然预测不了收益，故负结果是可信的结论而非「打分打错」。')
add_para('注：本文档为单因素分析（one-way）结果，尚未控制 Carhart 四因子；后续可在多因素回归中进一步检验情绪因子的增量预测力。', color=MUTED, size=10)

# ============ 七、数据来源与复现 ============
add_heading('七、附：数据来源与复现', 1)
add_bullet('D:\\mth301科技新闻筛选\\news_2026-01~06.jsonl，共 197,057 条科技新闻。', '新闻数据：')
add_bullet('D:\\大学（本科）\\mth301\\FUND_MKT_Quotation.xlsx（515000 科技 ETF）+ TRD_Nrrate.xlsx（日度无风险利率，CSMAR）。', '收益率数据：')
add_bullet('excess = ReturnDaily − Nrrdaydt/100（R − Rf，CAPM 标准口径）。', '超额收益口径：')
add_bullet('D:\\mth301情绪打分_deepseek\\news_2026-*.jsonl，每条含 label / score / reason，已永久留存可复用。', 'DeepSeek 逐条打分：')
add_bullet('D:\\mth301情绪因子\\{词典法,模型,deepseek}\\日度情绪因子_*.csv。', '三方法日度因子：')
add_bullet('python one_way_analysis.py --source 词典法|模型|deepseek --start 2026-01-01 --end 2026-06-30', '复现命令：')

doc.save(OUT)
print('Word 文档已生成:', OUT)
print('大小:', os.path.getsize(OUT), 'bytes')
