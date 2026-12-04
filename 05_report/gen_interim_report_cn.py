#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 MTH301 中期报告「中文版」到桌面。

说明：
- 正文全部译为中文；专有名词（FinBERT/DeepSeek/ETF/Carhart/CFSD/CSMAR/jieba 等）保留英文。
- 5 个数学公式保持原符号；Table 1/2 表头译为中文，数值不变；Figure 1 三张散点图原样复用。
- 参考文献列表保持英文原文（APA 引用规范不翻译）。
"""
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
import latex2mathml.converter
from lxml import etree

# ============ 用户信息 ============
STUDENT_ID = "2360754"
STUDENT_NAME = "Wang Minhao"
STUDENT_NAME_CN = "王旻浩"
PROGRAMME = "金融数学（BSc Financial Mathematics）"
SUPERVISOR = "Dehui Yang"
SUBMIT_DATE = "2026 年 11 月 22 日"

TITLE_EN = ("News Sentiment and the Excess Returns of a Technology ETF: "
            "A Multi-Method Comparison of Dictionary, FinBERT, and Large Language Model Approaches")
TITLE_CN = "科技新闻情绪与 ETF 超额收益：词典法、FinBERT 与大语言模型的多方法比较研究"

FIG_DIR = r"C:\Users\98097\Desktop\mth301_三方法情绪one-way分析_2026上半年\图片"

# ============ 参考文献（19篇，英文原文不译） ============
REFS = [
    ("Antweiler, W., & Frank, M. Z. (2004).", "Is all that talk just noise? The information content of internet stock message boards.", "The Journal of Finance, 59", "(3), 1259\u20131294. ", "https://doi.org/10.1111/j.1540-6261.2004.00662.x"),
    ("Araci, D. (2019).", "FinBERT: Financial sentiment analysis with pre-trained language models.", "arXiv preprint", "arXiv:1908.10063. ", "https://doi.org/10.48550/arXiv.1908.10063"),
    ("Baker, M., & Wurgler, J. (2006).", "Investor sentiment and the cross-section of stock returns.", "The Journal of Finance, 61", "(4), 1645\u20131680. ", "https://doi.org/10.1111/j.1540-6261.2006.00885.x"),
    ("Carhart, M. M. (1997).", "On persistence in mutual fund performance.", "The Journal of Finance, 52", "(1), 57\u201382. ", "https://doi.org/10.1111/j.1540-6261.1997.tb03808.x"),
    ("De Long, J. B., Shleifer, A., Summers, L. H., & Waldmann, R. J. (1990).", "Noise trader risk in financial markets.", "Journal of Political Economy, 98", "(4), 703\u2013738. ", "https://doi.org/10.1086/261703"),
    ("Fama, E. F., & French, K. R. (1993).", "Common risk factors in the returns on stocks and bonds.", "Journal of Financial Economics, 33", "(1), 3\u201356. ", "https://doi.org/10.1016/0304-405X(93)90023-5"),
    ("Garcia, D. (2013).", "Sentiment during recessions.", "The Journal of Finance, 68", "(3), 1267\u20131300. ", "https://doi.org/10.1111/jofi.12027"),
    ("Gu, H., & Zhang, M. (2022).", "News sentiment risk and stock returns [in Chinese].", "Journal of Central University of Finance and Economics", "(7), 37\u201347."),
    ("He, Y., Jiao, L., Yang, Y., & Zhu, Y. (2024).", "Can AI large models empower quantitative investment in financial markets? Evidence from alternative and traditional data [in Chinese].", "China Journal of Econometrics, 4", "(3), 761\u2013783. ", "https://doi.org/10.12012/CJoE2023-0172"),
    ("Jiang, F., Lee, J., Martin, X., & Zhou, G. (2019).", "Manager sentiment and stock returns.", "Journal of Financial Economics, 132", "(1), 126\u2013149. ", "https://doi.org/10.1016/j.jfineco.2018.10.001"),
    ("Jiang, F., Liu, Y., & Meng, L. (2024).", "Large language models, textual sentiment, and financial markets [in Chinese].", "Management World, 40", "(8), 42\u201359."),
    ("Jiang, F., Liu, Y., Meng, L., & Zhang, H. (2025).", "Deep learning, textual sentiment, and financial market.", "Information Technology and Management, 26", "(4), 441\u2013465. ", "https://doi.org/10.1007/s10799-024-00428-z"),
    ("Jiang, F., Meng, L., & Tang, G. (2021).", "Media textual sentiment and stock return prediction [in Chinese].", "China Economic Quarterly, 21", "(4), 1323\u20131344."),
    ("Lopez-Lira, A., & Tang, Y. (2026).", "Can ChatGPT forecast stock price movements? Return predictability and large language models.", "Journal of Financial Economics.", " ", "https://doi.org/10.1016/j.jfineco.2026.104335"),
    ("Loughran, T., & McDonald, B. (2011).", "When is a liability not a liability? Textual analysis, dictionaries, and 10-Ks.", "The Journal of Finance, 66", "(1), 35\u201365. ", "https://doi.org/10.1111/j.1540-6261.2010.01625.x"),
    ("Malo, P., Sinha, A., Korhonen, P., Wallenius, J., & Takala, P. (2014).", "Good debt or bad debt: Detecting semantic orientations in economic texts.", "Journal of the Association for Information Science and Technology, 65", "(4), 782\u2013796. ", "https://doi.org/10.1002/asi.23062"),
    ("Tetlock, P. C. (2007).", "Giving content to investor sentiment: The role of media in the stock market.", "The Journal of Finance, 62", "(3), 1139\u20131168. ", "https://doi.org/10.1111/j.1540-6261.2007.01232.x"),
    ("Tetlock, P. C., Saar-Tsechansky, M., & Macskassy, S. (2008).", "More than words: Quantifying language to measure firms' fundamentals.", "The Journal of Finance, 63", "(3), 1437\u20131467. ", "https://doi.org/10.1111/j.1540-6261.2008.01362.x"),
    ("Zhang, F., Xu, Y., Chen, X., & Zhou, Y. (2024).", "Interval-valued stock return prediction based on news textual sentiment [in Chinese].", "China Journal of Econometrics, 4", "(1), 204\u2013230. ", "https://doi.org/10.12012/CJoE2023-0031"),
]

# ============ 辅助函数 ============
def set_cn_font(run, name_ascii="Times New Roman", name_cn="宋体"):
    run.font.name = name_ascii
    r = run._element.get_or_add_rPr()
    rf = r.find(qn('w:rFonts'))
    if rf is None:
        rf = r.makeelement(qn('w:rFonts'), {})
        r.append(rf)
    rf.set(qn('w:eastAsia'), name_cn)

def para(doc, text="", size=12, bold=False, italic=False, align=None,
         space_after=6, font="Times New Roman", cn_font="宋体", line=1.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line
    if align is not None:
        p.alignment = align
    if text:
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.bold = bold
        run.italic = italic
        set_cn_font(run, font, cn_font)
    return p

def heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        run.font.name = "Times New Roman"
        rf = run._element.get_or_add_rPr()
        rfonts = rf.find(qn('w:rFonts'))
        if rfonts is None:
            rfonts = rf.makeelement(qn('w:rFonts'), {})
            rf.append(rfonts)
        rfonts.set(qn('w:eastAsia'), '微软雅黑')
        run.font.color.rgb = RGBColor(0, 0, 0)
    return p

def eq(doc, parts, space_after=6, number=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(space_after)
    for text, fmt in parts:
        r = p.add_run(text)
        r.font.size = Pt(12)
        if 'b' in fmt:
            r.bold = True
        if 'it' in fmt:
            r.italic = True
        if 'sub' in fmt:
            r.font.subscript = True
        if 'sup' in fmt:
            r.font.superscript = True
        set_cn_font(r)
    if number:
        rn = p.add_run("    （%s）" % number)
        rn.font.size = Pt(12)
        set_cn_font(rn)
    return p

# ============ 原生 Word 公式 (OMML) ============
_MML2OMML_XSL = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"
_OMML_XSLT = etree.XSLT(etree.parse(_MML2OMML_XSL))
_MATHML_NS = "http://www.w3.org/1998/Math/MathML"

def latex_to_omml(latex):
    mathml = latex2mathml.converter.convert(latex)
    mml = etree.fromstring(mathml.encode("utf-8"))
    root = etree.Element("{%s}math" % _MATHML_NS)
    root.append(mml)
    return _OMML_XSLT(root).getroot()

def eq_omml(doc, latex, number=None, space_after=6):
    from docx.enum.text import WD_TAB_ALIGNMENT
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(3.25), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t")
    p._p.append(latex_to_omml(latex))
    if number:
        rn = p.add_run("\t（%s）" % number)
        rn.font.size = Pt(12)
        set_cn_font(rn)
    return p

def ref_para(doc, item):
    parts = list(item) + ["", ""]
    author_year, title, italic_part, page, doi = parts[:5]
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Inches(0.5)
    pf.first_line_indent = Inches(-0.5)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.15
    r1 = p.add_run(author_year + " ")
    r1.font.size = Pt(11); set_cn_font(r1)
    r2 = p.add_run(title + " ")
    r2.font.size = Pt(11); set_cn_font(r2)
    r3 = p.add_run(italic_part)
    r3.font.size = Pt(11); r3.italic = True; set_cn_font(r3)
    r4 = p.add_run(page + doi)
    r4.font.size = Pt(11); set_cn_font(r4)
    return p

def bullet(doc, text, space_after=3):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(text)
    run.font.size = Pt(12)
    set_cn_font(run)
    return p

# ============ 构建文档 ============
doc = Document()
for s in doc.sections:
    s.top_margin = Inches(1); s.bottom_margin = Inches(1)
    s.left_margin = Inches(1); s.right_margin = Inches(1)

style = doc.styles['Normal']
style.font.name = 'Times New Roman'
style.font.size = Pt(12)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ============ 封面 ============
for _ in range(3):
    para(doc, "", space_after=0)
para(doc, "MTH301 毕业论文项目 — 中期报告", size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, cn_font="微软雅黑", font="微软雅黑", space_after=24)
para(doc, TITLE_EN, size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
para(doc, "科技新闻情绪与 ETF 超额收益：", size=14, align=WD_ALIGN_PARAGRAPH.CENTER, cn_font="微软雅黑", font="微软雅黑", space_after=0)
para(doc, "词典法、FinBERT 与大语言模型的多方法比较研究", size=14, align=WD_ALIGN_PARAGRAPH.CENTER, cn_font="微软雅黑", font="微软雅黑", space_after=36)
para(doc, "", space_after=0)
for label, val in [
    ("姓名", STUDENT_NAME + "（" + STUDENT_NAME_CN + "）"),
    ("学号", STUDENT_ID),
    ("专业", PROGRAMME),
    ("导师", SUPERVISOR),
    ("提交日期", SUBMIT_DATE),
]:
    para(doc, f"{label}：{val}", size=13, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
doc.add_page_break()

# ============ 摘要 + 关键词 ============
heading(doc, "摘要", 1)
para(doc, "行为金融学长期认为，驱动资产价格的是投资者情绪，而非仅仅是基本面。随着财经媒体和社交平台的快速发展，新闻文本已成为一个丰富、高频的情绪来源，可用于预测收益。然而，大多数既有研究仅依赖单一的情绪测量方法，测量方法的选择是否会实质性地影响结论尚不清晰；行业层面的交易型开放式指数基金（ETF）也较少受到关注。本项目研究科技新闻情绪能否预测中国市场上 515000 科技 ETF 的超额收益。情绪分别用三代方法并行测量——基于中文金融情感词典（CFSD）的词典法、预训练金融语言模型（FinBERT），以及大语言模型（DeepSeek）——并聚合为日度情绪因子。预测力通过单变量（one-way）分析和 Carhart 四因子回归进行检验。在第一学期中，收集并清洗了约 104 万条新闻（2021—2026 年），用词典法和 FinBERT 完成全量打分，并对 2026 年上半年子样本（197,057 条）用 DeepSeek 打分；100 条人工验证样本的 Cohen's kappa 为 0.615。2026 年上半年的初步结果显示，任何一种方法的情绪与次日超额收益之间均无显著关系。后续工作将扩展样本、增加稳健性检验，并考察横截面差异。")
para(doc, "", space_after=0)
p = doc.add_paragraph()
r = p.add_run("关键词：")
r.bold = True; r.font.size = Pt(12); set_cn_font(r)
r2 = p.add_run("投资者情绪；新闻情绪；超额收益；ETF；FinBERT；大语言模型")
r2.font.size = Pt(12); set_cn_font(r2)
doc.add_page_break()

# ============ AI 使用声明 ============
heading(doc, "人工智能（AI）使用声明", 1)
para(doc, "依据学校的学术诚信政策，本人声明在本项目与报告的撰写过程中，在以下方面使用了生成式人工智能（AI）工具：")
para(doc, "1. 代码生成与调试：使用 AI 助手起草、完善和调试用于网页数据采集、文本预处理、情绪打分、因子聚合以及统计分析（如 one-way 分析和因子回归）的 Python 脚本。", space_after=4)
para(doc, "2. 大规模文本打分：使用大语言模型（DeepSeek）作为三种情绪打分方法之一，对科技新闻进行情绪分类——这本身也是本项目的研究对象。", space_after=4)
para(doc, "3. 语言润色与结构整理：AI 工具协助起草和完善英文文本及参考文献格式。", space_after=4)
para(doc, "所有研究设计决策、用于验证的人工（人类）情绪打分、结果解读与结论均由本人独立完成。本人对本作品展示内容的准确性与完整性负全部责任。")
doc.add_page_break()

# ============ 1. 引言 ============
heading(doc, "1. 引言与研究范围", 1)
para(doc, "行为金融学长期认为，驱动资产价格的是投资者情绪，而非仅仅是基本面（De Long et al., 1990; Baker & Wurgler, 2006）。随着财经媒体和社交平台的快速发展，新闻文本已成为一个丰富、高频的情绪来源，可用于预测收益。Tetlock（2007）的经典研究首次证明媒体内容的语气能够预测市场收益，其后大量文献进一步确认了文本情绪对股票收益具有预测信息（Tetlock et al., 2008; Jiang et al., 2019; Garcia, 2013）。")
para(doc, "尽管如此，仍然存在两处空白。其一，文献以多种不同方式测量情绪，却很少在同一语料上对相互竞争的方法进行正面比较，因此难以判断某一结论究竟是数据的固有属性，还是所选技术的产物。其二，多数研究聚焦于大盘指数或个股，对科技 ETF 这类行业基金关注不足——而行业基金持仓集中、难以估值，恰恰是 Baker 和 Wurgler（2006）所预测的对情绪最敏感的资产。迄今为止，尚无研究在同一中文科技新闻语料上系统比较词典法、预训练语言模型与大语言模型三种情绪测量方法。")
para(doc, "因此，本项目的核心研究问题是：新闻情绪能否预测科技 ETF 的超额收益？为回答这一问题，我针对中国市场构建日度科技新闻情绪因子，并通过单变量（one-way）分析和多因子（Carhart 四因子）回归，检验其对 515000 科技 ETF 超额收益的预测力。")
para(doc, "本项目的一个显著特点是，情绪由三种方法并行测量：（i）基于中文金融情感词典的词典法（Jiang et al., 2021）；（ii）预训练金融语言模型 FinBERT（Araci, 2019）；（iii）通用大语言模型（LLM）DeepSeek，通过提示词对新闻情绪打分。对这三种方法的比较，使本项目能够评估情绪测量技术的选择是否会实质性影响结论，这本身也构成一项方法学贡献。")
para(doc, "研究范围界定如下。研究对象为 515000 科技 ETF，它是中国市场具有代表性的科技行业指数基金。解释变量为基于中国科技新闻（约 104 万条，2021—2026 年）构建的日度聚合新闻情绪因子。被解释变量为该 ETF 的日度超额收益，定义为 ETF 日收益率减去日度无风险利率（R − Rf），符合标准资产定价惯例（Fama & French, 1993）。主对比的样本窗口为 2026 年上半年（1 月至 6 月）。")
para(doc, "本报告其余部分安排如下：第 2 节回顾相关文献并指出研究缺口；第 3 节介绍研究方法，包括数据、情绪测量、因子聚合与检验设计；第 4 节总结目前取得的进展；第 5 节反思主要的学习收获；第 6 节概述第二学期的计划与时间线；第 7、8 节讨论主要挑战与需要发展的新技能。")

# ============ 2. 文献综述 ============
heading(doc, "2. 文献综述", 1)
heading(doc, "2.1 情绪与资产定价", 2)
para(doc, "将情绪与收益相联系的理论基础，建立在噪声交易者模型与套利限制之上：噪声交易者依情绪交易，从而把价格推离基本面；而套利限制阻止理性交易者完全纠正这种错误定价（De Long et al., 1990）。Baker 和 Wurgler（2006）的实证研究表明，情绪波动对难以估值、套利成本高的股票影响更大，例如小盘股、年轻股和高波动股。这一框架既支持“情绪可能对收益具有预测力”的假说，也提示这种预测力可能集中于特定资产或特定时期。")
heading(doc, "2.2 文本情绪的测量", 2)
para(doc, "文本情绪的测量技术经历了三代演进。词典法利用词表统计正面与负面词汇的出现频率，因其透明、可复现而长期被广泛使用。Loughran 和 McDonald（2011）证明通用词典会误判金融词汇，并据此构建了金融专用词表；在中国语境下，Jiang 等（2021）构建了中文金融情感词典（CFSD），构成本项目词典法的基础。机器学习方法，尤其是预训练语言模型，通过从金融语料中学习上下文表示提升了准确性：Malo 等（2014）贡献了 Financial PhraseBank 数据集；Araci（2019）提出 FinBERT，在金融文本上微调 BERT，取得了领先的情绪分类效果。最近，大语言模型被直接用于情绪打分。Lopez-Lira 和 Tang（2026）表明，基于 ChatGPT 的新闻标题情绪得分能够预测次日股票收益，且优于传统方法；Jiang 等（2024, 2025）同样发现，在预测中国股市收益方面，基于大语言模型的情绪优于基于词典的情绪。")
heading(doc, "2.3 新闻情绪与股票收益", 2)
para(doc, "大量实证文献将媒体与新闻情绪同股票收益联系起来。Tetlock（2007）发现高度的媒体悲观情绪预示股价下行压力及其后的反转；Tetlock 等（2008）表明，公司层面新闻中的负面词频预示着更低的盈利与收益。Jiang 等（2019）从公司披露文本中构建管理层情绪指数，发现它是总体收益的强负向预测因子。在中国市场，Gu 和 Zhang（2022）记录到更高的新闻情绪风险与更低的超额收益相伴；Zhang 等（2024）与 He 等（2024）发现新闻情绪能够预测中国股票收益。然而，情绪的预测力并非均匀分布：Garcia（2013）表明它集中于衰退期；Antweiler 和 Frank（2004）发现论坛情绪虽在统计上显著，但经济意义上较小。")
heading(doc, "2.4 因子模型", 2)
para(doc, "为分离情绪在标准风险因子之外的增量预测力，本项目采用 Carhart（1997）四因子模型，该模型在 Fama-French（1993）三因子模型（市场、规模、价值）之上加入动量因子。在四个因子之上再叠加情绪因子，并通过 R² 的变化与情绪系数的统计显著性来评估其增量贡献。")
heading(doc, "2.5 研究缺口与本研究的定位", 2)
para(doc, "综合来看，文献揭示了三个相互关联的缺口。第一，尽管情绪可由词典法、机器学习和大语言模型方法测量，但研究很少在相同数据上评估这些方法，因此结论对方法选择的稳健性仍是一个悬而未决的问题。第二，实证证据集中在大盘指数和个股，而行业层面的科技基金——其持仓集中、难以估值，正是 Baker 和 Wurgler（2006）预测对情绪最敏感的资产——仍然研究不足。第三，情绪的预测力具有情境依赖性（Garcia, 2013; Antweiler & Frank, 2004），这要求在具体市场内部进行谨慎验证，而非假设效应稳定存在。本项目通过在同一中文科技新闻语料上比较三代情绪方法，并在因子模型框架内检验其对科技 ETF 超额收益的预测力，直接回应上述缺口。")

# ============ 3. 研究方法 ============
heading(doc, "3. 研究方法", 1)
heading(doc, "3.1 研究设计", 2)
para(doc, "本项目采用定量实证设计，分为三个阶段。第一阶段，用三种独立打分方法，从大规模中文科技新闻语料中构建日度新闻情绪因子。第二阶段，通过对随机样本进行人工标注来验证打分的可靠性。第三阶段，通过单变量分析和多因子回归，检验该因子对次日 ETF 超额收益的预测力。整个过程通过将第 t 天的情绪因子与第 t+1 天的收益匹配来控制前视偏差。")
heading(doc, "3.2 数据", 2)
para(doc, "使用四类数据来源。新闻数据：通过tushare接口从7*24全球财经快讯收集约 104 万条中国科技新闻（2021-01 至 2026-10），并完成清洗与去重。收益数据：515000 科技 ETF 的日收益率。无风险利率：来自 CSMAR 数据库（TRD_Nrrate）的日度无风险利率。因子数据：来自 CSMAR 的 Carhart 四因子（MKT、SMB、HML、UMD）。")
heading(doc, "3.3 情绪测量", 2)
para(doc, "每条新闻由三种独立方法打分为 [−1, 1] 区间内的连续情绪值。词典法：用 jieba 对文本分词，并对照 CFSD 词典（Jiang et al., 2021）匹配，新闻得分为积极词数与消极词数之差除以二者之和：")
eq_omml(doc, r"s_i = \frac{P_i - N_i}{P_i + N_i}", number="1")
para(doc, "其中 Pi 和 Ni 分别为第 i 条新闻中积极词和消极词的数量；二者均为 0 时得分为 0。这是纯算术过程，无随机性。FinBERT（Araci, 2019）：将文本输入预训练金融情绪模型，新闻得分为正面类别与负面类别预测概率之差：")
eq_omml(doc, r"s_i = P(\mathrm{positive}) - P(\mathrm{negative})", number="2")
para(doc, "通过关闭 dropout（model.eval()）与梯度计算（no_grad()）使推理确定化。大语言模型方法：将每条新闻发送给 DeepSeek，使用固定的系统提示词与 temperature = 0，模型返回标签（positive / neutral / negative）以及 [−1, 1] 区间内的连续得分。因此三种方法均可复现：相同输入产生相同输出。")
heading(doc, "3.4 因子聚合", 2)
para(doc, "日度情绪因子为某一交易日所发布全部新闻条目得分的等权平均：")
eq_omml(doc, r"S_t = \frac{1}{N_t} \sum_{i} s_{i,t}", number="3")
para(doc, "其中 Nt 为第 t 天的新闻条数，s\u1d62,\u209c 为该天第 i 条新闻的得分。")
heading(doc, "3.5 验证", 2)
para(doc, "为验证大语言模型打分的可靠性，随机抽取 100 条新闻，由一位对模型得分不知情的人工标注者独立打分。人工与模型的吻合度为 81%（三分类准确率），Cohen's kappa 为 0.615，表明高度一致（substantial）；方向性一致率为 99%（100 条中仅 1 条出现正负方向相反）。这支持了打分程序的有效性，进而支撑第 4 节零结果的可解释性。")
heading(doc, "3.6 检验设计", 2)
para(doc, "被解释变量为 ETF 的日度超额收益：")
eq_omml(doc, r"R^{ex}_t = R_t - R^f_t", number="4")
para(doc, "其中 Rt 为 ETF 日收益率，Rf\u209c 为日度无风险利率。为避免前视偏差，将第 t 天的情绪因子与第 t+1 天的超额收益匹配。进行两项互补检验。其一为单变量（one-way）分析：将情绪得分与次日超额收益作图（散点图加拟合线），并按情绪五等分分组比较平均超额收益（箱型图）。其二为将情绪因子加入 Carhart 四因子模型：")
eq_omml(doc, r"R^{ex}_{t+1} = \alpha + \beta_M \mathrm{MKT}_t + \beta_S \mathrm{SMB}_t + \beta_H \mathrm{HML}_t + \beta_U \mathrm{UMD}_t + \gamma S_t + \varepsilon_t", number="5")
para(doc, "并通过 γ 的大小与显著性以及 R² 的变化，评估情绪因子的增量预测力。")

# ============ 4. 目前进展 ============
heading(doc, "4. 目前进展", 1)
para(doc, "第一学期已完成以下工作：")
bullet(doc, "（1）数据基础设施：收集、清洗并去重约 104 万条科技新闻（2021—2026 年）。")
bullet(doc, "（2）大规模情绪打分：用词典法和 FinBERT 对全量语料打分（各约 104 万条），并用 DeepSeek 对 2026 年上半年子样本（197,057 条）打分。所有条目级得分均已存储，可供复用。")
bullet(doc, "（3）验证：对 100 条随机样本进行人工标注，与 LLM 得分的 kappa 为 0.615，确认了打分的可靠性。")
bullet(doc, "（4）因子构建：将条目级得分聚合为三种方法各自的日度情绪因子。")
bullet(doc, "（5）单变量分析：在 2026 年上半年窗口（116 个有效观测）中，三种方法的情绪与次日超额收益之间均无统计显著关系（见表 1 与图 1）。")
bullet(doc, "（6）多因子回归：控制 Carhart 四因子后，情绪因子不显著。")

para(doc, "表 1 汇总了单变量结果。三种方法的拟合斜率均接近 0，且无一在常规水平上显著，这与“可信的零结果”一致，而非测量不佳所致。", space_after=4)

tbl = doc.add_table(rows=4, cols=5)
tbl.style = 'Table Grid'
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr = ["方法", "斜率", "t 统计量", "p 值", "R²"]
rows_data = [
    ["词典法（CFSD）", "−0.0099", "0.41", "0.683", "0.0015"],
    ["FinBERT", "−0.0100", "0.48", "0.630", "0.0020"],
    ["DeepSeek", "+0.0047", "0.15", "0.884", "0.0002"],
]
def set_cell(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.size = Pt(10.5)
    run.bold = bold
    set_cn_font(run)
for j, h in enumerate(hdr):
    set_cell(tbl.rows[0].cells[j], h, bold=True)
for i, row in enumerate(rows_data, start=1):
    for j, val in enumerate(row):
        set_cell(tbl.rows[i].cells[j], val)
para(doc, "表 1. 日度情绪与次日超额收益的单变量关系（2026 年上半年，n = 116）。", size=10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)

fig_para = doc.add_paragraph()
fig_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
fig_para.paragraph_format.space_after = Pt(4)
imgs = [
    (FIG_DIR + r"\1_词典法_散点图.png", "(a) 词典法"),
    (FIG_DIR + r"\3_FinBERT_散点图.png", "(b) FinBERT"),
    (FIG_DIR + r"\5_DeepSeek_散点图.png", "(c) DeepSeek"),
]
for path, lbl in imgs:
    run = fig_para.add_run()
    try:
        run.add_picture(path, width=Inches(2.05))
    except Exception:
        run.add_text("[" + lbl + " 图片]")
para(doc, "图 1. 三种方法的日度情绪与次日超额收益（2026 年上半年）。红线为最小二乘拟合；所有斜率在统计上均与 0 无显著差异。", size=10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

# ============ 5. 主要学习与理解 ============
heading(doc, "5. 主要学习与理解", 1)
para(doc, "通过本学期的研究，我对文本情绪因子的构建与检验获得了端到端的完整理解。我学会了区分两个常被混淆的概念：测量效度（情绪得分是否正确？）与预测效度（情绪因子能否预测收益？）。我也学会了把零结果视为一种信息而非失败：由于打分已经过独立验证（kappa = 0.615），关系的缺失是一个可信的负向发现，而非测量不佳的产物。")
para(doc, "在技术上，我掌握了中文文本分词与词典打分、预训练语言模型的确定性推理、大语言模型的批量 API 调用、高频文本数据的日度聚合，以及使用标准资产定价因子的回归分析等实践技能。")

# ============ 6. 第二学期计划 ============
heading(doc, "6. 第二学期计划与时间线", 1)
para(doc, "第二学期将聚焦于巩固实证结果、扩展稳健性检验以及撰写完整论文。计划的关键节点如下：")
bullet(doc, "在预算允许的情况下，将 DeepSeek 打分扩展至更长的窗口，并在更长样本上重新运行单变量与多因子检验。")
bullet(doc, "开展额外的稳健性检验：替代的滞后结构（t+2 至 t+5）、周度与月度聚合、除超额收益外的市场调整收益（R − Rm），以及按情绪状态的子样本分析。")
bullet(doc, "将分析从指数层面扩展到行业或个股层面，以考察横截面差异。")
bullet(doc, "撰写完整论文，整合引言、文献综述、方法、结果与讨论。")
para(doc, "表 2 给出了第二学期的拟议时间线。", space_after=4)

tbl2 = doc.add_table(rows=6, cols=3)
tbl2.style = 'Table Grid'
tbl2.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr2 = ["时间段", "任务", "里程碑 / 交付物"]
rows2 = [
    ["2027 年 2 月", "扩展 DeepSeek 打分；组装更长样本", "扩展窗口的条目级得分"],
    ["2027 年 2—3 月", "稳健性检验（滞后结构、聚合、市场调整收益）", "稳健性结果表格"],
    ["2027 年 3—4 月", "向行业 / 个股层面的横截面扩展", "横截面回归结果"],
    ["2027 年 4—5 月", "撰写完整论文初稿", "各章完整初稿"],
    ["2027 年 5—6 月", "修改、定稿并提交", "最终论文提交"],
]
for j, h in enumerate(hdr2):
    set_cell(tbl2.rows[0].cells[j], h, bold=True)
for i, row in enumerate(rows2, start=1):
    for j, val in enumerate(row):
        c = tbl2.rows[i].cells[j]
        c.text = ""
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run(val)
        run.font.size = Pt(10.5)
        set_cn_font(run)
para(doc, "表 2. 第二学期拟议时间线。", size=10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

# ============ 7. 主要挑战 ============
heading(doc, "7. 主要挑战与风险应对", 1)
para(doc, "已遇到或预计将遇到的主要挑战，以及相应的应对措施如下：")
bullet(doc, "内容审核。少量新闻（197,057 条中的 14 条）被 LLM 的内容审核拦截而不得不剔除。我们以透明的方式处理——标记并丢弃这些条目，而非伪造得分；鉴于其占比极小，这一剔除对聚合因子的影响可忽略不计。")
bullet(doc, "零结果。核心发现是日度新闻情绪对次日 ETF 超额收益无可检测的预测力。与其掩盖，不如将其视为经过验证的负向发现，并进一步考察预测力是否在更低频或特定状态下显现。")
bullet(doc, "噪声与短样本。ETF 日收益率噪声大，样本相对较短，限制了统计功效。将通过稳健性检验（第 6 节）以及尽可能更长的估计窗口来应对。")
bullet(doc, "LLM 打分的成本与耗时。全量语料的 LLM 打分成本高昂，需要在样本长度与预算之间权衡。当前方案优先采用高性价比的子样本，并复用所有已存储的得分，因此后续分析无需重复打分。")

# ============ 8. 需要发展的技能 ============
heading(doc, "8. 需要发展的技能与知识", 1)
bullet(doc, "更高级的资产定价计量方法，包括含持久性回归变量的预测回归推断，以及 Newey-West 标准误。")
bullet(doc, "面向中文金融文本的领域专用语言模型微调。")
bullet(doc, "学术写作，以及金融研究中零结果的呈现方式。")
doc.add_page_break()

# ============ 参考文献 ============
heading(doc, "参考文献", 1)
para(doc, "以下为正文实际引用的参考文献（APA 格式，保留英文原文）。", size=11, space_after=6)
for item in REFS:
    ref_para(doc, item)

OUT = r"C:\Users\98097\Desktop\MTH301_Interim_Report_中文版.docx"
doc.save(OUT)
print("已生成:", OUT)
print("参考文献条数:", len(REFS))
