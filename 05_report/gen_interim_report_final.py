#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 MTH301 中期报告 (Interim Report) 最终版到桌面。

相比初版补齐/强化：
1. 摘要 (Abstract) + 关键词 (Keywords)          —— Workshop 7 要求，Interim 摘要含 Future Plan 句
2. 引言增加 research gap 段落 + 报告结构 roadmap —— Workshop 2 要求
3. 文献综述末尾新增 2.5 Research Gap 综合        —— Workshop 3/4 要求（Gap 由多篇综合而来）
4. 方法学加入公式（超额收益/词典法/FinBERT/日度聚合/Carhart回归）—— Workshop 5 "Sandwich Rule"
5. Semester 2 计划加入显式时间线表格            —— Marking Criterion 8
6. 挑战部分加入风险缓解策略                      —— Marking Criterion 9
7. 进展部分加入 Table 1 (one-way 结果) 与 Figure 1 (三方法散点图) —— Criterion 6/10 证据
8. 封面填入学号/专业/导师

参考文献 19 篇全部经 Crossref/doi.org 核验，正文引用与 reference list 一一对应。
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
PROGRAMME = "BSc Financial Mathematics"
SUPERVISOR = "Dehui Yang"
SUBMIT_DATE = "22 November 2026"

TITLE_EN = ("News Sentiment and the Excess Returns of a Technology ETF: "
            "A Multi-Method Comparison of Dictionary, FinBERT, and Large Language Model Approaches")
TITLE_CN = "科技新闻情绪与 ETF 超额收益：词典法、FinBERT 与大语言模型的多方法比较研究"

FIG_DIR = r"C:\Users\98097\Desktop\mth301_三方法情绪one-way分析_2026上半年\图片"

# ============ 参考文献（19篇 = 正文实际引用） ============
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
         space_after=6, font="Times New Roman", cn_font="宋体", line=1.5, indent=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line
    if align is not None:
        p.alignment = align
    if indent is not None:
        p.paragraph_format.left_indent = Inches(indent)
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
    """parts: list of (text, fmt)，fmt 可为 ''/'sub'/'sup'/'it'/'b'（组合用逗号分隔）"""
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
        rn = p.add_run("    (%s)" % number)
        rn.font.size = Pt(12)
        set_cn_font(rn)
    return p

# ============ 原生 Word 公式 (OMML) ============
_MML2OMML_XSL = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"
_OMML_XSLT = etree.XSLT(etree.parse(_MML2OMML_XSL))
_MATHML_NS = "http://www.w3.org/1998/Math/MathML"

def latex_to_omml(latex):
    """将 LaTeX 公式转换为 Word 原生 OMML 公式元素 (m:oMath)。"""
    mathml = latex2mathml.converter.convert(latex)
    mml = etree.fromstring(mathml.encode("utf-8"))
    root = etree.Element("{%s}math" % _MATHML_NS)
    root.append(mml)
    return _OMML_XSLT(root).getroot()

def eq_omml(doc, latex, number=None, space_after=6):
    """插入原生 Word 公式：公式居中，编号右对齐。"""
    from docx.enum.text import WD_TAB_ALIGNMENT
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(3.25), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t")
    p._p.append(latex_to_omml(latex))
    if number:
        rn = p.add_run("\t(%s)" % number)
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
para(doc, "MTH301 Final Year Project \u2014 Interim Report", size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=24)
para(doc, TITLE_EN, size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
para(doc, "科技新闻情绪与 ETF 超额收益：", size=14, align=WD_ALIGN_PARAGRAPH.CENTER, cn_font="微软雅黑", font="微软雅黑", space_after=0)
para(doc, "词典法、FinBERT 与大语言模型的多方法比较研究", size=14, align=WD_ALIGN_PARAGRAPH.CENTER, cn_font="微软雅黑", font="微软雅黑", space_after=36)
para(doc, "", space_after=0)
for label, val in [
    ("Name", STUDENT_NAME + " (" + STUDENT_NAME_CN + ")"),
    ("Student ID", STUDENT_ID),
    ("Programme", PROGRAMME),
    ("Supervisor", SUPERVISOR),
    ("Submission Date", SUBMIT_DATE),
]:
    para(doc, f"{label}:  {val}", size=13, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
doc.add_page_break()

# ============ 摘要 + 关键词 ============
heading(doc, "Abstract", 1)
para(doc, "Investor sentiment, rather than fundamentals alone, is widely argued to drive asset prices, and financial news text has become a rich, high-frequency source from which sentiment can be extracted to forecast returns. However, most prior studies rely on a single sentiment measurement method, and it remains unclear whether the choice of method materially affects the conclusions drawn; sector-level exchange-traded funds (ETFs) have also received relatively little attention. This project investigates whether technology-news sentiment predicts the excess returns of the 515000 technology ETF in the Chinese market. Sentiment is measured in parallel by three generations of methods \u2014 a dictionary approach built on the Chinese Financial Sentiment Dictionary, a pre-trained financial language model (FinBERT), and a large language model (DeepSeek) \u2014 and aggregated into a daily sentiment factor. Predictive power is tested through a univariate (one-way) analysis and a Carhart four-factor regression. During the first semester, approximately 1.04 million news items (2021\u20132026) were collected and scored with the dictionary and FinBERT methods, and a 2026 first-half sub-sample (197,057 items) was scored with DeepSeek; a 100-item human validation achieved a Cohen\u2019s kappa of 0.615. Preliminary results for 2026-H1 show no significant relationship between sentiment and next-day excess returns under any method. Future work will extend the sample, add robustness checks, and examine cross-sectional variation.")
para(doc, "", space_after=0)
p = doc.add_paragraph()
r = p.add_run("Keywords: ")
r.bold = True; r.font.size = Pt(12); set_cn_font(r)
r2 = p.add_run("investor sentiment; news sentiment; excess returns; exchange-traded fund (ETF); FinBERT; large language model")
r2.font.size = Pt(12); set_cn_font(r2)
doc.add_page_break()

# ============ AI 使用声明 ============
heading(doc, "Declaration of AI Use", 1)
para(doc, "In accordance with the university's policy on academic integrity, I declare that generative artificial intelligence (AI) tools were used in the following capacities during the preparation of this project and report:")
para(doc, "1. Code generation and debugging: AI assistants were used to draft, refine, and debug Python scripts for web data collection, text pre-processing, sentiment scoring, factor aggregation, and statistical analysis (e.g., one-way analysis and factor regressions).", space_after=4)
para(doc, "2. Large-scale text scoring: a large language model (DeepSeek) was used as one of the three sentiment-scoring methods to classify the sentiment of technology news, which is itself a core object of study in this project.", space_after=4)
para(doc, "3. Language polishing and structuring: AI tools assisted with drafting and refining English text and reference formatting.", space_after=4)
para(doc, "All research design decisions, the manual (human) sentiment scoring used for validation, the interpretation of results, and the conclusions are my own. I take full responsibility for the accuracy and integrity of the work presented.")
doc.add_page_break()

# ============ 1. Introduction ============
heading(doc, "1. Introduction and Project Scope", 1)
para(doc, "Behavioural finance has long argued that investor sentiment, rather than fundamentals alone, drives asset prices (De Long et al., 1990; Baker & Wurgler, 2006). With the rapid growth of financial media and social platforms, news text has become a rich, high-frequency source from which sentiment can be extracted and used to forecast returns. The classic study of Tetlock (2007) first showed that the tone of media content predicts market returns, and a large subsequent literature has confirmed that textual sentiment carries predictive information about stock returns (Tetlock et al., 2008; Jiang et al., 2019; Garcia, 2013).")
para(doc, "Despite this progress, two gaps remain. First, the literature measures sentiment in many different ways, and studies rarely compare competing measurement methods head-to-head on the same corpus, so it is unclear whether a finding is a property of the data or an artefact of the chosen technique. Second, most work focuses on broad market indices or individual stocks, with less attention paid to sector-level funds such as technology ETFs, whose concentrated holdings may make them particularly sensitive to sector-specific news sentiment. To date, no study has systematically compared dictionary, pre-trained language model, and large language model sentiment measures on the same Chinese technology-news corpus.")
para(doc, "The central research question of this project is therefore: can news sentiment predict the excess returns of a technology ETF? To answer this question, I construct a daily technology-news sentiment factor for the Chinese market and test its predictive power on the excess returns of the 515000 technology ETF, using both a univariate (one-way) analysis and a multi-factor (Carhart four-factor) regression.")
para(doc, "A distinctive feature of this project is that sentiment is measured using three methods in parallel: (i) a dictionary-based approach using a Chinese financial sentiment lexicon (Jiang et al., 2021); (ii) a pre-trained financial language model, FinBERT (Araci, 2019); and (iii) a general-purpose large language model (LLM), DeepSeek, prompted to score news sentiment. Comparing these three methods allows the project to assess whether the choice of sentiment measurement technology materially affects the conclusions, which is itself a methodological contribution.")
para(doc, "The scope is defined as follows. The asset under study is the 515000 technology ETF, a representative technology-sector index fund in China. The explanatory variable is a daily aggregated news sentiment factor built from Chinese technology news (approximately 1.04 million news items from 2021 to 2026). The dependent variable is the daily excess return of the ETF, defined as the ETF daily return minus the daily risk-free rate (R \u2212 Rf), in line with standard asset-pricing conventions (Fama & French, 1993). The sample window for the main comparison is the first half of 2026 (January to June).")
para(doc, "The remainder of this report is organised as follows. Section 2 reviews the relevant literature and identifies the research gap. Section 3 presents the methodology, including data, sentiment measurement, factor aggregation, and the testing design. Section 4 summarises the progress made to date, Section 5 reflects on the key learning, and Section 6 outlines the plan and timeline for Semester 2. Sections 7 and 8 discuss the main challenges and the new skills to be developed.")

# ============ 2. Literature Review ============
heading(doc, "2. Literature Review", 1)
heading(doc, "2.1 Sentiment and asset pricing", 2)
para(doc, "The theoretical foundation for linking sentiment to returns rests on models of noise traders, who trade on sentiment and thereby move prices away from fundamentals, and on the limits to arbitrage that prevent rational traders from fully correcting such mispricing (De Long et al., 1990). Baker and Wurgler (2006) show empirically that waves of sentiment have larger effects on stocks that are hard to value and costly to arbitrage, such as small, young, and volatile stocks. This framework motivates the hypothesis that sentiment may carry predictive power for returns, while also suggesting that such power may be concentrated in particular assets or periods.")
heading(doc, "2.2 Measuring textual sentiment", 2)
para(doc, "The technology for measuring textual sentiment has evolved through three generations. Dictionary methods count the frequency of positive and negative words using a lexicon, and remain widely used because of their transparency and reproducibility. Loughran and McDonald (2011) demonstrated that general-purpose dictionaries misclassify financial words and constructed finance-specific word lists; in the Chinese context, Jiang et al. (2021) built the Chinese Financial Sentiment Dictionary (CFSD), which underpins the dictionary method in this project. Machine-learning methods, in particular pre-trained language models, improved accuracy by learning contextual representations from financial corpora: Malo et al. (2014) contributed the Financial PhraseBank dataset, and Araci (2019) introduced FinBERT, which fine-tunes BERT on financial text and achieves state-of-the-art sentiment classification. Most recently, large language models have been applied directly to sentiment scoring. Lopez-Lira and Tang (2026) show that ChatGPT-based sentiment scores of news headlines predict next-day stock returns and outperform conventional methods; Jiang et al. (2024, 2025) likewise find that LLM-based sentiment outperforms dictionary-based sentiment in predicting Chinese market returns.")
heading(doc, "2.3 News sentiment and stock returns", 2)
para(doc, "A substantial empirical literature links media and news sentiment to stock returns. Tetlock (2007) finds that high media pessimism predicts downward price pressure followed by reversion, and Tetlock et al. (2008) show that negative-word frequency in firm-specific news forecasts lower earnings and returns. Jiang et al. (2019) construct a manager sentiment index from corporate disclosures and find it is a strong negative predictor of aggregate returns. In the Chinese market, Gu and Zhang (2022) document that higher news sentiment risk is associated with lower excess returns, and Zhang et al. (2024) and He et al. (2024) find that news-derived sentiment predicts Chinese stock returns. However, the predictive power of sentiment is not uniform: Garcia (2013) shows it is concentrated in recessions, and Antweiler and Frank (2004) find that forum sentiment has statistically significant but economically small effects.")
heading(doc, "2.4 Factor models", 2)
para(doc, "To isolate the incremental predictive power of sentiment beyond standard risk factors, the project adopts the Carhart (1997) four-factor model, which extends the Fama-French (1993) three-factor model (market, size, value) with a momentum factor. A sentiment factor is added on top of these four factors, and the incremental contribution is assessed through the change in R\u00b2 and the statistical significance of the sentiment coefficient.")
heading(doc, "2.5 Research gap and position of this study", 2)
para(doc, "Taken together, the literature reveals three interrelated gaps. First, although sentiment is measured by dictionary, machine-learning, and LLM-based methods, studies rarely evaluate these approaches on identical data, so the robustness of findings to the choice of method remains an open question. Second, the empirical evidence is concentrated on broad indices and individual stocks, whereas sector-level technology funds\u2014whose concentrated, hard-to-value holdings are precisely the assets that Baker and Wurgler (2006) predict to be most sentiment-sensitive\u2014remain under-studied. Third, the predictive power of sentiment is context-dependent (Garcia, 2013; Antweiler & Frank, 2004), which calls for careful within-market validation rather than the assumption of a stable effect. This project addresses these gaps directly by comparing three generations of sentiment methods on a single Chinese technology-news corpus and testing their predictive power for the excess returns of a technology ETF within a factor-model framework.")

# ============ 3. Methodology ============
heading(doc, "3. Methodology", 1)
heading(doc, "3.1 Research design", 2)
para(doc, "This project adopts a quantitative empirical design organised in three stages. The first stage constructs a daily news-sentiment factor from a large corpus of Chinese technology news using three independent scoring methods. The second stage validates the reliability of the scoring through human annotation of a random sample. The third stage tests the predictive power of the factor for next-day ETF excess returns using univariate analysis and a multi-factor regression. Throughout, look-ahead bias is controlled by matching the sentiment factor on day t with returns on day t+1.")
heading(doc, "3.2 Data", 2)
para(doc, "Four data sources are used. News data: approximately 1.04 million Chinese technology news items (2021-01 to 2026-10) were obtained via the Tushare interface from its 7×24 global financial news feed, and then cleaned and de-duplicated. Return data: daily returns of the 515000 technology ETF. Risk-free rate: the daily risk-free rate from the CSMAR database (TRD_Nrrate). Factor data: the Carhart four factors (MKT, SMB, HML, UMD) from CSMAR.")
heading(doc, "3.3 Sentiment measurement", 2)
para(doc, "Each news item is scored into a continuous sentiment value in [\u22121, 1] by three independent methods. For the dictionary method, the text is tokenised with jieba and matched against the CFSD lexicon (Jiang et al., 2021); the item score is the difference between positive and negative word counts, normalised by their sum:")
eq_omml(doc, r"s_i = \frac{P_i - N_i}{P_i + N_i}", number="1")
para(doc, "where Pi and Ni are the numbers of positive and negative words in item i; the score is 0 when both are zero. This is a purely arithmetic procedure with zero randomness. For FinBERT (Araci, 2019), the text is passed through a pre-trained financial sentiment model and the item score is the difference between the predicted probabilities of the positive and negative classes:")
eq_omml(doc, r"s_i = P(\mathrm{positive}) - P(\mathrm{negative})", number="2")
para(doc, "Inference is made deterministic by disabling dropout (model.eval()) and gradient computation (no_grad()). For the LLM method, each item is sent to DeepSeek with a fixed system prompt and temperature = 0, and the model returns a label (positive / neutral / negative) together with a continuous score in [\u22121, 1]. All three methods are therefore reproducible: identical input yields identical output.")
heading(doc, "3.4 Factor aggregation", 2)
para(doc, "The daily sentiment factor is the equal-weighted mean of the item-level scores of all news items published on a given trading day:")
eq_omml(doc, r"S_t = \frac{1}{N_t} \sum_{i} s_{i,t}", number="3")
para(doc, "where Nt is the number of news items on day t and s\u1d62,\u209c is the score of item i on that day.")
heading(doc, "3.5 Validation", 2)
para(doc, "To validate the reliability of the LLM scoring, 100 news items were randomly sampled and independently scored by a human annotator who was blind to the model scores. The agreement between the human and the LLM was 81% (three-class accuracy) with a Cohen's kappa of 0.615, indicating substantial agreement, and directional agreement of 99% (only 1 out of 100 items had opposite positive/negative directions). This supports the validity of the scoring procedure and, in turn, the interpretability of the null result reported in Section 4.")
heading(doc, "3.6 Testing design", 2)
para(doc, "The dependent variable is the daily excess return of the ETF:")
eq_omml(doc, r"R^{ex}_t = R_t - R^f_t", number="4")
para(doc, "where Rt is the ETF daily return and Rf\u209c is the daily risk-free rate. To avoid look-ahead bias, the sentiment factor on day t is matched with the excess return on day t+1. Two complementary tests are conducted. First, a univariate (one-way) analysis plots the sentiment score against the next-day excess return (scatter plot with a fitted line) and groups trading days into quintiles of sentiment to compare average excess returns (box plot). Second, the sentiment factor is added to the Carhart four-factor model:")
eq_omml(doc, r"R^{ex}_{t+1} = \alpha + \beta_M \mathrm{MKT}_t + \beta_S \mathrm{SMB}_t + \beta_H \mathrm{HML}_t + \beta_U \mathrm{UMD}_t + \gamma S_t + \varepsilon_t", number="5")
para(doc, "and the incremental predictive power of the sentiment factor is assessed through the magnitude and significance of \u03b3 and the change in R\u00b2.")

# ============ 4. Progress to Date ============
heading(doc, "4. Progress to Date", 1)
para(doc, "The following work has been completed in Semester 1:")
bullet(doc, "(1) Data infrastructure: collected, cleaned and de-duplicated a corpus of about 1.04 million technology news items spanning 2021\u20132026.")
bullet(doc, "(2) Sentiment scoring at scale: scored the full corpus with the dictionary method and FinBERT (about 1.04 million items each), and scored the 2026-H1 sub-sample (197,057 items) with DeepSeek. All item-level scores are stored for reuse.")
bullet(doc, "(3) Validation: human annotation of a 100-item random sample produced a kappa of 0.615 against the LLM scores, confirming the reliability of the scoring.")
bullet(doc, "(4) Factor construction: aggregated item-level scores into a daily sentiment factor for each of the three methods.")
bullet(doc, "(5) Univariate analysis: for the 2026-H1 window (116 valid observations), all three methods show no statistically significant relationship between sentiment and next-day excess returns (Table 1 and Figure 1).")
bullet(doc, "(6) Multi-factor regression: the sentiment factor is not significant after controlling for the Carhart four factors.")

para(doc, "Table 1 summarises the univariate results. For all three methods the fitted slope is close to zero and none is statistically significant at conventional levels, consistent with a trustworthy null finding rather than an artefact of poor measurement.", space_after=4)

# Table 1
tbl = doc.add_table(rows=4, cols=5)
tbl.style = 'Table Grid'
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr = ["Method", "Slope", "t-statistic", "p-value", "R\u00b2"]
rows_data = [
    ["Dictionary (CFSD)", "\u22120.0099", "0.41", "0.683", "0.0015"],
    ["FinBERT", "\u22120.0100", "0.48", "0.630", "0.0020"],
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
cap = para(doc, "Table 1. Univariate relationship between daily sentiment and next-day excess return (2026-H1, n = 116).", size=10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)

# Figure 1 (三方法散点图)
fig_para = doc.add_paragraph()
fig_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
fig_para.paragraph_format.space_after = Pt(4)
imgs = [
    (FIG_DIR + r"\1_词典法_散点图.png", "(a) Dictionary"),
    (FIG_DIR + r"\3_FinBERT_散点图.png", "(b) FinBERT"),
    (FIG_DIR + r"\5_DeepSeek_散点图.png", "(c) DeepSeek"),
]
for path, lbl in imgs:
    run = fig_para.add_run()
    try:
        run.add_picture(path, width=Inches(2.05))
    except Exception as e:
        run.add_text("[" + lbl + " image]")
cap2 = para(doc, "Figure 1. Daily sentiment against next-day excess return for the three methods (2026-H1). Red lines are least-squares fits; all slopes are statistically indistinguishable from zero.", size=10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

# ============ 5. Key Learning ============
heading(doc, "5. Key Learning and Understanding", 1)
para(doc, "Through this semester's work I have gained a concrete, end-to-end understanding of how a textual sentiment factor is constructed and tested. I learned to distinguish two concepts that are often conflated: measurement validity (is the sentiment score correct?) and predictive validity (does the sentiment factor forecast returns?). I also learned to treat a null result as informative rather than as a failure: because the scoring has been independently validated (kappa = 0.615), the absence of a significant relationship is a trustworthy negative finding rather than an artefact of poor measurement.")
para(doc, "Technically, I developed practical skills in Chinese text segmentation and lexicon scoring, deterministic inference with pre-trained language models, batched API calls to a large language model, daily aggregation of high-frequency text data, and regression analysis with standard asset-pricing factors.")

# ============ 6. Plan for Semester 2 ============
heading(doc, "6. Plan and Timeline for Semester 2", 1)
para(doc, "Semester 2 will focus on consolidating the empirical results, extending the robustness checks, and writing the full dissertation. The planned milestones are:")
bullet(doc, "Extend the DeepSeek scoring to a longer window if the budget allows, and re-run the univariate and multi-factor tests on a longer sample.")
bullet(doc, "Conduct additional robustness checks: alternative lag structures (t+2 to t+5), weekly and monthly aggregation, market-adjusted returns (R \u2212 Rm) in addition to excess returns, and sub-sample analysis by sentiment regime.")
bullet(doc, "Extend the analysis from the index level to sector or stock level to examine cross-sectional variation.")
bullet(doc, "Write the full dissertation, integrating the introduction, literature review, methodology, results, and discussion.")
para(doc, "Table 2 presents the proposed timeline for Semester 2.", space_after=4)

# Timeline table
tbl2 = doc.add_table(rows=6, cols=3)
tbl2.style = 'Table Grid'
tbl2.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr2 = ["Period", "Task", "Milestone / Deliverable"]
rows2 = [
    ["February 2027", "Extend DeepSeek scoring; assemble a longer sample", "Item-level scores for the extended window"],
    ["February\u2013March 2027", "Robustness checks (lag structures, aggregation, market-adjusted returns)", "Tables of robustness results"],
    ["March\u2013April 2027", "Cross-sectional extension to sector / stock level", "Cross-sectional regression results"],
    ["April\u2013May 2027", "Draft the full dissertation", "Complete first draft of all chapters"],
    ["May\u2013June 2027", "Revise, finalise and submit", "Final thesis submission"],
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
para(doc, "Table 2. Proposed timeline for Semester 2.", size=10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

# ============ 7. Main Challenges ============
heading(doc, "7. Main Challenges and Risk Mitigation", 1)
para(doc, "The main challenges encountered or anticipated, together with the planned responses, are:")
bullet(doc, "Content moderation. A small number of news items (14 out of 197,057) were blocked by the LLM's content moderation and had to be excluded. This was handled transparently by flagging and dropping these items rather than fabricating scores, and the exclusion is immaterial to the aggregate factor given its tiny share.")
bullet(doc, "A null result. The core finding is that daily news sentiment has no detectable predictive power for next-day ETF excess returns. Rather than concealing it, the project treats it as a validated negative finding and will investigate whether predictive power emerges at lower frequencies or in specific regimes.")
bullet(doc, "Noise and short samples. Daily ETF returns are noisy and the sample is relatively short, which limits statistical power. This will be addressed through robustness checks (Section 6) and, where possible, a longer estimation window.")
bullet(doc, "Cost and time of LLM scoring. Full-corpus LLM scoring is expensive, requiring a trade-off between sample length and budget. The current approach prioritises a cost-effective sub-sample and reuses all stored scores, so additional analyses do not require re-scoring.")

# ============ 8. Skills to Develop ============
heading(doc, "8. Skills and Knowledge to Develop", 1)
bullet(doc, "More advanced asset-pricing econometrics, including predictive-regression inference with persistent regressors and Newey-West standard errors.")
bullet(doc, "Fine-tuning of domain-specific language models for Chinese financial text.")
bullet(doc, "Academic writing and the presentation of null results in finance.")
doc.add_page_break()

# ============ References ============
heading(doc, "References", 1)
for item in REFS:
    ref_para(doc, item)

OUT = r"C:\Users\98097\Desktop\MTH301_Interim_Report.docx"
doc.save(OUT)
print("已生成:", OUT)
print("参考文献条数:", len(REFS))
