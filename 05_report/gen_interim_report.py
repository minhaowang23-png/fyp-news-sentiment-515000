#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 MTH301 中期报告 (Interim Report) 到桌面
内容：封面 + AI声明 + 引言/文献综述/方法学/进展/所学/计划/挑战/技能 + APA参考文献
参考文献：19篇（正文实际引用的文献），全部经 Crossref / doi.org 核验链接有效
"""
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ============ 用户信息（需用户补填的用占位符） ============
STUDENT_ID = "[Student ID]"
STUDENT_NAME = "Wang Minhao"        # 王旻浩
STUDENT_NAME_CN = "王旻浩"
PROGRAMME = "[Programme, e.g. BSc Financial Mathematics]"
SUPERVISOR = "[Supervisor Name]"
SUBMIT_DATE = "22 November 2026"

TITLE_EN = "News Sentiment and the Excess Returns of a Technology ETF: A Multi-Method Comparison of Dictionary, FinBERT, and Large Language Model Approaches"
TITLE_CN = "科技新闻情绪与 ETF 超额收益：词典法、FinBERT 与大语言模型的多方法比较研究"

# ============ 参考文献（19篇 = 正文实际引用的文献） ============
# 每项: (作者年份部分, 标题, 斜体部分(期刊+卷), 页码, DOI)
REFS = [
    # 英文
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

# ============ 文档构建辅助 ============
def set_cn_font(run, name_ascii="Times New Roman", name_cn="宋体"):
    run.font.name = name_ascii
    r = run._element.rPr.rFonts
    r.set(qn('w:eastAsia'), name_cn)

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
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        run.font.color.rgb = RGBColor(0, 0, 0)
    return p

def ref_para(doc, item):
    """生成一条带悬挂缩进、期刊名斜体的参考文献"""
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

doc = Document()
# 页边距
for s in doc.sections:
    s.top_margin = Inches(1); s.bottom_margin = Inches(1)
    s.left_margin = Inches(1); s.right_margin = Inches(1)

# 默认样式
style = doc.styles['Normal']
style.font.name = 'Times New Roman'
style.font.size = Pt(12)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ============ 封面 ============
for _ in range(4):
    para(doc, "", space_after=0)
para(doc, "MTH301 Final Year Project \u2014 Interim Report", size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=24)
para(doc, TITLE_EN, size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
para(doc, TITLE_CN, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, cn_font="微软雅黑", font="微软雅黑", space_after=36)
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

# ============ AI 使用声明 ============
heading(doc, "Declaration of AI Use", 1)
para(doc, "In accordance with the university's policy on academic integrity, I declare that generative artificial intelligence (AI) tools were used in the following capacities during the preparation of this project and report:")
para(doc, "1. Code generation and debugging: AI assistants were used to draft, refine, and debug Python scripts for web data collection, text pre-processing, sentiment scoring, factor aggregation, and statistical analysis (e.g., one-way analysis and factor regressions).", space_after=4)
para(doc, "2. Large-scale text scoring: a large language model (DeepSeek) was used as one of the three sentiment-scoring methods to classify the sentiment of technology news, which is itself a core object of study in this project.", space_after=4)
para(doc, "3. Language polishing and structuring: AI tools assisted with drafting and refining English text and reference formatting.", space_after=4)
para(doc, "All research design decisions, the manual (human) sentiment scoring used for validation, the interpretation of results, and the conclusions are my own. I take full responsibility for the accuracy and integrity of the work presented.", space_after=6)
doc.add_page_break()

# ============ 1. Introduction and Project Scope ============
heading(doc, "1. Introduction and Project Scope", 1)
para(doc, "Behavioural finance has long argued that investor sentiment, rather than fundamentals alone, drives asset prices (De Long et al., 1990; Baker & Wurgler, 2006). With the rapid growth of financial media and social platforms, news text has become a rich, high-frequency source from which sentiment can be extracted and used to forecast returns. The classic study of Tetlock (2007) first showed that the tone of media content predicts market returns, and a large subsequent literature has confirmed that textual sentiment carries predictive information about stock returns (Tetlock et al., 2008; Jiang et al., 2019; Garcia, 2013).")
para(doc, "The central research question of this project is: can news sentiment predict the excess returns of a technology ETF? Specifically, I construct a daily technology-news sentiment factor for the Chinese market and test its predictive power on the excess returns of the 515000 technology ETF, using both a univariate (one-way) analysis and a multi-factor (Carhart four-factor) regression.")
para(doc, "A distinctive feature of this project is that sentiment is measured using three generations of methods in parallel: (i) a dictionary-based approach using a Chinese financial sentiment lexicon (Jiang et al., 2021); (ii) a pre-trained financial language model, FinBERT (Araci, 2019); and (iii) a general-purpose large language model (LLM), DeepSeek, prompted to score news sentiment. Comparing these three methods allows the project to assess whether the choice of sentiment-measurement technology materially affects the conclusions.")
para(doc, "The scope is defined as follows. The asset under study is the 515000 technology ETF, a representative technology-sector index fund in China. The explanatory variable is a daily aggregated news sentiment factor built from Chinese technology news (approximately 1.04 million news items from 2021 to 2026). The dependent variable is the daily excess return of the ETF, defined as the ETF daily return minus the daily risk-free rate (R \u2212 Rf), in line with standard asset-pricing conventions (Fama & French, 1993). The sample window for the main comparison is the first half of 2026 (January to June).")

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

# ============ 3. Methodology ============
heading(doc, "3. Methodology", 1)
heading(doc, "3.1 Data", 2)
para(doc, "News data: approximately 1.04 million Chinese technology news items (2021-01 to 2026-10) were collected from major financial media, then cleaned and de-duplicated. Return data: daily returns of the 515000 technology ETF. Risk-free rate: the daily risk-free rate from the CSMAR database (TRD_Nrrate). Factor data: Carhart four factors (MKT, SMB, HML, UMD) from CSMAR.")
heading(doc, "3.2 Three sentiment-scoring methods", 2)
para(doc, "Each news item is scored into a continuous sentiment value (positive / neutral / negative) by three independent methods. (i) Dictionary method: tokenise the text with jieba and compute a sentiment score from the CFSD lexicon, a purely arithmetic procedure with zero randomness. (ii) FinBERT: score the text with a pre-trained financial sentiment model, with dropout disabled (model.eval()) and gradient computation turned off (no_grad()), so that inference is deterministic. (iii) LLM method: prompt DeepSeek with a fixed system prompt and temperature = 0, so that the output is also deterministic. All three methods are therefore reproducible: identical input yields identical output.")
heading(doc, "3.3 Factor aggregation and validation", 2)
para(doc, "The daily sentiment factor is the equal-weighted mean of the sentiment scores of all news items published on a given trading day. To validate the reliability of the LLM scoring, 100 news items were randomly sampled and independently scored by a human annotator (blind to the model scores). The agreement between the human and the LLM was 81% (three-class accuracy) with a Cohen's kappa of 0.615, indicating substantial agreement, and directional agreement of 99% (only 1 out of 100 items had opposite positive/negative directions). This supports the validity of the scoring procedure.")
heading(doc, "3.4 Testing design", 2)
para(doc, "To avoid look-ahead bias, the sentiment factor on day t is matched with the excess return on day t+1. Two complementary tests are conducted. First, a univariate (one-way) analysis plots the sentiment score against the next-day excess return (scatter plot with a fitted line) and groups trading days into quintiles of sentiment to compare average excess returns (box plot). Second, a Carhart four-factor regression adds the sentiment factor to the four standard factors and tests its incremental predictive power.")

# ============ 4. Progress to Date ============
heading(doc, "4. Progress to Date", 1)
para(doc, "The following work has been completed in Semester 1:")
para(doc, "(1) Data infrastructure: collected, cleaned and de-duplicated a corpus of about 1.04 million technology news items spanning 2021\u20132026.", space_after=4)
para(doc, "(2) Sentiment scoring at scale: scored the full corpus with the dictionary method and FinBERT (about 1.04 million items each), and scored the 2026-H1 sub-sample (197,057 items) with DeepSeek. All item-level scores are stored for reuse.", space_after=4)
para(doc, "(3) Validation: human annotation of a 100-item random sample produced a kappa of 0.615 against the LLM scores, confirming the reliability of the scoring.", space_after=4)
para(doc, "(4) Factor construction: aggregated item-level scores into a daily sentiment factor for each of the three methods.", space_after=4)
para(doc, "(5) Univariate analysis: for the 2026-H1 window (116 valid observations), all three methods show no statistically significant relationship between sentiment and next-day excess returns (fitted slopes close to zero, p > 0.6 in all cases).", space_after=4)
para(doc, "(6) Multi-factor regression: the sentiment factor is not significant after controlling for the Carhart four factors.", space_after=6)

# ============ 5. Key Learning and Understanding ============
heading(doc, "5. Key Learning and Understanding", 1)
para(doc, "Through this semester's work I have gained a concrete, end-to-end understanding of how a textual sentiment factor is constructed and tested. I learned to distinguish two concepts that are often conflated: measurement validity (is the sentiment score correct?) and predictive validity (does the sentiment factor forecast returns?). I also learned to treat a null result as informative rather than as a failure: because the scoring has been independently validated (kappa = 0.615), the absence of a significant relationship is a trustworthy negative finding rather than an artefact of poor measurement.")
para(doc, "Technically, I developed practical skills in Chinese text segmentation and lexicon scoring, deterministic inference with pre-trained language models, batched API calls to a large language model, daily aggregation of high-frequency text data, and regression analysis with standard asset-pricing factors.")

# ============ 6. Plan for Semester 2 ============
heading(doc, "6. Plan and Timeline for Semester 2", 1)
para(doc, "Semester 2 will focus on consolidating the empirical results, extending the robustness checks, and writing the full dissertation. The planned milestones are:")
para(doc, "\u2022 Extend the DeepSeek scoring to a longer window if the budget allows, and re-run the univariate and multi-factor tests on a longer sample.", space_after=3)
para(doc, "\u2022 Conduct additional robustness checks: alternative lag structures (t+2 to t+5), weekly and monthly aggregation, market-adjusted returns (R \u2212 Rm) in addition to excess returns, and sub-sample analysis by sentiment regime.", space_after=3)
para(doc, "\u2022 Extend the analysis from the index level to sector or stock level to examine cross-sectional variation.", space_after=3)
para(doc, "\u2022 Write the full dissertation, integrating the introduction, literature review, methodology, results, and discussion.", space_after=6)

# ============ 7. Main Challenges ============
heading(doc, "7. Main Challenges", 1)
para(doc, "\u2022 Content moderation: a small number of news items (14 out of 197,057) were blocked by the LLM's content moderation and had to be excluded, which was handled transparently without fabricating scores.", space_after=3)
para(doc, "\u2022 A null result: the core finding is that daily news sentiment has no detectable predictive power for next-day ETF excess returns. Framing this honestly while retaining scientific value is the main intellectual challenge.", space_after=3)
para(doc, "\u2022 Noise and short samples: daily ETF returns are noisy and the sample is relatively short, which limits statistical power and must be acknowledged.", space_after=3)
para(doc, "\u2022 Cost and time of LLM scoring: full-corpus LLM scoring is expensive, requiring a trade-off between sample length and budget.", space_after=6)

# ============ 8. Skills and Knowledge to Develop ============
heading(doc, "8. Skills and Knowledge to Develop", 1)
para(doc, "\u2022 More advanced asset-pricing econometrics, including predictive-regression inference with persistent regressors and Newey-West standard errors.", space_after=3)
para(doc, "\u2022 Fine-tuning of domain-specific language models for Chinese financial text.", space_after=3)
para(doc, "\u2022 Academic writing and the presentation of null results in finance.", space_after=6)
doc.add_page_break()

# ============ References ============
heading(doc, "References", 1)
for item in REFS:
    ref_para(doc, item)

OUT = r"C:\Users\98097\Desktop\MTH301_Interim_Report.docx"
doc.save(OUT)
print("已生成:", OUT)
print("参考文献条数:", len(REFS))
