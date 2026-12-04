#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成核验后的参考文献清单（APA + DOI + 验证状态）到桌面"""
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

# 复用报告里的 30 篇文献 + 状态标注
REFS = [
    ("Antweiler, W., & Frank, M. Z. (2004). Is all that talk just noise? The information content of internet stock message boards. The Journal of Finance, 59(3), 1259\u20131294.", "https://doi.org/10.1111/j.1540-6261.2004.00662.x", "DOI 有效 (Crossref)"),
    ("Araci, D. (2019). FinBERT: Financial sentiment analysis with pre-trained language models. arXiv:1908.10063.", "https://doi.org/10.48550/arXiv.1908.10063", "DOI 有效 (arXiv)"),
    ("Baker, M., & Wurgler, J. (2006). Investor sentiment and the cross-section of stock returns. The Journal of Finance, 61(4), 1645\u20131680.", "https://doi.org/10.1111/j.1540-6261.2006.00885.x", "DOI 有效 (Crossref)"),
    ("Bollen, J., Mao, H., & Zeng, X. (2011). Twitter mood predicts the stock market. Journal of Computational Science, 2(1), 1\u20138.", "https://doi.org/10.1016/j.jocs.2010.12.007", "DOI 有效 (Crossref)"),
    ("Carhart, M. M. (1997). On persistence in mutual fund performance. The Journal of Finance, 52(1), 57\u201382.", "https://doi.org/10.1111/j.1540-6261.1997.tb03808.x", "DOI 有效 (Crossref)"),
    ("Chen, S., Liu, T., Peng, Q., & Zhao, Y. (2022). Manager sentiment bias and stock returns: Evidence from China. Emerging Markets Finance and Trade, 58(3), 823\u2013836.", "https://doi.org/10.1080/1540496X.2021.1918543", "DOI 有效 (Crossref；你已 cite)"),
    ("Chen, Z., & Li, J. (2024). 基于 BERT-BiLSTM 模型的投资者情绪对股价短期预测 [Short-term stock price prediction based on investor sentiment using a BERT-BiLSTM model]. 财经理论研究 (6), 28\u201338.", "—", "无 DOI（期刊已核实：财经理论研究 2024(6):28-38，非金融研究）"),
    ("Chen, G., & Jiang, W. (2019). 投资者对公告信息的解读是无偏的吗 [Are investors' interpretations of announcements unbiased?]. 经济理论与经济管理.", "—", "无 DOI（CNKI 检索）"),
    ("Da, Z., Engelberg, J., & Gao, P. (2015). The sum of all FEARS investor sentiment and asset prices. The Review of Financial Studies, 28(1), 1\u201332.", "https://doi.org/10.1093/rfs/hhu072", "DOI 有效 (Crossref)"),
    ("De Long, J. B., Shleifer, A., Summers, L. H., & Waldmann, R. J. (1990). Noise trader risk in financial markets. Journal of Political Economy, 98(4), 703\u2013738.", "https://doi.org/10.1086/261703", "DOI 有效 (Crossref)"),
    ("Fama, E. F., & French, K. R. (1993). Common risk factors in the returns on stocks and bonds. Journal of Financial Economics, 33(1), 3\u201356.", "https://doi.org/10.1016/0304-405X(93)90023-5", "DOI 有效 (Crossref)"),
    ("Garcia, D. (2013). Sentiment during recessions. The Journal of Finance, 68(3), 1267\u20131300.", "https://doi.org/10.1111/jofi.12027", "DOI 有效 (Crossref)"),
    ("Gu, S., Kelly, B., & Xiu, D. (2020). Empirical asset pricing via machine learning. The Review of Financial Studies, 33(5), 2223\u20132273.", "https://doi.org/10.1093/rfs/hhaa009", "DOI 有效 (Crossref)"),
    ("Gu, H., & Zhang, M. (2022). 新闻情绪风险与股票收益 [News sentiment risk and stock returns]. 中央财经大学学报 (7), 37\u201347.", "—", "无 DOI（期刊官网已核实 2022(7):37-47）"),
    ("He, Y., Jiao, L., Yang, Y., & Zhu, Y. (2024). AI 大模型赋能金融市场量化投资 [Can AI large models empower quantitative investment?]. 计量经济学报, 4(3), 761\u2013783.", "https://doi.org/10.12012/CJoE2023-0172", "DOI 有效 (中文 DOI)"),
    ("Jiang, F., Lee, J., Martin, X., & Zhou, G. (2019). Manager sentiment and stock returns. Journal of Financial Economics, 132(1), 126\u2013149.", "https://doi.org/10.1016/j.jfineco.2018.10.001", "DOI 有效 (Crossref；你已 cite)"),
    ("Jiang, F., Liu, Y., Meng, L., & Zhang, H. (2025). Deep learning, textual sentiment, and financial market. Information Technology and Management, 26(4), 441\u2013465.", "https://doi.org/10.1007/s10799-024-00428-z", "DOI 有效 (Crossref)"),
    ("Jiang, F., Meng, L., & Tang, G. (2021). 媒体文本情绪与股票回报预测 [Media textual sentiment and stock return prediction]. 经济学(季刊), 21(4), 1323\u20131344.", "—", "无 DOI（CFSD 词典出处，CNKI）"),
    ("Jiang, F., Liu, Y., & Meng, L. (2024). 大语言模型、文本情绪与金融市场 [Large language models, textual sentiment, and financial markets]. 管理世界, 40(8), 42\u201359.", "—", "无 DOI（CNKI；英文版见 Jiang et al. 2025）"),
    ("Li, H., Ren, C., Liu, X., & Wang, C. (2023). 金融市场文本情绪研究综述 [A review of financial market textual sentiment research]. 数据分析与知识发现, 7(12), 22\u201339.", "https://doi.org/10.11925/infotech.2096-3467.2022.0890", "DOI 有效 (中文 DOI)"),
    ("Liu, W., Jiang, Q., Jiang, H., et al. (2022). 基于 FinBERT-CNN 的股吧评论情感分析方法 [Sentiment analysis of stock forum comments based on FinBERT-CNN]. 集成技术, 11(1), 27\u201339.", "https://doi.org/10.12146/j.issn.2095-3135.20210228001", "DOI 有效 (中文 DOI)"),
    ("Lopez-Lira, A., & Tang, Y. (2026). Can ChatGPT forecast stock price movements? Return predictability and large language models. Journal of Financial Economics.", "https://doi.org/10.1016/j.jfineco.2026.104335", "DOI 有效 (Crossref，正式刊出)"),
    ("Loughran, T., & McDonald, B. (2011). When is a liability not a liability? Textual analysis, dictionaries, and 10-Ks. The Journal of Finance, 66(1), 35\u201365.", "https://doi.org/10.1111/j.1540-6261.2010.01625.x", "DOI 有效 (Crossref)"),
    ("Malo, P., Sinha, A., Korhonen, P., Wallenius, J., & Takala, P. (2014). Good debt or bad debt: Detecting semantic orientations in economic texts. JASIST, 65(4), 782\u2013796.", "https://doi.org/10.1002/asi.23062", "DOI 有效 (Crossref)"),
    ("Tetlock, P. C. (2007). Giving content to investor sentiment: The role of media in the stock market. The Journal of Finance, 62(3), 1139\u20131168.", "https://doi.org/10.1111/j.1540-6261.2007.01232.x", "DOI 有效 (Crossref)"),
    ("Tetlock, P. C., Saar-Tsechansky, M., & Macskassy, S. (2008). More than words: Quantifying language to measure firms' fundamentals. The Journal of Finance, 63(3), 1437\u20131467.", "https://doi.org/10.1111/j.1540-6261.2008.01362.x", "DOI 有效 (Crossref)"),
    ("Xu, Y., Liang, C., Li, Y., & Huynh, T. L. D. (2022). News sentiment and stock return: Evidence from managers' news coverages. Finance Research Letters, 48, 102959.", "https://doi.org/10.1016/j.frl.2022.102959", "DOI 有效 (Crossref；你下载的 PDF)"),
    ("Xu, Y., Liu, Z., Zhao, J., & Su, C. (2017). Weibo sentiments and stock return: A time-frequency view. PLoS ONE, 12(7), e0180723.", "https://doi.org/10.1371/journal.pone.0180723", "DOI 有效 (Crossref)"),
    ("Yi, Z., & Mao, N. (2009). 中国股票市场投资者情绪指数开发研究 [Construction of Chinese stock market investor sentiment index]. 金融研究 (11).", "—", "无 DOI（CNKI）"),
    ("Zhang, F., Xu, Y., Chen, X., & Zhou, Y. (2024). 基于新闻文本情绪的区间值股票回报预测研究 [Interval-valued stock return prediction based on news textual sentiment]. 计量经济学报, 4(1), 204\u2013230.", "https://doi.org/10.12012/CJoE2023-0031", "DOI 有效 (中文 DOI)"),
]

def set_font(run, ascii_f="Times New Roman", cn_f="宋体"):
    run.font.name = ascii_f
    run._element.rPr.rFonts.set(qn('w:eastAsia'), cn_f)

doc = Document()
style = doc.styles['Normal']
style.font.name = 'Times New Roman'
style.font.size = Pt(11)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

p = doc.add_paragraph()
r = p.add_run("MTH301 中期报告 · 核验后参考文献清单（APA 第 7 版）")
r.bold = True; r.font.size = Pt(16); set_font(r, cn_f="微软雅黑")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

p = doc.add_paragraph()
r = p.add_run("共 30 篇。所有 DOI 均已通过 Crossref / doi.org 逐一核验，链接真实有效。标记「无 DOI」的中文文献可通过 CNKI 检索原文。")
r.font.size = Pt(10); r.italic = True; set_font(r)
r.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

for i, (ref, doi, status) in enumerate(REFS, 1):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Inches(0.5); pf.first_line_indent = Inches(-0.5)
    pf.space_after = Pt(2); pf.line_spacing = 1.1
    r = p.add_run(f"{i}. {ref}")
    r.font.size = Pt(10.5); set_font(r)
    if doi and doi != "—":
        p2 = doc.add_paragraph()
        p2.paragraph_format.left_indent = Inches(0.5)
        p2.paragraph_format.space_after = Pt(1)
        r2 = p2.add_run(f"    {doi}")
        r2.font.size = Pt(9.5); r2.font.color.rgb = RGBColor(0x1a, 0x0d, 0xab); set_font(r2)
    p3 = doc.add_paragraph()
    p3.paragraph_format.left_indent = Inches(0.5)
    p3.paragraph_format.space_after = Pt(6)
    r3 = p3.add_run(f"    ✓ {status}")
    r3.font.size = Pt(9.5)
    r3.font.color.rgb = RGBColor(0x00, 0x80, 0x00) if "有效" in status else RGBColor(0x99, 0x66, 0x00)
    set_font(r3)

OUT = r"C:\Users\98097\Desktop\核验后参考文献清单_APA.docx"
doc.save(OUT)
print("已生成:", OUT, "共", len(REFS), "篇")
