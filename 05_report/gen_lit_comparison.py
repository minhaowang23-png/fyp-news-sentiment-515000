# -*- coding: utf-8 -*-
"""生成 MTH301 文献对比分析 Word 文档（16 篇高度相似论文 vs 用户研究）"""
import docx
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import docx.opc.constants

doc = Document()

# 设置默认字体
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(10.5)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

# 页边距
for section in doc.sections:
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)


def add_hyperlink(paragraph, url, text, color="0563C1", underline=True):
    """在段落中插入可点击超链接"""
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)
    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    c = OxmlElement('w:color')
    c.set(qn('w:val'), color)
    rPr.append(c)
    if underline:
        u = OxmlElement('w:u')
        u.set(qn('w:val'), 'single')
        rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement('w:t')
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink


def set_cell_bg(cell, color):
    """设置单元格背景色"""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:fill'), color)
    tcPr.append(shd)


def heading(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x1F, 0x3B, 0x63)
    return h


def para(text, bold=False, size=None, color=None, space_after=6):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor(*color)
    p.paragraph_format.space_after = Pt(space_after)
    return p


def bullet(text, bold_prefix=None):
    p = doc.add_paragraph(style='List Bullet')
    if bold_prefix:
        r1 = p.add_run(bold_prefix)
        r1.bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(2)
    return p


def link_para(prefix, url, text=None):
    """一段：前缀文字 + 超链接"""
    p = doc.add_paragraph()
    if prefix:
        p.add_run(prefix)
    add_hyperlink(p, url, text if text else url)
    p.paragraph_format.space_after = Pt(2)
    return p


# ============ 标题 ============
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run('新闻情绪与股票/ETF 收益预测')
run.bold = True
run.font.size = Pt(20)
run.font.color.rgb = RGBColor(0x1F, 0x3B, 0x63)

sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = sub.add_run('—— 16 篇高度相似论文的方法与结论对比分析')
run.bold = True
run.font.size = Pt(14)
run.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

note = doc.add_paragraph()
note.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = note.add_run('（用于 MTH301 项目：科技新闻情绪对 515000 科技 ETF 超额收益的预测力）')
run.font.size = Pt(10)
run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

# ============ 你的研究概况 ============
heading('你的研究概况（对比的基准）', 1)
para('研究问题：中国科技新闻情绪能否预测 515000 科技 ETF 的次日超额收益（超额收益 = ETF 日收益率 − 无风险利率）。', space_after=3)
para('三种情绪打分方法并行：词典法（中文金融情感词典 CFSD）、FinBERT（金融预训练语言模型）、DeepSeek（大语言模型）。', space_after=3)
para('检验方式：one-way 单因素分析（散点图 + 箱型图）+ Carhart 四因子回归（额外加入情绪因子）。', space_after=3)
para('样本：2026 年上半年 116 个交易日；约 104 万条科技新闻清洗，DeepSeek 打分 19.7 万条；100 条人工校验 Cohen\u2019s kappa = 0.615。', space_after=3)
p = doc.add_paragraph()
r = p.add_run('核心结论（零结果）：')
r.bold = True
p.add_run('词典法斜率 −0.0099（p = 0.683）、FinBERT −0.0100（p = 0.630）、DeepSeek +0.0047（p = 0.884），三种方法均不显著——日度新闻情绪对科技 ETF 次日超额收益无显著预测力。')
p.paragraph_format.space_after = Pt(8)

doc.add_page_break()

# ============ 总览表 ============
heading('一、16 篇文献总览', 1)
para('下表按「情绪方法」分类，列出每篇论文的方法、资产/市场、结论和链接。颜色标记结论方向：', space_after=4)
p = doc.add_paragraph()
r = p.add_run('🟢 显著（有预测力）'); r.font.color.rgb = RGBColor(0x1E, 0x7A, 0x33)
p.add_run('　　')
r = p.add_run('🔴 零结果/不显著（与你的结论一致）'); r.font.color.rgb = RGBColor(0xB0, 0x00, 0x00)
p.paragraph_format.space_after = Pt(8)

overview = [
    # (编号, 作者年份, 情绪方法, 资产/市场, 结论方向, 一句话结论, 链接)
    ('1', 'Lopez-Lira & Tang (2023/2026)', 'LLM (ChatGPT/GPT-4)', '美股个股(新闻标题)', '🟢 显著',
     'ChatGPT 情绪分显著预测次日收益，尤其小盘股与负面新闻', 'https://arxiv.org/abs/2304.07619'),
    ('2', 'Luo (2026)', '开源LLM(Qwen2.5/LLaMA3/Mistral-7B)+FinBERT', '美股 S&P 100 个股', '🔴 零结果',
     '7 模型×4 持有期共 28 组测试无一显著（Newey-West + FDR 校正）', 'https://arxiv.org/abs/2608.04200'),
    ('3', 'Tetlock (2007)', '词典法(GI 负面词)', '美国市场指数(WSJ专栏)', '🟢 显著',
     '高媒体悲观情绪预测价格下跌后回归', 'https://doi.org/10.1111/j.1540-6261.2007.01232.x'),
    ('4', 'Antweiler & Frank (2004)', '词典法(看涨指数)', '美股道指个股(留言板)', '🟢 显著(收益)/弱',
     '留言板情绪对收益统计显著但经济小，对波动率显著', 'https://doi.org/10.1111/j.1540-6261.2004.00662.x'),
    ('5', '姜富伟、孟令超、唐国豪 (2021)', '词典法(CFSD，即你的词典)', '中国市场整体', '🟢 显著',
     '媒体文本情绪显著预测中国股票回报(样本内+样本外)', 'https://doi.org/10.13821/j.cnki.ceq.2021.04.10'),
    ('6', 'NIFTY 50 FinBERT 研究 (2025)', 'FinBERT', '印度 NIFTY 50 指数', '🔴 零结果',
     'FinBERT 情绪 Granger 因果不显著(F=0.98, p=0.43)，策略跑输基准', 'https://papers.ssrn.com/sol3/papers.cfm?abstract_id=6299459'),
    ('7', 'ASA 会议论文 (2026)', 'FinBERT', '美股科技大盘股(Meta/NVIDIA/Intel)', '🔴 零结果',
     '新闻情绪不显著(p>0.10)，ROC-AUC 仅 0.532', 'https://ww2.amstat.org/meetings/wsds/2026/OnlineProgram/abstract.cfm?sid=202419&tid=311373'),
    ('8', 'China LLM 研究 (2024)', '中国 LLM', '中国 A 股(中文新闻)', '🟢 显著',
     '中国 LLM 情绪多空组合年化收益 35–66%', 'https://www.cfrn.com.cn/uploads/master/paper/20241018/67127114cc0aa.pdf'),
    ('9', '清华学位论文 (2025)', '词典/FinBERT/ChatGLM 三方法对比', '中国 A 股个股(股吧+雪球)', '🟢 显著',
     '三方法对比 LLM 最优，情绪与个股收益截面显著正相关', 'https://newetds.lib.tsinghua.edu.cn/qh/paper/summary?dbCode=ETDQH&sysId=291878'),
    ('10', '上财项目 (2025)', 'LLM (DeepSeek-V3)', '中国 A 股(贵州茅台)', '🟢 显著(滞后)',
     'DeepSeek 情绪对股价有 9–10 天滞后效应', 'https://ds.sufe.edu.cn/ios/e1/2f/c10302a254255/page.htm'),
    ('11', 'Hua et al. (2025)', '机器学习情绪指数(官方媒体)', '中国能源 ETF', '🟢 显著',
     '官方媒体情绪提前 4 天预测能源 ETF 收益', 'https://www.sciencedirect.com/science/article/pii/S0360544225047681'),
    ('12', 'DeepAR+FinBERT 研究', 'FinBERT', '美国多只 ETF', '🟢 显著(精度)',
     'FinBERT 情绪显著改善 ETF 价格预测精度(MAPE 降 22–49.7%)', 'https://www.scilit.com/publications/6d5c10779f1aa59958fa8d3b9ef54b3b'),
    ('13', 'Bisharat & Hean (2026)', 'LLM(含Claude等专有模型)', '美股财报公告→次日收益', '🔴 零结果',
     '12 个情绪模型(含 LLM)无一与次日收益显著相关', 'https://arxiv.org/abs/2609.20198'),
    ('14', 'Chen, Tang, Zhou & Zhu (2025)', 'LLM(ChatGPT/DeepSeek)', '美股(WSJ)→市场与宏观', '🔴 DeepSeek弱',
     'ChatGPT 显著但 DeepSeek 及其他 LLM 预测力弱', 'https://arxiv.org/abs/2502.10008'),
    ('15', 'Didisheim et al. (2026)', '推理增强LLM(DeepSeek-R1/o3-mini)', '美股新闻情绪+财报方向', '🔴 无优势',
     '推理增强 LLM 相比普通模型无显著优势，规模而非推理驱动', 'https://www.sciencedirect.com/science/article/pii/S1544612326003132'),
    ('16', 'Kim, Ryu & Yu (2022)', '文本新闻情绪指数(NSI)', '韩国 KOSPI 个股', '🔴 新闻情绪零结果',
     'Carhart 四因子下新闻情绪不显著；PCA/隔夜收益情绪显著', 'https://doi.org/10.1080/10293523.2022.2076373'),
]

table = doc.add_table(rows=1, cols=6)
table.style = 'Light Grid Accent 1'
table.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr = table.rows[0].cells
headers = ['#', '论文(作者·年份)', '情绪方法', '资产/市场', '结论', '结论方向']
for i, h in enumerate(headers):
    hdr[i].text = h
    for p in hdr[i].paragraphs:
        for r in p.runs:
            r.bold = True
            r.font.size = Pt(9)
    set_cell_bg(hdr[i], '1F3B63')
    for p in hdr[i].paragraphs:
        for r in p.runs:
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

for row in overview:
    cells = table.add_row().cells
    # 列顺序：编号、作者年份、方法、资产、结论方向、一句话结论
    cells[0].text = row[0]
    cells[1].text = row[1]
    cells[2].text = row[2]
    cells[3].text = row[3]
    cells[4].text = row[4]
    cells[5].text = row[5]
    for c in cells:
        for p in c.paragraphs:
            for r in p.runs:
                r.font.size = Pt(8.5)
    # 结论方向颜色
    if '显著' in row[4] and '零结果' not in row[4]:
        for p in cells[4].paragraphs:
            for r in p.runs:
                r.font.color.rgb = RGBColor(0x1E, 0x7A, 0x33)
    else:
        for p in cells[4].paragraphs:
            for r in p.runs:
                r.font.color.rgb = RGBColor(0xB0, 0x00, 0x00)

# 设置列宽
widths = [Inches(0.3), Inches(1.3), Inches(1.15), Inches(1.35), Inches(0.75), Inches(1.85)]
for row in table.rows:
    for i, w in enumerate(widths):
        row.cells[i].width = w

para('', space_after=2)
p = doc.add_paragraph()
r = p.add_run('注：')
r.bold = True
p.add_run('上面每篇的详细链接见下文逐篇分析。红色「零结果/弱结果」的 6 篇（#2、#6、#7、#13、#14、#15）与你的结论方向一致，其中 #2、#13、#14、#15 明确用大语言模型（LLM）——这是支撑你「DeepSeek 零结果可信」的最直接证据。')
p.paragraph_format.space_after = Pt(8)

doc.add_page_break()

# ============ 逐篇详细对比 ============
heading('二、逐篇详细对比（方法 + 结论的相同点 / 不同点）', 1)

papers = [
    {
        'num': '论文 1',
        'title': 'Lopez-Lira & Tang — Can ChatGPT Forecast Stock Price Movements?',
        'meta': 'Alejandro Lopez-Lira, Yuehua Tang. Journal of Financial Economics (2026, vol. 184)；arXiv 首发 2023。',
        'url': 'https://arxiv.org/abs/2304.07619',
        'url_label': 'arXiv 免费全文：https://arxiv.org/abs/2304.07619',
        'rows': [
            ('情绪方法', 'LLM（ChatGPT / GPT-3.5 / GPT-4）给新闻标题打分', 'LLM（DeepSeek）给中文科技新闻打分'),
            ('资产 / 市场', '美股个股（新闻标题 → 次日个股收益，多空组合）', '中国 A 股 515000 科技 ETF（单一资产，时序）'),
            ('样本期', '2021.10–2022.12（约 1 年多）', '2026 上半年（116 个交易日）'),
            ('检验方式', '截面多空组合 + 回归，滞后一期防前视偏差', 'one-way 时序回归 + Carhart 四因子，滞后一期'),
            ('核心结论', '显著：GPT-4 情绪分预测次日收益，夏普 3.8，尤其小盘股与负面新闻', '零结果：三种方法均不显著（p 均 > 0.6）'),
        ],
        'same': '都用 LLM 给新闻文本打分；都严格滞后一期（用 t 日情绪预测 t+1 日收益）以消除前视偏差；都把「情绪因子是否预测收益」作为核心问题。',
        'diff': '① 资产维度：他做「个股截面 + 多空组合」，你做「单一 ETF 时序回归」——截面排序能捕捉个股间差异，而单一 ETF 只有一条时间序列，信息量少得多。② 市场：美国 vs 中国。③ 他的预测力高度集中在「小盘股」和「负面新闻」——你的科技 ETF 是流动性极好的大盘资产，且你聚合了全部新闻（不区分个股、不分正负），恰好落在「最不该有预测力」的区域。④ 样本：他 1 年多 vs 你半年 116 天，统计功效差很多。',
        'insight': '他的「显著」靠的是个股截面排序 + 小盘股 + 负面新闻，这三样你的设计里都没有。因此你的零结果与他的显著并不矛盾，反而说明「ETF 层面 + 日度 + 全情绪聚合」很可能确实没有可交易的预测力。',
    },
    {
        'num': '论文 2',
        'title': 'Luo — From Financial Sentiment Classification to Return Predictability: A QLoRA Benchmark of LLMs',
        'meta': 'Fusheng Luo. arXiv:2608.04200 (2026)。',
        'url': 'https://arxiv.org/abs/2608.04200',
        'url_label': 'arXiv 免费全文：https://arxiv.org/abs/2608.04200',
        'rows': [
            ('情绪方法', 'FinBERT / Financial-RoBERTa / Qwen2.5 / LLaMA3 / Mistral（含 QLoRA 微调）', '词典法 + FinBERT + DeepSeek'),
            ('资产 / 市场', '美股 S&P 100 个股（Benzinga 新闻标题）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '2019 年（10,637 条标题，13,115 标题-股票配对）', '2026 上半年（116 个交易日）'),
            ('检验方式', '次日/2/3/5 日收益的 Rank IC，Newey-West + FDR 多重检验校正', 'one-way 回归 + Carhart 四因子'),
            ('核心结论', '零结果：28 个「模型×持有期」测试无一显著；分类准确率 ≠ 收益预测力', '零结果：三种方法均不显著'),
        ],
        'same': '结论方向完全一致——都是「零结果」；都发现「情绪分类做得准」不代表「能预测收益」；都用日度新闻情绪预测短期收益。',
        'diff': '① 资产：他美股个股截面 vs 你中国单一 ETF 时序。② 他用了最严格的 Newey-West + FDR 校正，你的 one-way 用的是普通 OLS 的 p 值。③ 他明确区分「分类准确率」和「收益可预测性」两个目标，这是你可以直接引用来支撑方法论的一句关键论断。',
        'insight': '这篇是你「零结果可信」的最强学术背书之一：连最新一代 LLM 在美股大盘股上、用最严谨的统计校正，日度情绪依然没有可交易的预测力。说明「日度新闻情绪 → 次日收益」这个具体设定本身就可能没有显著效应，而不是你打分打错了。',
    },
    {
        'num': '论文 3',
        'title': 'Tetlock — Giving Content to Investor Sentiment: The Role of Media in the Stock Market',
        'meta': 'Paul C. Tetlock. Journal of Finance, 62(3), 1139–1168 (2007)。',
        'url': 'https://doi.org/10.1111/j.1540-6261.2007.01232.x',
        'url_label': 'DOI：https://doi.org/10.1111/j.1540-6261.2007.01232.x',
        'rows': [
            ('情绪方法', '词典法（General Inquirer 负面词比例）', '词典法（CFSD 中文金融情感词典）'),
            ('资产 / 市场', '美国市场指数（WSJ「Abreast of the Market」专栏）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '1984–1999（16 年，约 3,900 个交易日）', '2026 上半年（116 个交易日）'),
            ('检验方式', '媒体悲观情绪 → 市场收益与成交量的时间序列回归', 'one-way 时序回归 + Carhart 四因子'),
            ('核心结论', '显著：高媒体悲观情绪预测价格下跌压力，随后回归基本面；极端悲观/乐观预测高成交量', '零结果：三种方法均不显著'),
        ],
        'same': '都用词典法；都研究「媒体情绪 → 市场收益」的方向；都用日度频率。',
        'diff': '① 样本期悬殊：他 16 年 3,900 天 vs 你 116 天——他的统计功效远高于你。② 资产：他「市场整体指数」vs 你「单一行业 ETF」。③ 情绪方向：他聚焦「负面情绪」的主导效应，你是「正负双向」的连续分数。④ 他还发现情绪能预测「成交量/波动」，你没测这个。',
        'insight': '词典法的「显著」需要极长样本和「负面情绪主导」来显现。你的 116 天样本对词典法来说太短了；而且他提示「情绪对波动率/成交量的预测力」可能比对收益更强——这是你可以加的一个稳健性检验方向。',
    },
    {
        'num': '论文 4',
        'title': 'Antweiler & Frank — Is All That Talk Just Noise? The Information Content of Internet Stock Message Boards',
        'meta': 'Werner Antweiler, Murray Z. Frank. Journal of Finance, 59(3), 1259–1294 (2004)。',
        'url': 'https://doi.org/10.1111/j.1540-6261.2004.00662.x',
        'url_label': 'DOI：https://doi.org/10.1111/j.1540-6261.2004.00662.x',
        'rows': [
            ('情绪方法', '词典法（看涨指数 bullishness，计算语言学）', '词典法（CFSD）'),
            ('资产 / 市场', '美股道指 45 只个股（Yahoo/Raging Bull 留言板，150 万条消息）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '2000 年（约 1 年）', '2026 上半年（116 个交易日）'),
            ('检验方式', '情绪 → 收益、波动率、成交量的回归', 'one-way 回归 + Carhart 四因子（只看收益）'),
            ('核心结论', '对收益「统计显著但经济上很小」；对波动率显著；分歧度与成交量正相关', '零结果：收益方向三种方法均不显著'),
        ],
        'same': '都用词典法测情绪；都研究情绪对收益的影响；都遇到「收益效应偏弱」的情况。',
        'diff': '① 他同时检验了「波动率」和「成交量」，发现情绪对波动率的预测力明显强于对收益——你目前只测了收益。② 他明确区分「统计显著」和「经济显著」，承认收益效应「经济上很小」。③ 他的样本是「个股留言板」，你的是「新闻 + 单一 ETF」。',
        'insight': '这篇给你一个非常实用的启发：情绪对「波动率」的预测往往比对「收益」强。你可以在下学期补一个「情绪 → 次日已实现波动率」的检验，很可能会比收益方向更有发现。',
    },
    {
        'num': '论文 5',
        'title': '姜富伟、孟令超、唐国豪 — 媒体文本情绪与股票回报预测（你的 CFSD 词典原始文献）',
        'meta': '姜富伟、孟令超、唐国豪. 经济学（季刊）, 21(4), 1323–1344 (2021)。',
        'url': 'https://doi.org/10.13821/j.cnki.ceq.2021.04.10',
        'url_label': 'DOI（知网）：https://doi.org/10.13821/j.cnki.ceq.2021.04.10',
        'rows': [
            ('情绪方法', '词典法（中文金融情感词典 CFSD，即你用的词典）', '词典法（同一个 CFSD 词典）'),
            ('资产 / 市场', '中国股票市场整体（财经媒体文本）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '多年（长期，覆盖完整牛熊周期）', '2026 上半年（116 个交易日）'),
            ('检验方式', '样本内 + 样本外预测回归', 'one-way 回归 + Carhart 四因子'),
            ('核心结论', '显著：媒体文本情绪对股票回报有显著的样本内、样本外预测力', '零结果：词典法斜率 −0.0099（p=0.683）'),
        ],
        'same': '同一套词典（CFSD）、同一个市场（中国）、同样的词典法打分逻辑——这是所有文献里与你「方法重合度最高」的一篇。',
        'diff': '① 资产：他「市场整体指数」vs 你「单一科技行业 ETF」。② 样本：他多年长样本 vs 你半年 116 天。③ 新闻源：他「专业财经媒体文本」vs 你「7×24 快讯」（快讯噪音更大、信息密度更低）。④ 结果：他显著 vs 你零结果。',
        'insight': '这是你需要向老师重点解释的一篇。同一词典他显著你不显著，最可能的三个原因（按可能性排序）：① 样本太短（116 天 vs 多年）→ 统计功效不足；② 资产不同（市场整体 vs 单一行业 ETF，行业 ETF 的收益主要由行业基本面驱动，对市场情绪不敏感）；③ 新闻源不同（7×24 快讯比专业财经媒体的信号更嘈杂）。这三条都是「诚实的、可辩护的」解释，不是打分错误。',
    },
    {
        'num': '论文 6',
        'title': 'NIFTY 50 FinBERT 研究 — Transformer-Based Sentiment, Alpha Decay, and Market Efficiency',
        'meta': 'SSRN working paper (2025), DOI: 10.2139/ssrn.6299459。',
        'url': 'https://papers.ssrn.com/sol3/papers.cfm?abstract_id=6299459',
        'url_label': 'SSRN 全文：https://papers.ssrn.com/sol3/papers.cfm?abstract_id=6299459',
        'rows': [
            ('情绪方法', 'FinBERT（构建日度情绪指数 CSI）', 'FinBERT'),
            ('资产 / 市场', '印度 NIFTY 50 指数（73,118 条新闻标题）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '2024.01–2025.12（2 年）', '2026 上半年（116 个交易日）'),
            ('检验方式', 'VAR(p)-GARCH(1,1)，严格 t−1 前视偏差校正', 'one-way 回归 + Carhart 四因子'),
            ('核心结论', '零结果：滞后情绪 → 收益的 Granger 因果不显著（F=0.98, p=0.43），情绪策略扣除交易成本后跑输基准 12.38 个百分点', '零结果：FinBERT 斜率 −0.0100（p=0.630）'),
        ],
        'same': '都用 FinBERT；都是「指数/大盘层面」而非个股截面；都是日度；结论都是零结果——这是一篇与你高度一致的「国外同款」。',
        'diff': '① 市场：印度 vs 中国。② 他用的 VAR-GARCH 框架比你的 one-way 更复杂，还顺带验证了情绪对「波动率」的 GARCH 效应显著。③ 他明确考虑了交易成本，结论是「即便有微弱信号也赚不到钱」。',
        'insight': '这篇几乎是你 FinBERT 方法在「指数层面」的翻版，而且结论一致（零结果）。它说明「FinBERT 情绪在指数/大盘层面没有可交易的收益预测力」是一个跨国、跨市场都成立的现象，你的 FinBERT 零结果完全正常。',
    },
    {
        'num': '论文 7',
        'title': 'ASA 会议论文 — Evaluating News Sentiment for Short-Term Stock Prediction',
        'meta': 'American Statistical Association (ASA) 2026 会议论文。',
        'url': 'https://ww2.amstat.org/meetings/wsds/2026/OnlineProgram/abstract.cfm?sid=202419&tid=311373',
        'url_label': '会议摘要：https://ww2.amstat.org/meetings/wsds/2026/OnlineProgram/abstract.cfm?sid=202419&tid=311373',
        'rows': [
            ('情绪方法', 'FinBERT', 'FinBERT'),
            ('资产 / 市场', '美股科技大盘股（Meta、NVIDIA、Intel，61,000 条新闻）', '中国科技 ETF（科技板块）'),
            ('样本期', '2021–2025（5 年）', '2026 上半年（116 个交易日）'),
            ('检验方式', '逻辑回归（logistic regression），滞后对齐防前视偏差', 'one-way 回归 + Carhart 四因子'),
            ('核心结论', '零结果：新闻情绪不显著（p>0.10），ROC-AUC 仅 0.532，情绪与收益相关系数仅 0.02–0.03', '零结果：三种方法均不显著'),
        ],
        'same': '都用 FinBERT；都聚焦「科技板块」；都预测「次日收益」；结论都是零结果——这篇与你的 FinBERT 方法在「科技板块」这个维度上高度一致。',
        'diff': '① 资产：他美股科技个股（Meta/NVIDIA/Intel）vs 你中国科技 ETF。② 样本：他 5 年 vs 你半年。③ 他重点看「方向预测」（准确率/ROC-AUC），你看「收益回归」。④ 他明确报告「波动率显著（p<0.05）而情绪不显著」。',
        'insight': '这篇是你「科技板块 + 日度新闻情绪无预测力」的最直接佐证：即便用 5 年、6 万条新闻、FinBERT，科技股的次日方向依然预测不了（ROC-AUC 几乎等于抛硬币的 0.5）。你的科技 ETF 零结果与它完全吻合。',
    },
    {
        'num': '论文 8',
        'title': 'China LLM 研究 — Large Language Models and Return Prediction in China',
        'meta': 'CFRN working paper (2024)。',
        'url': 'https://www.cfrn.com.cn/uploads/master/paper/20241018/67127114cc0aa.pdf',
        'url_label': 'CFRN PDF：https://www.cfrn.com.cn/uploads/master/paper/20241018/67127114cc0aa.pdf',
        'rows': [
            ('情绪方法', '中国 LLM（多个国产大模型 + 集成）', 'LLM（DeepSeek）'),
            ('资产 / 市场', '中国 A 股（中文公共新闻 → 个股截面）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '多年', '2026 上半年（116 个交易日）'),
            ('检验方式', '截面多空组合（按情绪排序，持有 1 天），风险调整', 'one-way 时序回归 + Carhart 四因子'),
            ('核心结论', '显著：多空策略年化收益 35–66%，风险调整后仍 38–70%', '零结果：DeepSeek 斜率 +0.0047（p=0.884）'),
        ],
        'same': '都用 LLM 处理中文新闻；都在中国市场；都研究情绪对收益的预测。',
        'diff': '① 检验维度：他做「个股截面排序 + 多空组合」（横截面），你做「单一 ETF 时序回归」（时间序列）——这是最本质的区别。② 资产：他几百只个股 vs 你一只 ETF。③ 样本：他多年 vs 你半年。',
        'insight': '这篇揭示了一个关键点：LLM 情绪在「个股截面排序」上能赚钱，但在「单一资产时序」上未必。你的设计是「一只 ETF 的时序」，天然信息量少、无法做截面分散。如果你想在下学期做出显著结果，最可能的路是「从单一 ETF 时序扩展到科技股个股截面」。',
    },
    {
        'num': '论文 9',
        'title': '清华学位论文 — 基于网络评论的个人投资者情绪对中国股票市场的影响',
        'meta': '清华大学学位论文（东方财富股吧 + 雪球，超 3 亿条评论）。',
        'url': 'https://newetds.lib.tsinghua.edu.cn/qh/paper/summary?dbCode=ETDQH&sysId=291878',
        'url_label': '清华学位论文系统：https://newetds.lib.tsinghua.edu.cn/qh/paper/summary?dbCode=ETDQH&sysId=291878',
        'rows': [
            ('情绪方法', '词典法 + FinBERT + 大语言模型(ChatGLM) 三种方法对比（与你的框架几乎相同）', '词典法 + FinBERT + DeepSeek 三种方法对比'),
            ('资产 / 市场', '中国 A 股个股（股吧/雪球评论 → 个股截面收益）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '多年（覆盖 2020 年前后）', '2026 上半年（116 个交易日）'),
            ('检验方式', '截面多空组合 + Fama-French 五因子控制', 'one-way 时序回归 + Carhart 四因子'),
            ('核心结论', '显著：LLM 表现最好，情绪指标与个股收益截面显著正相关，五因子控制后仍正超额；但加总市场层面的时序预测力不稳定', '零结果：三种方法均不显著'),
        ],
        'same': '「三种情绪方法并行对比」的研究框架几乎与你一模一样——这是与你方法设计最相似的一篇。',
        'diff': '① 维度：他做「个股截面」（个股情绪 → 个股收益），你做「单一 ETF 时序」。② 数据源：他「股吧/雪球散户评论」，你「7×24 新闻」。③ 结论：他显著 vs 你零结果。④ 注意他的细节结论：「加总的个人投资者情绪对市场整体收益的预测能力不稳定」——这其实和你的零结果方向一致！',
        'insight': '这篇最值得你反复读。它证明：① 三方法对比框架本身是成立且被认可的；② 情绪在「个股截面」显著，但在「加总到市场层面」就不稳定——你研究的是「单一 ETF 加总到行业层面」，正好落在他说的「不稳定的那一侧」。你可以直接引用他这句话来论证你的零结果不是意外。',
    },
    {
        'num': '论文 10',
        'title': '上财项目 — 基于 LLM 的金融情绪分数构建与股价预测可行性分析',
        'meta': '上海财经大学数据科学与统计研究院项目 (2025)。',
        'url': 'https://ds.sufe.edu.cn/ios/e1/2f/c10302a254255/page.htm',
        'url_label': '上财官网：https://ds.sufe.edu.cn/ios/e1/2f/c10302a254255/page.htm',
        'rows': [
            ('情绪方法', 'LLM（DeepSeek-V3），提示词工程 + 双层聚合', 'LLM（DeepSeek）'),
            ('资产 / 市场', '中国 A 股（贵州茅台个股，微博/知乎/股吧等 5 平台）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '169 天（3.8 万条）', '2026 上半年（116 个交易日）'),
            ('检验方式', 'TPA-LSTM 股价预测模型', 'one-way 回归 + Carhart 四因子'),
            ('核心结论', '显著（滞后）：情绪指标对股价有约 9–10 天的滞后效应', '零结果：次日（滞后 1 期）不显著'),
        ],
        'same': '都用 DeepSeek 给中文文本打分；都在中国市场；都用日度情绪。',
        'diff': '① 滞后结构：他发现「9–10 天滞后」显著，你只测「次日（1 天滞后）」——这是最关键的区别。② 资产：他个股 vs 你 ETF。③ 模型：他深度学习预测 vs 你线性回归。',
        'insight': '这篇对你的价值非常大：它直接提示「DeepSeek 情绪的信号可能不是次日，而是 9–10 天这种更长滞后」。你的 one-way 只看 t+1，很可能错过了滞后期。下学期强烈建议你补一个「多滞后期扫描」（t+1 到 t+10），看情绪效应是否在更长滞后上出现。',
    },
    {
        'num': '论文 11',
        'title': 'Hua et al. — Official Media Sentiments toward Energy and Equity Returns: Evidence from China',
        'meta': 'Xia Hua, Dairui Dong, Zhiwei Xu, Wentao Huang. Energy, vol. 340, 139126 (2025)。',
        'url': 'https://www.sciencedirect.com/science/article/pii/S0360544225047681',
        'url_label': 'ScienceDirect：https://www.sciencedirect.com/science/article/pii/S0360544225047681',
        'rows': [
            ('情绪方法', '机器学习情绪指数（ANN/LOGI/LSTM/SVM，官方媒体 19,038 篇文章）', '词典法 + FinBERT + DeepSeek'),
            ('资产 / 市场', '中国能源 ETF + 中证能源指数（与你同为中国 + ETF）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '多年', '2026 上半年（116 个交易日）'),
            ('检验方式', '情绪指数 → ETF/指数日收益的预测回归', 'one-way 回归 + Carhart 四因子'),
            ('核心结论', '显著：官方媒体情绪提前 4 天正向预测能源 ETF 收益', '零结果：次日不显著'),
        ],
        'same': '资产维度最接近你：都是「中国 + 行业 ETF + 情绪预测 ETF 收益」。',
        'diff': '① 信号源：他「官方媒体」（政策信号，信息含量高）vs 你「7×24 快讯」（市场噪音，信息含量低）。② 板块：他能源 vs 你科技。③ 滞后：他「提前 4 天」vs 你「次日」。④ 结论：他显著 vs 你零结果。',
        'insight': '这篇说明「中国 ETF 层面的情绪预测」确实可能显著，但关键在于信号源的质量：官方媒体携带政策信号，能提前 4 天反映；你的 7×24 快讯噪音大、信息已被快速定价。这提示你：如果想在 ETF 层面做出显著结果，可以考虑换「官方媒体/专业财经媒体」这类更干净的信号源，或检验更长的滞后窗口。',
    },
    {
        'num': '论文 12',
        'title': 'DeepAR + FinBERT 研究 — Improving ETF Prediction Through Sentiment Analysis',
        'meta': '会议/期刊论文（University of Nottingham Malaysia 资助项目）。',
        'url': 'https://www.scilit.com/publications/6d5c10779f1aa59958fa8d3b9ef54b3b',
        'url_label': 'Scilit：https://www.scilit.com/publications/6d5c10779f1aa59958fa8d3b9ef54b3b',
        'rows': [
            ('情绪方法', 'FinBERT（新闻摘要情绪分）', 'FinBERT'),
            ('资产 / 市场', '美国多只 ETF（价格预测）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '—', '2026 上半年（116 个交易日）'),
            ('检验方式', 'DeepAR / LSTM 概率预测（预测价格，看 MAPE/RMSE）', 'one-way 回归 + Carhart 四因子（预测超额收益）'),
            ('核心结论', '显著（精度）：加入情绪显著改善 ETF 价格预测精度（MAPE 降 22–49.7%）', '零结果：收益方向不显著'),
        ],
        'same': '都用 FinBERT；都面向 ETF。',
        'diff': '① 目标：他「预测价格精度（MAPE/RMSE）」vs 你「预测超额收益（回归斜率）」——这是「预测精度」和「超额收益 alpha」两件不同的事。② 他用的深度学习预测模型，你用的线性回归。',
        'insight': '这篇提醒你一个重要的概念区分：「情绪能改善价格预测精度」≠「情绪能产生超额收益」。他改善的是「拟合精度」，不涉及「扣掉风险因子后还有没有 alpha」。你的研究问的是后者（Carhart 回归里的 alpha），所以两者结论不矛盾。',
    },
    {
        'num': '论文 13',
        'title': 'Bisharat & Hean — Evaluating Financial Sentiment in the Age of AI',
        'meta': 'Arslan Bisharat, Oudom Hean. arXiv:2609.20198 (2026)；SSRN abstract 7177498。',
        'url': 'https://arxiv.org/abs/2609.20198',
        'url_label': 'arXiv 免费全文：https://arxiv.org/abs/2609.20198',
        'rows': [
            ('情绪方法', '12 个模型：词典法 + 金融专用 transformer（FinBERT 等）+ 开源 LLM + 专有 LLM（Claude）', '词典法 + FinBERT + DeepSeek（三种方法）'),
            ('资产 / 市场', '美股财报公告（221 个 earnings announcements）→ 次日收益', '中国 A 股 515000 科技 ETF → 次日超额收益'),
            ('样本期', '—', '2026 上半年（116 个交易日）'),
            ('检验方式', 'Spearman 秩相关（情绪 vs 次日收益、vs 财报意外）', 'one-way 回归 + Carhart 四因子'),
            ('核心结论', '零结果：没有任何模型（含 Claude 等专有 LLM）与次日收益显著相关；但情绪与财报意外显著相关', '零结果：三种方法均不显著（p 均 > 0.6）'),
        ],
        'same': '都用 LLM 给文本打分；都直接检验「情绪 → 次日收益」；都得出「分类准确率高 ≠ 收益预测力强」的结论——与你「打分可靠但预测不显著」的逻辑完全一致。',
        'diff': '① 文本类型：他测财报公告（earnings announcements），你测 7×24 新闻快讯。② 市场：他美股、你中国。③ 他额外发现「情绪与财报意外（earnings surprises）显著相关」，说明情绪捕获的是「基本面信息」，而非「短期市场反应」——这是理解你零结果的关键。',
        'insight': '这是「LLM 情绪 → 次日收益零结果」最直接的正面佐证，而且用的是含 Claude 在内的前沿大模型。它证明：即便用最强 LLM，次日收益也不显著；情绪真正关联的是「基本面意外」而不是「短期价格反应」。你的日度新闻情绪本来就不该预测次日收益，这个结论现在有同行证据支撑。',
    },
    {
        'num': '论文 14',
        'title': 'Chen, Tang, Zhou & Zhu — ChatGPT and DeepSeek: Can They Predict the Stock Market and Macroeconomy?',
        'meta': 'Jian Chen, Guohao Tang, Guofu Zhou, Wu Zhu. arXiv:2502.10008 (2025)。',
        'url': 'https://arxiv.org/abs/2502.10008',
        'url_label': 'arXiv 免费全文：https://arxiv.org/abs/2502.10008',
        'rows': [
            ('情绪方法', 'LLM（ChatGPT + DeepSeek + 其他多个 LLM），读华尔街日报 WSJ', 'LLM（DeepSeek）'),
            ('资产 / 市场', '美股市场 + 宏观经济（WSJ 新闻 → 市场收益）', '中国 A 股 515000 科技 ETF'),
            ('样本期', '—', '2026 上半年（116 个交易日）'),
            ('检验方式', '新闻情绪 → 市场收益与宏观预测', 'one-way 回归 + Carhart 四因子'),
            ('核心结论', 'ChatGPT 有预测力；但 DeepSeek 表现不如 ChatGPT，其他 LLM 也不佳；负面新闻与收益相关但缺乏预测价值', '零结果：DeepSeek 斜率 +0.0047（p=0.884）不显著'),
        ],
        'same': '都用 DeepSeek 给新闻打分；都研究「LLM 情绪 → 市场收益」；都在检验 DeepSeek 的预测能力。',
        'diff': '① 他对比多个 LLM，发现 DeepSeek 弱于 ChatGPT（作者归因于 ChatGPT 英文训练更充分）——你只用 DeepSeek 一种 LLM。② 市场：他美股 WSJ vs 你中国 7×24 快讯。③ 他发现「负面新闻缺乏预测价值」，提示负面情绪信号尤其不可靠。',
        'insight': '这是对你最直接的一篇：它证明「DeepSeek 情绪预测力弱于 ChatGPT」是一个已被同行观察到的现象。你的 DeepSeek 零结果与这篇完全一致——不是你的用法或提示词问题，而是 DeepSeek 在市场预测上本就相对较弱。你可以在答辩时直接引用这篇来说明「我选 DeepSeek 是出于性价比，但它的预测力确实弱于 ChatGPT，这是文献已经证明的」。',
    },
    {
        'num': '论文 15',
        'title': 'Didisheim, Fraschini, Somoza & Tian — Is AI Reasoning Useful in Finance?',
        'meta': 'Antoine Didisheim, Martina Fraschini, Luciano Somoza, Hanqing Tian. Finance Research Letters, 97, 109783 (2026)。',
        'url': 'https://www.sciencedirect.com/science/article/pii/S1544612326003132',
        'url_label': 'ScienceDirect：https://www.sciencedirect.com/science/article/pii/S1544612326003132',
        'rows': [
            ('情绪方法', '推理增强 LLM（DeepSeek-R1-Distill-Qwen-32B、OpenAI o3-mini-high）vs 普通 LLM', 'LLM（DeepSeek）'),
            ('资产 / 市场', '美股新闻情绪分类 + 财报方向预测', '中国 A 股 515000 科技 ETF'),
            ('样本期', '—', '2026 上半年（116 个交易日）'),
            ('检验方式', '新闻配对比较 + 情绪分类 + EPS 方向预测', 'one-way 回归 + Carhart 四因子'),
            ('核心结论', '推理增强的通用 LLM 相比普通模型无显著优势；模型规模（而非推理能力）驱动准确率', '零结果：DeepSeek 不显著'),
        ],
        'same': '都用 DeepSeek 系列模型；都检验 LLM 在金融预测上的真实能力；结论都偏向「LLM 的金融预测能力被高估」。',
        'diff': '① 他测的是「推理增强 vs 普通模型」的对比，不是直接测「情绪→收益」；② 市场美股 vs 中国；③ 他聚焦「推理能力是否带来增益」，你聚焦「情绪是否预测收益」。',
        'insight': '这篇提供了底层解释：连更强的「推理模型」（DeepSeek-R1、o3-mini）在金融任务上都不比普通模型强，说明 LLM 的金融预测能力本身有限、不是「换个更强的模型就能解决」。这为你的零结果提供了「模型层面」的深层支撑。',
    },
    {
        'num': '论文 16',
        'title': 'Kim, Ryu & Yu — Is a sentiment-based trading strategy profitable?',
        'meta': 'Karam Kim, Doojin Ryu, Jinyoung Yu. Investment Analysts Journal, 51(2), 94–107 (2022). DOI: 10.1080/10293523.2022.2076373。',
        'url': 'https://doi.org/10.1080/10293523.2022.2076373',
        'url_label': 'Taylor & Francis：https://www.tandfonline.com/doi/abs/10.1080/10293523.2022.2076373',
        'summary': [
            '研究问题：三种情绪指数（含文本新闻情绪）能否预测韩国个股收益，情绪交易策略能否盈利？',
            '方法：三种情绪指数（PCA 交易情绪、隔夜收益情绪、文本新闻情绪 NSI）+ Carhart 四因子（MKT/SMB/HML/UMD）估计组合 alpha。',
            '数据：韩国 KOSPI 市场个股。',
            '结论：新闻情绪（NSI）不显著预测未来收益；PCA 交易情绪和隔夜收益情绪显著。',
        ],
        'rows': [
            ('情绪方法', '文本新闻情绪指数 NSI（韩国央行构建，词典/统计法）', '词典法 + FinBERT + DeepSeek'),
            ('资产 / 市场', '韩国 KOSPI 个股（截面多空组合）', '中国 A 股 515000 科技 ETF（单一资产时序）'),
            ('样本期', '—', '2026 上半年（116 个交易日）'),
            ('检验方式', '截面多空组合 + Carhart 四因子 alpha', 'one-way 时序回归 + Carhart 四因子'),
            ('核心结论', '新闻情绪不显著；PCA / 隔夜收益情绪显著', '零结果：三种方法均不显著'),
        ],
        'same': '都用 Carhart 四因子（MKT/SMB/HML/UMD）估计风险调整后的 alpha；都检验「文本新闻情绪能否预测收益」；都得到「新闻情绪不显著」的结论。',
        'diff': '① 检验维度：他做「个股截面多空组合 + 四因子 alpha」，你做「单一 ETF 时序回归 + 四因子」——这是最关键的区别。② 情绪方法：他用韩国央行 NSI 新闻情绪指数（词典/统计法），你用 FinBERT/DeepSeek（含 LLM）。③ 市场：韩国 vs 中国。④ 他同时发现 PCA 交易情绪、隔夜收益情绪显著，只有文本新闻情绪不显著，说明「交易行为类情绪」与「文本新闻情绪」的预测力截然不同。',
        'insight': '这是目前与你「Carhart 四因子 + 新闻情绪 → 零结果」三重同款度最高的文献。它直接证明「Carhart 四因子控制下，文本新闻情绪不产生超额收益 alpha」是一个已被发表、可复核的结论。你可以直接引用它来说明：你的零结果不是因为你用了 DeepSeek 或 FinBERT，而是「文本新闻情绪」这个信号类型本身在四因子风险调整后就没有 alpha。',
    },
]

for p in papers:
    heading(p['num'] + '：' + p['title'], 2)
    para(p['meta'], size=9.5, color=(0x66, 0x66, 0x66), space_after=4)
    link_para('📎 ', p['url'], p['url_label'])
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

    if p.get('summary'):
        para('📖 它讲了什么', bold=True, color=(0x1F, 0x3B, 0x63), space_after=2)
        for line in p['summary']:
            bullet(line)
        doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # 对比表
    t = doc.add_table(rows=1, cols=3)
    t.style = 'Light Grid Accent 1'
    hdr = t.rows[0].cells
    for i, h in enumerate(['对比维度', '该论文', '你的研究']):
        hdr[i].text = h
        for para_obj in hdr[i].paragraphs:
            for r in para_obj.runs:
                r.bold = True
                r.font.size = Pt(9)
        set_cell_bg(hdr[i], '2E5B8A')
        for para_obj in hdr[i].paragraphs:
            for r in para_obj.runs:
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for dim, other, mine in p['rows']:
        cells = t.add_row().cells
        cells[0].text = dim
        cells[1].text = other
        cells[2].text = mine
        for c in cells:
            for para_obj in c.paragraphs:
                for r in para_obj.runs:
                    r.font.size = Pt(8.5)
        for para_obj in cells[0].paragraphs:
            for r in para_obj.runs:
                r.bold = True
    for row in t.rows:
        row.cells[0].width = Inches(1.0)
        row.cells[1].width = Inches(2.4)
        row.cells[2].width = Inches(2.4)

    doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # 相同点 / 不同点 / 启示
    para('✅ 相同点：' + p['same'], space_after=3)
    para('⚠️ 不同点：' + p['diff'], space_after=3)
    para('💡 对你的启示：' + p['insight'], space_after=8)

    doc.add_paragraph()

doc.add_page_break()

# ============ 综合结论 ============
heading('三、综合对比结论', 1)

para('把 16 篇放在一起看，可以得出下面几条对你最有用的判断：', space_after=6)

heading('1. 你的「零结果」不是孤例，而且有用大模型同样不显著的直接佐证', 2)
para('现在有 7 篇高质量文献（#2、#6、#7、#13、#14、#15、#16）在「新闻情绪 → 收益」这一设定上得到零结果或弱结果。其中 4 篇明确用大语言模型（LLM）：#13 Bisharat & Hean 发现「包括 Claude 在内的所有模型都与次日收益不显著」；#14 Chen et al. 发现「DeepSeek 预测力弱于 ChatGPT，其他 LLM 也不佳」；#15 Didisheim et al. 发现「推理增强 LLM 无显著优势」；#2 Luo 用开源 LLM（Qwen/LLaMA/Mistral）28 组测试全不显著。尤其关键的是 #16 Kim, Ryu & Yu (2022)：它与你一样用 Carhart 四因子估计 alpha，同样发现「新闻情绪不显著预测收益」——这是与你方法同款度最高、且结论一致的一篇。这说明你的零结果不是「打分打错了」或「LLM 用错了」，而是「文本新闻情绪在风险调整后本就没有 alpha」这一已有同行证据支撑的结论。', space_after=6)

heading('2. 显著结果几乎都具备你「缺少」的某个条件', 2)
bullet('截面而非时序：', '显著文献（#1、#8、#9）大多做「个股截面排序 + 多空组合」，你做的是「单一 ETF 时序回归」——单一资产信息量少得多。')
bullet('更长样本：', '#3 Tetlock 用 16 年、#5 姜富伟用多年、#7 用 5 年，你只有半年 116 天，统计功效不足是最可能的解释。')
bullet('更干净的信号源：', '#11 用官方媒体（政策信号），#5 用专业财经媒体，你用的是 7×24 快讯（噪音大、信息已被快速定价）。')
bullet('特定滞后窗口：', '#10 发现 9–10 天滞后、#11 发现提前 4 天，你只测了次日（t+1），可能错过了真正的滞后期。')

heading('3. 你的研究有一个别人没有的优点', 2)
para('「三种方法并行对比」是 #9 清华论文也在用的框架，但它只做截面；你把它用在了 ETF 时序上，并额外做了人工校验（kappa=0.615）。这个设计能干净地排除「方法选错」的解释，让你的零结果比「只用一种方法」更可信、更有方法论价值。', space_after=6)

heading('4. 下学期最值得做的三件事（按性价比排序）', 2)
bullet('① 延长样本期：', '把半年扩展到 2–3 年，统计功效会大幅提升，这是最直接、最可能改变结论的一步。')
bullet('② 扫描更长的滞后窗口：', '#10（9–10 天）和 #11（4 天）都提示情绪效应不在次日，建议补 t+1 到 t+10 的滞后扫描。')
bullet('③ 补一个「情绪 → 波动率」的检验：', '#3、#4、#6 都发现情绪对波动率的预测力强于对收益，这可能成为你的一个正结果。')

para('', space_after=4)
p = doc.add_paragraph()
r = p.add_run('一句话总结：')
r.bold = True
p.add_run('你的零结果在「ETF 时序 + 日度 + 次日收益」这个具体设定下是有文献依据的可信结果；要做出显著结果，最可能的突破口是「延长样本、扫描更长滞后、或从单一 ETF 时序扩展到个股截面」。')

# ============ 附录：链接清单 ============
doc.add_page_break()
heading('附录：16 篇文献的完整链接清单', 1)
para('以下链接均可在浏览器打开（DOI 链接会跳转到出版社页面，arXiv/SSRN 为免费全文）。', space_after=6)

links = [
    ('Lopez-Lira & Tang (2023/2026)', 'https://arxiv.org/abs/2304.07619', 'arXiv 免费全文（JFE 正式版 DOI: 10.1016/j.jfineco.2026.104335）'),
    ('Luo (2026) QLoRA 基准', 'https://arxiv.org/abs/2608.04200', 'arXiv 免费全文'),
    ('Tetlock (2007)', 'https://doi.org/10.1111/j.1540-6261.2007.01232.x', 'Journal of Finance'),
    ('Antweiler & Frank (2004)', 'https://doi.org/10.1111/j.1540-6261.2004.00662.x', 'Journal of Finance'),
    ('姜富伟、孟令超、唐国豪 (2021)', 'https://doi.org/10.13821/j.cnki.ceq.2021.04.10', '经济学（季刊），知网 DOI'),
    ('NIFTY 50 FinBERT (2025)', 'https://papers.ssrn.com/sol3/papers.cfm?abstract_id=6299459', 'SSRN（DOI: 10.2139/ssrn.6299459）'),
    ('ASA 会议论文 (2026)', 'https://ww2.amstat.org/meetings/wsds/2026/OnlineProgram/abstract.cfm?sid=202419&tid=311373', '美国统计协会会议摘要'),
    ('China LLM 研究 (2024)', 'https://www.cfrn.com.cn/uploads/master/paper/20241018/67127114cc0aa.pdf', 'CFRN 工作论文 PDF'),
    ('清华学位论文', 'https://newetds.lib.tsinghua.edu.cn/qh/paper/summary?dbCode=ETDQH&sysId=291878', '清华学位论文系统（或需校园网授权）'),
    ('上财 DeepSeek 项目 (2025)', 'https://ds.sufe.edu.cn/ios/e1/2f/c10302a254255/page.htm', '上海财经大学官网'),
    ('Hua et al. (2025) 能源 ETF', 'https://www.sciencedirect.com/science/article/pii/S0360544225047681', 'ScienceDirect, Energy 340:139126'),
    ('DeepAR + FinBERT ETF', 'https://www.scilit.com/publications/6d5c10779f1aa59958fa8d3b9ef54b3b', 'Scilit 索引页'),
    ('Bisharat & Hean (2026) 评估AI时代的金融情绪', 'https://arxiv.org/abs/2609.20198', 'arXiv 免费全文（SSRN: 7177498）'),
    ('Chen, Tang, Zhou & Zhu (2025) ChatGPT与DeepSeek', 'https://arxiv.org/abs/2502.10008', 'arXiv 免费全文'),
    ('Didisheim et al. (2026) AI推理在金融中有用吗', 'https://www.sciencedirect.com/science/article/pii/S1544612326003132', 'Finance Research Letters 97:109783'),
    ('Kim, Ryu & Yu (2022) 情绪交易策略盈利吗', 'https://doi.org/10.1080/10293523.2022.2076373', 'Investment Analysts Journal 51(2):94-107'),
]

for title_txt, url, note_txt in links:
    p = doc.add_paragraph()
    r = p.add_run(title_txt)
    r.bold = True
    p.add_run('  —  ' + note_txt)
    p.paragraph_format.space_after = Pt(1)
    p2 = doc.add_paragraph()
    add_hyperlink(p2, url, url)
    p2.paragraph_format.space_after = Pt(6)
    # 缩进
    p2.paragraph_format.left_indent = Inches(0.25)

# 保存
out = 'C:/Users/98097/Desktop/MTH301_文献对比分析_v2.docx'
doc.save(out)
print('已生成：', out)
