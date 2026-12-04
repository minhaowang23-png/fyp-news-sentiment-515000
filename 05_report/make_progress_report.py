# -*- coding: utf-8 -*-
"""生成 FYP 研究进展与技术说明文档（给导师看 + 帮自己厘清细节）。

版本 v2：截至 2026-11-10 已完成内容。只收录"已做"的工作，
未做/计划中（全量 LLM 打分、TOST、功效分析、论文写作等）一律不写入。
"""
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

OUT = r'C:\Users\98097\Desktop\FYP_研究进展与技术说明.docx'

doc = Document()

# ---------- 默认字体 ----------
normal = doc.styles['Normal']
normal.font.name = 'Microsoft YaHei'
normal.font.size = Pt(10.5)
normal._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

C_DARK = RGBColor(0x1F, 0x1F, 0x1F)
C_ACCENT = RGBColor(0xC0, 0x39, 0x2B)
C_GRAY = RGBColor(0x6B, 0x72, 0x80)
C_BLUE = RGBColor(0x1D, 0x4E, 0x89)


def _set_run(run, size=None, bold=None, color=None, italic=None):
    run.font.name = 'Microsoft YaHei'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    if italic is not None:
        run.font.italic = italic


def title(text, sub=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    _set_run(r, size=17, bold=True, color=C_DARK)
    if sub:
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = p2.add_run(sub)
        _set_run(r2, size=10.5, color=C_GRAY)
    doc.add_paragraph()


def heading(text, level=1):
    p = doc.add_paragraph()
    r = p.add_run(text)
    size = {1: 13, 2: 11.5, 3: 10.5}[level]
    _set_run(r, size=size, bold=True, color=C_BLUE)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 6)
    p.paragraph_format.space_after = Pt(4)


def para(text, size=10.5, bold=False, color=None, italic=False):
    p = doc.add_paragraph()
    r = p.add_run(text)
    _set_run(r, size=size, bold=bold, color=color, italic=italic)
    return p


def bullet(text, size=10.5):
    p = doc.add_paragraph(style='List Bullet')
    r = p.add_run(text)
    _set_run(r, size=size)
    return p


def table(headers, rows, font_size=9.5, col_widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Light Grid Accent 1'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ''
        r = hdr[i].paragraphs[0].add_run(h)
        _set_run(r, size=font_size, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ''
            r = cells[i].paragraphs[0].add_run(str(v))
            _set_run(r, size=font_size)
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in t.rows:
                row.cells[i].width = Inches(w)
    doc.add_paragraph()
    return t


# ================= 封面标题 =================
title('新闻情绪因子与 515000 科技 ETF 超额收益',
      'FYP 研究进展与技术说明 ｜ 王旻浩 ｜ 2026-11-10')

# ================= 0. 研究概要 =================
heading('0. 研究概要', 1)
para('研究问题：中文科技新闻情绪是否对 515000 华宝中证科技龙头 ETF（跟踪中证科技龙头指数 931087）'
     '的日度超额收益具有预测能力？')
para('方法与数据：利用 2021–2026 年 104 万条科技新闻，分别用词典法（CFSD 词典）、FinBERT 模型法、'
     'DeepSeek 大语言模型法构建情绪得分，在 Carhart 四因子（MKT/SMB/HML/UMD）框架下做时间序列回归，'
     '并辅以 977 只 TMT 科技股（大/中/小盘）的跨标的对照。')
para('核心结论：情绪因子在四因子之上无显著增量预测力（4 条主回归 p 值均 > 0.2，ΔR² 全部 < 0.04%），'
     '且这一结论在更换度量方法、样本区间、以及跨大/中/小盘科技组合后保持稳健（共 16 条回归，无一显著）。',
     bold=True)
para('一句话定位：这是一个"负结果"（情绪无增量预测力），但有完整的证据链支撑，且与文献中'
     '"情绪预测力主要存在于横截面、时间序列层面薄弱"的共识一致。', color=C_ACCENT)

# ================= 1. 研究问题 =================
heading('1. 研究问题', 1)
para('具体要回答的假设：')
bullet('H1：科技新闻情绪水平值（昨日）能正向预测 515000 的当日超额收益。')
bullet('检验方式：在 Carhart 四因子模型之上加入滞后一期的情绪因子，检验其系数是否显著、以及 ΔR² 是否显著提升。')

# ================= 2. 研究流程全景与工作量 =================
heading('2. 研究流程全景与工作量盘点', 1)
para('整个研究经历了 7 个阶段，形成从数据采集到实证结论的完整闭环：', bold=True)
table(['阶段', '具体做了什么', '产出'],
      [['① 数据采集', '对接 Tushare 7x24 快讯接口，逐月下载 70 个月财经新闻', '原始 693.6 万条'],
       ['② 数据清洗', '去噪（空/超短<5字/纯符号）+ 精确去重（MD5 归一化）', '628.1 万条'],
       ['③ 科技新闻筛选', '自建 L1/L2/L3 三层关键词表（213 词）+ 英文缩写词边界匹配', '104.0 万条'],
       ['④ 情绪打分', '词典法（CFSD 8,815 词）+ FinBERT（GPU 批量推理）+ DeepSeek（抽样验证）', '104 万条 × 2 套 + 100 条抽样'],
       ['⑤ 因子构建', '逐条分数 → 按日聚合 → 滞后一期（含分歧度等衍生字段）', '2,113 天日度因子'],
       ['⑥ 回归分析', 'Carhart 四因子 + 情绪，ΔR² 增量检验 + Newey-West', '4 主回归 + 12 对照'],
       ['⑦ 稳健性与报告', '换方法/样本/标的三重稳健性，8 张图表 + Word 报告', '负结果证据链']])

para('工作量硬指标：', bold=True)
table(['指标', '数值'],
      [['处理新闻总量', '693.6 万条（原始）→ 104.0 万条（进入情绪打分）'],
       ['情绪打分总量', '104 万条 × 2 方法 = 208 万次（词典法 + FinBERT）'],
       ['DeepSeek 抽样打分', '100 条（固定种子 seed=42 随机抽样，三方法对比）'],
       ['词典法打分耗时', '7 分钟（jieba + CFSD 词典）'],
       ['FinBERT 打分耗时', '2 小时 22 分（GPU RTX 4060 推理）'],
       ['回归条数', '16 条（4 主回归 + 12 跨标的对照）'],
       ['对照标的', '515000 + 977 只 TMT 科技股（按市值分大/中/小盘三组合）'],
       ['代码量', '31 个脚本（其中 23 个已整理进 GitHub 私有仓库）'],
       ['文献', '30 篇核实 + 2 篇核心文献 PDF 原文']])

# ================= 3. 数据 =================
heading('3. 数据', 1)
heading('3.1 数据漏斗', 2)
table(['阶段', '条数', '说明'],
      [['① 原始新闻', '6,936,742', 'Tushare 7x24 全球财经快讯，70 个月'],
       ['② 去噪后', '6,935,571', '删 1,171 条（空文本 / 超短 <5 字 / 纯符号）'],
       ['③ 去重后', '6,280,814', '删 654,757 条（标题+正文精确重复）'],
       ['④ 科技筛选后', '1,040,123', '命中科技关键词（L1 概念词 136 + L2 公司名 77），命中率 16.56%']])
para('说明：最终进入情绪打分的科技新闻共 1,040,123 条，覆盖 2021-01-01 ~ 2026-10-17，'
     '分 70 个自然月存储（jsonl）。', color=C_GRAY, size=9.5)

heading('3.2 数据来源', 2)
bullet('新闻：Tushare 7x24 全球财经快讯（免费接口，原始下载脚本在 01_data_collection）。')
bullet('ETF 行情与三因子：CSMAR 数据库（FUND_MKT_Quotation、STK_MKT_THRFACDAY）。')
bullet('动量因子 UMD：CSMAR Carhart 四因子表（月频，按月填充到日频）。')
bullet('无风险利率：CSMAR TRD_Nrrate（日度化）。')
bullet('科技股票组合对照：东方财富行情接口（977 只 TMT 硬科技股，按市值分大/中/小盘）。')

# ================= 4. 方法详解 =================
heading('4. 方法详解', 1)

heading('4.1 情绪打分（三种方法）', 2)
para('（1）词典法（稳健性检验用）', bold=True)
bullet('词典：姜富伟等(2021) CFSD 中文金融情感词典，积极词 3,194 + 消极词 5,621。')
bullet('步骤：jieba 分词 → 逐词查词典计数 → 得分 = (积极词数 − 消极词数) / (积极词数 + 消极词数)，范围 [−1, +1]。')
bullet('局限：不懂否定/语境，存在系统性正偏（纯正面 +1 的新闻占 46.8%）。')

para('（2）FinBERT 模型法（主方法）', bold=True)
bullet('模型：bardsai/finance-sentiment-zh-base（底层 bert-base-chinese，约 1 亿参数），'
       '中文金融情感三分类（positive / neutral / negative）。')
bullet('得分：情绪分数 = P(positive) − P(negative)，范围 [−1, +1]，连续值。')
bullet('输入方式：无提示词——直接把"标题 + 正文"拼接后分词喂给模型，模型输出三类概率。'
       '性质：属于"预训练语言模型（PLM）"，不是"大语言模型（LLM）"——参数量约 1 亿，编码器架构，分类任务。')

para('（3）DeepSeek 大语言模型法（抽样验证已做）', bold=True)
bullet('模型：deepseek-chat（OpenAI 兼容接口，https://api.deepseek.com）。')
bullet('参数：temperature=0（保证可复现）、max_tokens=128（限制只输出一个 JSON）。')
bullet('输出：与词典法/FinBERT 对齐——label（positive/neutral/negative 三分类）+ score（[−1,1] 连续分）+ reason（一句话理由）。')
bullet('规模：从 1,040,123 条里用固定种子（seed=42）随机抽样 100 条，三方法打分做交叉验证。')

para('DeepSeek 提示词（要点，全文在 sentiment_deepseek_score.py）：', bold=True)
bullet('角色设定："你是一名中文金融新闻情绪分析专家……"')
bullet('情绪主体：优先判断被报道的具体公司/标的，行业整体则判行业层面情绪。')
bullet('中性标准：只有纯事实陈述、不含任何方向倾向时才判 neutral；只要有倾向就给出非零 score。')
bullet('分数锚点：+0.8~+1.0 重大利好 / +0.4~+0.7 明显利好 / +0.1~+0.3 轻微利好 / 0 中性 / 负面对称。')
bullet('输出约束：只输出一个 JSON 对象 {"label":...,"score":...,"reason":...}，不要其他文字。')
para('前视偏差应对：用 temperature=0 且提示词要求"只依据给出的这条新闻文本判断"，'
     '并保留词典法、FinBERT 两套无前视偏差的方法做交叉验证。', color=C_GRAY, size=9.5)

heading('4.2 情绪因子构建：分数如何变成因子（核心细节）', 2)
para('这是整个研究的"关键转换"，分四步：', bold=True)
bullet('第 1 步（逐条打分）：104 万条新闻，每条得到一个情绪分数 s_i（词典法或 FinBERT，范围 [−1, +1]）。')
bullet('第 2 步（按日聚合）：对同一天 t 的所有新闻分数取等权平均，得到当日情绪均值：')
para('Sentiment_t = (1 / N_t) · Σ_{i∈第t天} s_i', bold=True, color=C_ACCENT)
para('其中 N_t 是第 t 天的新闻条数。这一步把"逐条分数"压缩成"每日一个数"。', color=C_GRAY, size=9.5)
bullet('第 3 步（得到日度情绪因子序列）：共 2,113 个自然日，每条记录含字段：')
table(['字段', '含义'],
      [['date', '日期'],
       ['sentiment_mean', '当日情绪均值（即情绪因子，回归用的核心变量）'],
       ['news_count', '当日新闻条数'],
       ['sentiment_std', '当日分数标准差（= 情绪分歧度，可作后续因子）'],
       ['pos_ratio / neg_ratio', '正面/负面新闻占比（模型法）']])
bullet('第 4 步（滞后一期进回归）：用"昨天的情绪" Sentiment_{t−1} 作为解释变量，预测"今天的超额收益"。')
para('结果：模型法情绪均值 = 0.204（std 0.120，负值 118 天占 5.6%）；词典法情绪均值 = 0.448（std 0.117，'
     '负值仅 5 天占 0.2%，可见词典法正偏）。日均新闻 492 条。', color=C_GRAY, size=9.5)

heading('4.3 超额收益与四因子', 2)
bullet('超额收益 = 日度收益率 ReturnDaily − 无风险利率 Nrrdaydt/100（CSMAR 日度化）。')
bullet('四因子（MKT/SMB/HML/UMD）来自 CSMAR 全市场（MarkettypeID = P9714，含沪深A股+创业板+科创板）。')
bullet('动量 UMD 是月频，按月填充到日频（Fama-French 标准做法）。')

heading('4.4 Carhart 回归设定', 2)
para('回归方程（时间序列）：')
para('excess_t = α + β_MKT·MKT_t + β_SMB·SMB_t + β_HML·HML_t + β_UMD·UMD_t + β_sent·Sentiment_{t−1} + ε_t',
     bold=True, color=C_ACCENT)
bullet('标准误：Newey-West HAC（修正残差自相关）。')
bullet('样本：3 年主样本（2023-10 ~ 2026-10，705 观测）+ 5 年扩展样本（2021-01 ~ 2026-10，1,372 观测）。')
bullet('核心检验：β_sent 是否显著（t 检验）+ ΔR² 是否显著提升（增量 F 检验，两者数学等价 F = t²）。')

# ================= 5. 实证结果 =================
heading('5. 实证结果', 1)
heading('5.1 主结果（4 条回归）', 2)
table(['方法', '样本', '观测数', '情绪β', 't 值', 'p 值', '四因子R²', '五因子R²', 'ΔR²', '增量F', '增量p'],
      [['FinBERT', '5年', '1,372', '0.0026', '1.189', '0.234', '0.7772', '0.7774', '0.000234', '1.414', '0.2345'],
       ['FinBERT', '3年', '705', '−0.0041', '−1.133', '0.257', '0.8282', '0.8286', '0.000353', '1.285', '0.2574'],
       ['词典法', '5年', '1,372', '0.0024', '1.060', '0.289', '0.7772', '0.7773', '0.000147', '1.124', '0.2892'],
       ['词典法', '3年', '705', '−0.0039', '−1.032', '0.302', '0.8282', '0.8284', '0.000231', '1.066', '0.3023']])
para('关键事实：情绪因子 p 值全部 > 0.2（不显著）；ΔR² 全部 < 0.04%（增量解释力几乎为零）；'
     '增量 F 检验 p 值与系数 t 检验 p 值完全一致（数学上 F = t²，双重印证）。', bold=True)

heading('5.2 阳性对照：四因子本身高度显著', 2)
para('同一回归里，四因子的 t 值（以 FinBERT 5 年为例）：')
table(['因子', 'MKT', 'SMB', 'HML', 'UMD(动量)'],
      [['t 值', '18.96***', '−3.68***', '−13.95***', '2.82**']])
para('这意味着：回归框架和样本完全有能力检测出显著效应——四因子显著、情绪因子不显著，'
     '不是"方法失效"，而是"情绪因子确实无效应"。这是证明不显著的最强内部证据。', color=C_ACCENT, bold=True)

heading('5.3 稳健性：跨标的对照（16 条回归全不显著）', 2)
para('把同一科技情绪因子用于不同标的，检验结论是否稳健：')
table(['情绪源', '样本', '515000', '大盘科技组合', '中盘科技组合', '小盘科技组合'],
      [['FinBERT', '5年', 't=1.19 (0.234)', 't=0.50 (0.618)', 't=0.73 (0.464)', 't=0.66 (0.510)'],
       ['FinBERT', '3年', 't=−1.13 (0.257)', 't=0.04 (0.969)', 't=0.73 (0.465)', 't=0.36 (0.720)'],
       ['词典法', '5年', 't=1.06 (0.289)', 't=0.33 (0.745)', 't=0.49 (0.623)', 't=0.48 (0.634)'],
       ['词典法', '3年', 't=−1.03 (0.302)', 't=0.05 (0.964)', 't=1.32 (0.188)', 't=0.94 (0.346)']])
para('16 条回归中，情绪因子 p 值全部 > 0.18，无一显著（最接近的词典法3年中盘 p=0.188 仍不显著）。'
     '结论：情绪无预测力，且这一负结果不依赖特定标的，跨大/中/小盘科技板块稳健。', bold=True)

heading('5.4 三方法打分交叉验证（100 条抽样）', 2)
para('为验证不同情绪度量方法的质量与一致性，从 1,040,123 条里随机抽样 100 条，'
     '用词典法、FinBERT、DeepSeek 三套方法同时打分并对照（结果表在桌面"随机抽样100条_三方法打分对比.xlsx"）。')
para('（1）三方法方向一致性（正/中/负符号是否一致）：', bold=True)
table(['对比', '方向一致率'],
      [['词典法 vs FinBERT', '50%'],
       ['词典法 vs DeepSeek', '62%'],
       ['FinBERT vs DeepSeek', '49%']])
para('三套方法两两分歧都不小，说明"情绪打分"本身主观性强，值得三方法交叉验证。', color=C_GRAY, size=9.5)

para('（2）关键发现：FinBERT 存在"过度判中性"', bold=True)
table(['方法', '正面占比', '中性占比', '负面占比', '备注'],
      [['词典法', '74%', '17%', '9%', '只看情感词，方向与 DeepSeek 最接近'],
       ['FinBERT', '36%', '46%', '18%', '中性过半，且 38% 的新闻 p_neu>0.99（过度自信）'],
       ['DeepSeek', '70%', '18%', '12%', '语义推理，能识别隐含情绪']])
para('FinBERT 把 46% 的新闻判为中性（词典法 17%、DeepSeek 18%），且对近四成新闻给出"几乎 100% 确信中性"的'
     '高置信度，导致其得分大量挤在 0 附近、区分度极低。典型例：'
     '"恒生科技指数收涨 6.07%"→ FinBERT 判 neutral（p_neu=0.999），DeepSeek 判 positive(+0.6)。', color=C_ACCENT)

para('（3）对研究的意义：', bold=True)
bullet('正面论据：LLM 的语义理解明显优于 FinBERT——能识别"涨 6.07% 是利好""暗讽是利空"等需要推理的隐含情绪，'
       '产出更有区分度的因子。这是论文里"LLM 打分优于 FinBERT/词典法"的直接实证。')
bullet('方法提示：区分度强 ≠ 预测力强。最终仍需回到四因子回归检验情绪因子是否显著，'
       '三方法对比只是度量质量的校验，不改变"情绪无预测力"这一主结论。')

# ================= 6. 如何证明"不显著" =================
heading('6. 如何证明"不显著"（证据链设计）', 1)
para('老师的质疑是对的：在统计上，"不显著"比"显著"更难证明——因为不显著可能是"真没效应"，'
     '也可能是"效应存在但你没检测出来"（功效不足）。要说服读者，必须排除后一种可能。'
     '下面 6 条证据构成完整证据链：', color=C_ACCENT)

para('证据 1｜阳性对照（最强）', bold=True)
para('四因子在同一个回归中高度显著（t 值 2.8~19），情绪因子不显著。证明回归框架和样本'
     '"有能力检测出显著效应"，情绪不显著不是方法问题，而是效应真的接近零。')

para('证据 2｜效应量极小（经济意义为零）', bold=True)
para('情绪系数 |β| < 0.005。以 FinBERT 5 年为例 β=0.0026，情绪因子一个标准差（0.12）的变化，'
     '仅带来 0.12 × 0.0026 ≈ 0.03%/天 的超额收益变化——即使它显著，经济上也几乎无意义。')

para('证据 3｜置信区间很窄（"精确的零"，而非"宽泛的零"）', bold=True)
para('FinBERT 5 年 β=0.0026、标准误 0.0022，95% 置信区间 ≈ [−0.0017, +0.0068]，区间很窄且对称地包含 0。'
     '含义：即便真实效应存在，其上限也很小（<0.7%/单位情绪），可判定为"精确地接近零"。')

para('证据 4｜ΔR² 增量检验 + F=t² 等价', bold=True)
para('情绪因子额外解释的收益方差 ΔR² 全部 < 0.04%，增量 F 检验 p 值与系数 t 检验 p 值完全一致'
     '（数学上 F=t²），两个独立的统计量指向同一结论："无增量"。')

para('证据 5｜多重设定稳健性（16 条回归）', bold=True)
para('换度量方法（FinBERT/词典法）× 换样本（3/5 年）× 换标的（515000/大/中/小盘科技组合），'
     '16 条回归情绪因子全部不显著。排除"单一设定的偶然"，说明结论是稳健的、系统性的。')

para('证据 6｜与文献共识一致', bold=True)
para('时间序列层面情绪预测力薄弱是文献共识：Baker-Wurgler(2007) 承认"情绪对整体市场的预测力'
     '明显弱于横截面"；Goyal-Welch(2008) 发现几乎所有收益预测变量样本内/外都失败；'
     'Antweiler-Frank(2004) 发现情绪对收益不显著、但对波动率/交易量显著。本文负结果是对这一共识的'
     '干净复现，而非异常。')

# ================= 7. 技术难点与解决 =================
heading('7. 技术难点与解决（体现动手深度）', 1)
para('以下是研究过程中实际遇到并解决的关键技术问题，反映数据工程的真实工作量：')
table(['难点', '问题', '解决'],
      [['市场类型编码', '误用 P9705（创业板）导致回归伪显著', '诊断确认 P9714=全市场（沪深A股+创业板+科创板），重跑'],
       ['动量因子频率', 'UMD 仅月频，三因子为日频，频率不匹配', '月频按月填充到日频（Fama-French 标准做法）'],
       ['收益量纲', '东财涨跌幅为百分数、CSMAR 为小数，差 100 倍', '统一为小数口径，修正 β 解读'],
       ['词典法正偏', '纯正面 +1 占 46.8%，不懂否定与语境', '定位为稳健性方法，主方法改用 FinBERT'],
       ['FinBERT 过度中性', '46% 新闻判中性，得分挤在 0 附近无区分度', '引入 LLM(DeepSeek) 打分做第三方法交叉验证'],
       ['DeepSeek 分数漂移', '初版 prompt 无锚点，分数尺度漂移不可比', '加分数锚点 + 中性标准 + few-shot，重打'],
       ['CSMAR 数据编码', 'zip 内 GBK 乱码 + 三行表头（英文/中文/单位）', '抽取 ASCII 文件名 + 跳过前三行读取'],
       ['GPU 环境搭建', 'torch CPU/GPU 版本混装、C 盘容量不足', '迁移 D 盘 venv，锁定 cu124 版本'],
       ['网络连通', 'GitHub 443 端口被墙、hf-mirror 需直连', 'SSH + deploy key 推送，代理切换'],
       ['大规模打分', '104 万条需 2h+，中断重跑有风险', '断点续传 + GPU 批量推理（128/批）']])

# ================= 8. 与文献对位 =================
heading('8. 与文献对位', 1)
table(['文献', '结论', '对本文的意义'],
      [['Baker & Wurgler (2007)', '情绪对整体市场的预测力弱于横截面', '解释为何时间序列设定下不显著'],
       ['Goyal & Welch (2008)', '收益预测变量样本内外几乎都失败', '负结果的"圣经级"背书'],
       ['Antweiler & Frank (2004)', '情绪对收益不显著，对波动/交易量显著', '提示转向波动率/交易量的方向'],
       ['Tetlock (2007)', '媒体悲观情绪短期影响收益，一周内反转', '日度效应转瞬即逝'],
       ['姜富伟等 (2021)', '媒体文本情绪预测股票回报（横截面/个股）', '本文方法来源（CFSD词典），横截面对照'],
       ['姜富伟等 (2024)', 'LLM 情绪测量优于词典法', '本文 DeepSeek 三方法对比的直接对位']])

# ================= 9. 已完成工作清单 =================
heading('9. 已完成工作清单（截至 2026-11-10）', 1)
para('以下为截至目前已实际完成的工作，供导师快速了解研究进度：', bold=True)
table(['类别', '已完成内容'],
      [['数据', '采集 693.6 万条财经快讯 → 清洗去重 → 科技关键词筛选 104.0 万条'],
       ['情绪度量', '词典法（104万条）、FinBERT（104万条）、DeepSeek（100条抽样）三套打分方法'],
       ['因子构建', '逐条打分 → 按日聚合 → 滞后一期，生成 2,113 天日度情绪因子'],
       ['回归分析', 'Carhart 四因子 + 情绪因子，4 条主回归 + 12 条跨标的对照，共 16 条'],
       ['稳健性', '换方法（词典/FinBERT）× 换样本（3/5年）× 换标的（515000/大中小盘科技组合）'],
       ['方法验证', '100 条三方法打分交叉验证，发现 FinBERT 过度中性、LLM 语义理解更优'],
       ['证据链', '"不显著"的 6 条证据链（阳性对照/效应量/置信区间/ΔR²/稳健性/文献）'],
       ['文献', '30 篇文献核实 + 2 篇核心文献 PDF 原文'],
       ['工程', '31 个脚本，23 个已整理进 GitHub 私有仓库；断点续传/GPU 推理/网络穿透等']])

doc.save(OUT)
print('已生成:', OUT)
print('段落数:', len(doc.paragraphs))
