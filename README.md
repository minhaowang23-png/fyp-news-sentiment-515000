# FYP：新闻情绪因子对 515000 科技 ETF 超额收益的预测

## 项目简介

本文研究**中文科技新闻情绪因子**对华宝中证科技龙头 ETF（**515000**，跟踪中证科技龙头指数 931087）**日度超额收益**的预测能力。

- **被解释变量**：515000 日度超额收益 = 日收益率 − 日度无风险利率
- **情绪度量方法（三代对比，同一语料并行打分）**：
  - 词典法：CFSD 中文金融情感词典（姜富伟等，2020）
  - FinBERT：`bardsai/finance-sentiment-zh-base`
  - 大语言模型：DeepSeek（`deepseek-chat`，temperature=0）
- **检验框架**：one-way 单因素分析（散点 + 箱型 + 滞后一期）+ Carhart 四因子（MKT/SMB/HML/UMD）时间序列回归
- **标准误**：Newey-West HAC（修正残差自相关）
- **前视偏差控制**：情绪因子在 t 日收盘后计算，仅匹配 t+1 收益（因子滞后一期）

## 目录结构

```
fyp-news-sentiment-515000/
├── README.md
├── requirements.txt
├── .gitignore
├── 01_data_collection/        # 数据采集（新闻下载 + 数据源测试）
│   ├── download_news.py           # 新闻下载（主脚本）
│   ├── 0-下载新闻数据代码.py        # 新闻下载（桌面版）
│   ├── 0-下载新闻数据代码-测试版.py
│   └── test_*.py                  # 各数据源（东方财富/金融界/Tushare中转）连通性测试
├── 02_data_processing/        # 数据清洗与筛选
│   ├── clean_dedup_news.py        # 清洗 + 去重
│   ├── filter_tech_news.py        # 筛选科技相关新闻
│   └── tech_keywords.py           # 科技关键词表
├── 03_sentiment/              # 情绪打分（三代方法）
│   ├── sentiment_model_score.py   # FinBERT 模型打分
│   ├── sentiment_dict_score.py    # CFSD 词典法打分
│   ├── sentiment_deepseek_score.py  # DeepSeek 打分 v1
│   ├── deepseek_score_v2.py       # DeepSeek 打分 v2（边打边写 + 断点续传，主用）
│   ├── aggregate_deepseek_factor.py # DeepSeek 逐条打分 -> 日度因子聚合
│   ├── retry_errors.py            # 失败条目重试
│   ├── make_manual_score_sheet.py # 人工校验抽样表
│   ├── monitor_progress.py        # 打分进度监控
│   └── smoke_test_model.py        # 模型下载 + 冒烟测试
├── 04_factor_regression/      # 因子构建、回归与 one-way 分析
│   ├── build_sentiment_factor.py  # 日度情绪因子构建
│   ├── regression.py              # Carhart 四因子 + 情绪因子回归
│   ├── one_way_analysis.py        # one-way 单因素分析（散点/箱型，英文输出）
│   ├── tech_portfolio_reg.py      # 科技组合回归
│   ├── build_tech_portfolio.py    # 科技组合构建
│   ├── smallcap_control.py        # 小盘对照
│   ├── fetch_stock_universe.py    # 股票池获取
│   └── feasibility_probe.py       # 截面分析可行性探测
├── 05_report/                 # 报告生成（Word/HTML/文献）
│   ├── make_report.py             # HTML 交互报告（ECharts）
│   ├── make_word_report.py        # Word 报告 + 图表 PNG
│   ├── make_progress_report.py    # 进度报告
│   ├── gen_interim_report.py      # 中期报告（早期版）
│   ├── gen_interim_report_final.py# 中期报告（英文最终版，含 OMML 公式）
│   ├── gen_interim_report_cn.py   # 中期报告（中文版）
│   ├── export_oneway_word.py      # one-way 结果 Word 导出
│   ├── gen_lit_comparison.py      # 16 篇文献对比分析文档
│   ├── gen_ref_list.py            # 参考文献列表生成
│   ├── make_refs_doc.py           # 参考文献文档
│   ├── generate_code_explain_docs.py # 代码讲解文档
│   ├── rebuild_report.py          # 报告重建
│   └── summarize_to_desktop.py    # 结果汇总到桌面
└── 06_latex_report/           # LaTeX 中期报告（XeLaTeX 编译）
    ├── main.tex                   # 报告源文件（全英文）
    ├── compile.bat                # XeLaTeX 编译脚本
    ├── add_content_analysis.py    # 描述统计 + 四因子结果补算
    └── fig/                       # 报告插图（英文标题，由 one_way_analysis.py 生成）
```

## 研究流程（Pipeline）

```
① 数据采集 → ② 清洗筛选 → ③ 情绪打分（三代方法）→ ④ 因子构建 → ⑤ 回归 + one-way → ⑥ 报告（Word/LaTeX）
```

1. **数据采集**：通过 Tushare 第三方中转接口下载 7×24 财经快讯（2021-01 ~ 2026-10，约 104 万条）。
2. **清洗筛选**：去重、清洗、按科技关键词表筛选出科技板块相关新闻。
3. **情绪打分**：对每条新闻分别用词典法（`(pos−neg)/(pos+neg)`）、FinBERT（`P(positive)−P(negative)`）、DeepSeek（提示词 + temperature=0）打分。
4. **因子构建**：按日聚合各方法情绪得分，得到日度情绪因子（滞后一期使用）。
5. **回归 + one-way**：Carhart 四因子 + 情绪因子时间序列回归（Newey-West HAC）；one-way 单因素散点/箱型分析。
6. **报告**：生成 Word/HTML 总结报告与 LaTeX 中期报告。

## 数据源

| 数据 | 来源 | 说明 |
|------|------|------|
| 财经新闻 | Tushare 第三方中转 `t.xiaodefa.top` | 7×24 快讯，需自行申请访问凭证 |
| 行情/因子/无风险利率 | CSMAR（国泰安） | 三因子（日频）、动量（月频）、日度无风险利率 |
| 情感词典 | CFSD 姜富伟等（2020） | 中文金融情感词典 |
| 情感模型 | `bardsai/finance-sentiment-zh-base` | HuggingFace 中文金融情感 BERT |
| LLM 打分 | DeepSeek API | `deepseek-chat`，OpenAI 兼容接口 |

## 环境与依赖

```bash
pip install -r requirements.txt
```

- Python 3.13
- PyTorch 需安装 **GPU 版**（CUDA），例如 `torch==2.6.0+cu124`
- 模型下载国内可用镜像：`HF_ENDPOINT=https://hf-mirror.com`

## 运行方法

```bash
# ① 数据采集
python 01_data_collection/download_news.py

# ② 清洗筛选
python 02_data_processing/clean_dedup_news.py
python 02_data_processing/filter_tech_news.py

# ③ 情绪打分（词典法 / 模型法 / DeepSeek）
python 03_sentiment/sentiment_dict_score.py
python 03_sentiment/sentiment_model_score.py
python 03_sentiment/deepseek_score_v2.py --api-key sk-xxxx --start 2026-01 --end 2026-06
python 03_sentiment/aggregate_deepseek_factor.py

# ④ 因子构建
python 04_factor_regression/build_sentiment_factor.py --source 模型

# ⑤ 回归（3 年 / 5 年样本）
python 04_factor_regression/regression.py --sentiment 模型 --start 2023-10-01 --end 2026-10-31
python 04_factor_regression/regression.py --sentiment 模型 --start 2021-01-01 --end 2026-10-31

# ⑥ one-way 分析（散点 + 箱型，英文图）
python 04_factor_regression/one_way_analysis.py --source dictionary --start 2026-01-01 --end 2026-06-30
python 04_factor_regression/one_way_analysis.py --source finbert   --start 2026-01-01 --end 2026-06-30
python 04_factor_regression/one_way_analysis.py --source deepseek  --start 2026-01-01 --end 2026-06-30

# ⑦ LaTeX 中期报告编译
cd 06_latex_report && compile.bat   # 或 xelatex main.tex（跑两遍）
```

> 注意：各脚本中的输入/输出路径（如 `D:\...`）和样本区间按本机环境调整。数据文件与模型权重体积较大，未纳入本仓库。

## Token / API Key 配置

部分脚本需要数据源访问凭证，代码中已用占位符替换：

- `YOUR_TUSHARE_RELAY_TOKEN`：Tushare 中转服务访问凭证
- `YOUR_JRWEI_TOKEN` / `YOUR_JRWEI_TOKEN_CODE`：金融界数据源凭证
- DeepSeek API Key：`--api-key` 参数或环境变量 `DEEPSEEK_API_KEY`

运行前请将对应占位符替换为你自己申请的凭证。

## 主要结论

在控制 Carhart 四因子后，中文科技新闻情绪因子对 515000 的日度超额收益**无统计上显著的预测力**，且**三种方法（词典法 / FinBERT / DeepSeek）结论一致**。

**one-way 单因素（2026-H1，n=116）**：

| 方法 | 斜率 | p 值 | R² |
|------|------|------|-----|
| 词典法 | −0.0099 | 0.683 | 0.0015 |
| FinBERT | −0.0100 | 0.630 | 0.0020 |
| DeepSeek | +0.0047 | 0.884 | 0.0002 |

**Carhart 四因子 + 情绪因子（2026-H1，n=116）**：

| 方法 | 情绪系数 | p 值 | ΔR² |
|------|----------|------|------|
| 词典法 | −0.0136 | 0.254 | 0.0027 |
| FinBERT | −0.0075 | 0.529 | 0.0011 |
| DeepSeek | −0.0043 | 0.820 | 0.0002 |

**全样本对照（回归.py，3 年 / 5 年）**：

| 方法 | 样本 | 情绪系数 | t 值 | p 值 | ΔR² |
|------|------|----------|------|------|------|
| FinBERT | 3 年 | −0.0041 | −1.13 | 0.257 | 0.0004 |
| FinBERT | 5 年 | +0.0026 | +1.19 | 0.234 | 0.0002 |
| 词典法 | 3 年 | −0.0039 | −1.03 | 0.302 | 0.0002 |
| 词典法 | 5 年 | +0.0024 | +1.06 | 0.289 | 0.0001 |

**方法一致性**：三方法日度因子两两相关高达 0.87–0.95（FinBERT–DeepSeek 最高 0.945），说明三种方法测的是同一个情绪信号。因此"三种方法都不显著"不是打分方法的问题，而是"日度新闻情绪本就不预测次日超额收益"。

四因子本身高度显著（框架健康），情绪因子未提供增量解释力（ΔR² < 0.04%）。人工校验（100 条）Cohen's kappa = 0.615，支持打分的可靠性，因而零结果是可信的负结论而非测量噪声。

## 文献对比

`05_report/gen_lit_comparison.py` 生成 16 篇高度相似文献的对比分析文档（方法 + 结论 vs 本研究），其中 7 篇零结果（含 Kim, Ryu & Yu 2022 的 Carhart 四因子同款、Bisharat & Hean 2026 的含 Claude 零结果等）直接佐证本研究的零结果。
