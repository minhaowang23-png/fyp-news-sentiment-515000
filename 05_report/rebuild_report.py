# -*- coding: utf-8 -*-
"""重建研究进展 HTML：修正文字（删未完成/删写给导师的措辞）+ 重新生成 fig3/fig4 + 新增 fig9 + 插入图表。"""
import os, base64, json, random, glob
from collections import Counter

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager

for name in ['Microsoft YaHei', 'SimHei', 'SimSun']:
    try:
        font_manager.findfont(name, fallback_to_default=False)
        plt.rcParams['font.sans-serif'] = [name]
        break
    except Exception:
        continue
plt.rcParams['axes.unicode_minus'] = False
plt.rcParams['figure.dpi'] = 150
plt.rcParams['savefig.bbox'] = 'tight'

# ---- 路径 ----
HTML = r'C:/Users/98097/WorkBuddy/2026-10-05-16-36-21/output/25034084-942c-4850-ad93-596071f1e74c/stage2/formatted-研究进展与技术说明.html'
OUT = r'C:/Users/98097/WorkBuddy/2026-10-05-16-36-21/output/25034084-942c-4850-ad93-596071f1e74c/stage2/formatted-研究进展与技术说明_v2.html'
CHART = r'D:/mth301图表'
SAMPLE = r'D:/mth301情绪因子/抽样100条_已deepseek打分.jsonl'
MODEL_CSV = r'D:\mth301情绪因子\模型\日度情绪因子_模型.csv'
FUND = r'D:\大学（本科）\mth301\FUND_MKT_Quotation.xlsx'
MODEL_SCORE_DIR = r'D:\mth301情绪打分_模型'
DICT_SCORE_DIR = r'D:\mth301情绪打分_词典法'

C_MODEL = '#2f6fed'; C_DICT = '#f59e0b'; C_ACCENT = '#e2574c'; C_PRICE = '#1f2937'

# ============ 1. 重新生成 fig3（去"真实含负值"） ============
def sample_scores(dirpath, field, frac=0.15, seed=42):
    random.seed(seed)
    vals = []
    for f in sorted(glob.glob(os.path.join(dirpath, 'news_*.jsonl'))):
        with open(f, encoding='utf-8') as fin:
            for line in fin:
                if random.random() < frac:
                    o = json.loads(line)
                    v = o.get(field)
                    if v is not None:
                        vals.append(float(v))
    return np.array(vals)

print('抽样逐条得分（fig3）...')
sc_model = sample_scores(MODEL_SCORE_DIR, 'sentiment_score')
sc_dict = sample_scores(DICT_SCORE_DIR, 'dict_sentiment')
neg_m = float((sc_model < 0).mean() * 100)
neg_d = float((sc_dict < 0).mean() * 100)
fig, ax = plt.subplots(figsize=(10, 4.5))
bins = np.arange(-1.0, 1.05, 0.05)
ax.hist(sc_model, bins=bins, density=True, alpha=0.6, color=C_MODEL, label=f'FinBERT（负值 {neg_m:.1f}%）')
ax.hist(sc_dict, bins=bins, density=True, alpha=0.6, color=C_DICT, label=f'词典法（负值 {neg_d:.1f}%）')
ax.axvline(0, color='#6b7280', lw=1, ls='--')
ax.set_xlabel('逐条新闻情绪得分（−1 消极至 +1 积极）')
ax.set_ylabel('密度')
ax.set_title('逐条新闻情绪得分分布')
ax.legend(frameon=False); ax.grid(alpha=0.25)
fig.savefig(os.path.join(CHART, 'fig3_情绪分布.png')); plt.close(fig)
print('fig3 重新生成，负值占比：FinBERT %.1f%% / 词典法 %.1f%%' % (neg_m, neg_d))

# ============ 2. 重新生成 fig4（去"时间已对齐"） ============
def read_csmar(path):
    return pd.read_excel(path, header=0, skiprows=[1, 2])

print('fig4 数据...')
model = pd.read_csv(MODEL_CSV, encoding='utf-8-sig'); model['date'] = pd.to_datetime(model['date'])
fund = read_csmar(FUND)
fund = fund[fund['Symbol'] == 515000][['TradingDate', 'ClosePrice']].copy()
fund['TradingDate'] = pd.to_datetime(fund['TradingDate'])
price_align = fund[fund['TradingDate'] >= '2021-01-01']
model['ma7'] = model['sentiment_mean'].rolling(7).mean()
fig, ax1 = plt.subplots(figsize=(10, 5))
ax1.plot(price_align['TradingDate'], price_align['ClosePrice'], color=C_PRICE, lw=1.1, label='515000 收盘价（左轴）')
ax1.set_ylabel('收盘价'); ax1.grid(alpha=0.25)
ax2 = ax1.twinx()
ax2.fill_between(model['date'], model['ma7'], color=C_ACCENT, alpha=0.12)
ax2.plot(model['date'], model['ma7'], color=C_ACCENT, lw=1.1, label='模型情绪 7 日移动平均（右轴）')
ax2.set_ylim(-1, 1); ax2.set_ylabel('情绪得分')
lines = ax1.get_lines() + ax2.get_lines()
ax1.legend(lines, [l.get_label() for l in lines], loc='upper left', frameon=False)
ax1.set_title('515000 收盘价与模型情绪因子走势')
fig.savefig(os.path.join(CHART, 'fig4_价格vs情绪.png')); plt.close(fig)
print('fig4 重新生成')

# ============ 3. 新增 fig9（三方法占比） ============
def d_dir(score):
    score = score if score is not None else 0
    return 'positive' if score > 0.05 else ('negative' if score < -0.05 else 'neutral')

rows = [json.loads(l) for l in open(SAMPLE, encoding='utf-8') if l.strip()]
n = len(rows)
dd = Counter(d_dir(r.get('dict_sentiment')) for r in rows)
fd = Counter(r.get('sentiment_label') for r in rows)
ds = Counter(r.get('deepseek_label') for r in rows)
methods = ['词典法', 'FinBERT', 'DeepSeek']
pos = [dd['positive']/n*100, fd['positive']/n*100, ds['positive']/n*100]
neu = [dd['neutral']/n*100, fd['neutral']/n*100, ds['neutral']/n*100]
neg = [dd['negative']/n*100, fd['negative']/n*100, ds['negative']/n*100]
fig, ax = plt.subplots(figsize=(8, 4))
y = [0, 1, 2]
ax.barh(y, pos, color=C_MODEL, label='正面', height=0.5)
ax.barh(y, neu, left=pos, color='#9ca3af', label='中性', height=0.5)
ax.barh(y, neg, left=[p + nn for p, nn in zip(pos, neu)], color=C_ACCENT, label='负面', height=0.5)
for yi, (p, nn, g) in enumerate(zip(pos, neu, neg)):
    if p > 5: ax.text(p/2, yi, f'{p:.0f}%', ha='center', va='center', color='white', fontsize=10, fontweight='bold')
    if nn > 5: ax.text(p + nn/2, yi, f'{nn:.0f}%', ha='center', va='center', color='white', fontsize=10)
    if g > 5: ax.text(p + nn + g/2, yi, f'{g:.0f}%', ha='center', va='center', color='white', fontsize=10)
ax.set_yticks(y); ax.set_yticklabels(methods); ax.invert_yaxis()
ax.set_xlim(0, 100); ax.set_xlabel('占比 (%)')
ax.set_title('三种打分方法的分类占比对比（100 条抽样）')
ax.legend(loc='lower right', frameon=False, ncol=3); ax.grid(alpha=0.2, axis='x')
fig.savefig(os.path.join(CHART, 'fig9_三方法占比.png')); plt.close(fig)
print('fig9 生成：词典法 正%.0f/中%.0f/负%.0f；FinBERT 正%.0f/中%.0f/负%.0f；DeepSeek 正%.0f/中%.0f/负%.0f' % (
    pos[0], neu[0], neg[0], pos[1], neu[1], neg[1], pos[2], neu[2], neg[2]))

# ============ 4. 文字替换 ============
s = open(HTML, encoding='utf-8').read()

css_anchor = '  .cover-subtitle {'
css_add = (
    '  figure.chart { text-align: center; margin: var(--spacing-md) 0 var(--spacing-lg) 0; }\n'
    '  figure.chart img { width: 100%; }\n'
    '  figure.chart figcaption { font-family: var(--ff-body); font-size: var(--fs-small); color: var(--color-muted); text-align: center; margin-top: var(--spacing-xs); text-indent: 0; }\n\n'
)
assert css_anchor in s, 'css anchor not found'
s = s.replace(css_anchor, css_add + css_anchor, 1)

repls = [
    ('分别用词典法（CFSD 词典）、FinBERT 模型法、DeepSeek 大语言模型法构建情绪得分，在 Carhart 四因子',
     '用词典法（CFSD 词典）与 FinBERT 模型法完成全量情绪打分并构建日度情绪因子，在 Carhart 四因子'),
    ('一句话定位：这是一个"负结果"',
     '研究性质：本文是一个"负结果"'),
    ('本文采用三套独立的情绪度量方法，分别从词频、预训练模型、大语言模型三个技术路线对同一批新闻打分，以交叉验证结果稳健性。',
     '本文采用词典法与 FinBERT 模型法两套方法对全部 104 万条新闻打分以构建因子，并引入 DeepSeek 大语言模型法对随机抽样的 100 条新闻打分，用于三方法交叉验证（DeepSeek 尚未全量打分，仅作方法质量校验，未进入因子构建与回归）。'),
    ('（3）DeepSeek 大语言模型法（抽样验证已做）',
     '（3）DeepSeek 大语言模型法（仅完成 100 条抽样验证，全量打分未进行）'),
    ('前视偏差应对：用 temperature=0 且提示词要求"只依据给出的这条新闻文本判断"，并保留词典法、FinBERT 两套无前视偏差的方法做交叉验证。',
     '说明：DeepSeek 打分采用 temperature=0 保证结果可复现，且提示词要求"仅依据所给新闻文本判断"，以降低大语言模型因自身知识（知识截止日晚于样本期）可能引入的前视偏差风险。'),
    ('可见词典法正偏）',
     '反映词典法存在系统性正偏）'),
    ('· 方法提示：区分度强 ≠ 预测力强。最终仍需回到四因子回归检验情绪因子是否显著，三方法对比只是度量质量的校验，不改变"情绪无预测力"这一主结论。',
     '· 需要说明：区分度强不等于预测力强。三方法对比仅是度量质量的校验，最终仍须回到四因子回归检验情绪因子是否显著；这一对比不改变"情绪无预测力"的主结论。'),
    ('老师的质疑是对的：在统计上，"不显著"比"显著"更难证明——因为不显著可能是"真没效应"，也可能是"效应存在但你没检测出来"（功效不足）。要说服读者，必须排除后一种可能。',
     '在统计上，"不显著"比"显著"更难证明——因为不显著既可能是"真没效应"，也可能是"效应存在但未被检测出来"（检验功效不足）。要说服读者，必须排除后一种可能。'),
    ('<h2>7. 技术难点与解决（体现动手深度）</h2>',
     '<h2>7. 技术难点与解决</h2>'),
]
for old, new in repls:
    assert old in s, 'NOT FOUND: ' + old[:40]
    s = s.replace(old, new, 1)
print('文字替换完成')

# ============ 5. 插入图片 ============
def fig(png, cap):
    b64 = base64.b64encode(open(os.path.join(CHART, png), 'rb').read()).decode()
    return f'<figure class="chart"><img src="data:image/png;base64,{b64}"><figcaption>{cap}</figcaption></figure>'

a1 = '<p class="no-indent"><b>（3）DeepSeek'
assert a1 in s
s = s.replace(a1, fig('fig3_情绪分布.png', '图 1　逐条新闻情绪得分分布（词典法 vs FinBERT）') + a1, 1)

a2 = '<h3>4.3 超额收益与四因子</h3>'
assert a2 in s
blk = (fig('fig1_情绪走势.png', '图 2　日度情绪因子走势（7 日移动平均）')
       + fig('fig2_新闻数量.png', '图 3　科技新闻数量日度走势（7 日移动平均）')
       + fig('fig4_价格vs情绪.png', '图 4　515000 收盘价与模型情绪因子走势'))
s = s.replace(a2, blk + a2, 1)

a3 = '<h3>5.2 阳性对照'
assert a3 in s
blk2 = (fig('fig5_森林图.png', '图 5　情绪因子回归系数森林图（均不显著）')
        + fig('fig6_散点.png', '图 6　滞后情绪与当日超额收益散点图')
        + fig('fig7_R2对比.png', '图 7　加入情绪因子前后的 R² 对比')
        + fig('fig8_累计收益对比.png', '图 8　累计实际超额收益与模型拟合对比（四因子 vs 五因子）'))
s = s.replace(a3, blk2 + a3, 1)

a4 = '<p class="no-indent">FinBERT 把 46% 的新闻判为中性'
assert a4 in s
s = s.replace(a4, fig('fig9_三方法占比.png', '图 9　三种打分方法的分类占比对比（100 条抽样）') + a4, 1)

open(OUT, 'w', encoding='utf-8').write(s)
print('HTML written:', OUT, os.path.getsize(OUT), 'bytes')
