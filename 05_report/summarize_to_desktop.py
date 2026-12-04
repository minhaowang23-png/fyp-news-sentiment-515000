#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""汇总 DeepSeek 半年打分结果到桌面 Excel（供用户检查质量）。

1. 把 14 条审核拦截记录的 reason 从 ERROR 改为 BLOCKED（聚合时剔除）
2. 统计：总体 + 各月的条数、label 分布、score 分布、拦截数
3. 随机抽样 100 条（seed=42 可复现），含 title/content/label/score/reason
4. 输出到桌面 DeepSeek打分结果_2026上半年_检查表.xlsx
"""
import json
import random
import statistics
from collections import Counter

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

MONTHS = ['2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06']
OUT_DIR = r'D:\mth301情绪打分_deepseek'
DESKTOP = r'C:\Users\98097\Desktop\DeepSeek打分结果_2026上半年_检查表.xlsx'

# ---------- 步骤1：更新 14 条 BLOCKED 标记 ----------
p06 = OUT_DIR + r'\news_2026-06.jsonl'
records06 = []
with open(p06, encoding='utf-8') as f:
    for line in f:
        line = line.strip()
        if line:
            records06.append(json.loads(line))
blocked = 0
for o in records06:
    if o.get('deepseek_reason') == 'ERROR':
        o['deepseek_reason'] = 'BLOCKED'
        blocked += 1
with open(p06, 'w', encoding='utf-8') as f:
    for o in records06:
        f.write(json.dumps(o, ensure_ascii=False) + '\n')
print(f'已将 {blocked} 条标记为 BLOCKED（审核拦截）')

# ---------- 步骤2：读全部记录并统计 ----------
all_records = []
for ym in MONTHS:
    p = OUT_DIR + rf'\news_{ym}.jsonl'
    with open(p, encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if line:
                all_records.append(json.loads(line))

print('总记录数:', len(all_records))

# 总体统计
labels = Counter()
scores = []
blocked_total = 0
for o in all_records:
    if o.get('deepseek_reason') == 'BLOCKED':
        blocked_total += 1
        continue
    lab = o.get('deepseek_label')
    if lab in ('positive', 'neutral', 'negative'):
        labels[lab] += 1
    sc = o.get('deepseek_score')
    if sc is not None:
        scores.append(sc)

print('label 分布:', dict(labels))
print('score: 均值=%.4f 中位=%.4f 标准差=%.4f' % (
    statistics.mean(scores), statistics.median(scores), statistics.stdev(scores)))
print('BLOCKED 总数:', blocked_total)

# 各月统计
monthly = []
for ym in MONTHS:
    p = OUT_DIR + rf'\news_{ym}.jsonl'
    n = 0
    lab_c = Counter()
    sc = []
    blk = 0
    with open(p, encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            o = json.loads(line)
            n += 1
            if o.get('deepseek_reason') == 'BLOCKED':
                blk += 1
                continue
            if o.get('deepseek_label') in ('positive', 'neutral', 'negative'):
                lab_c[o['deepseek_label']] += 1
            if o.get('deepseek_score') is not None:
                sc.append(o['deepseek_score'])
    monthly.append({
        'ym': ym, 'n': n, 'pos': lab_c['positive'], 'neu': lab_c['neutral'],
        'neg': lab_c['negative'], 'blk': blk,
        'mean': statistics.mean(sc) if sc else 0.0,
    })

# ---------- 步骤3：抽样 100 条（可复现） ----------
rng = random.Random(42)
valid = [o for o in all_records if o.get('deepseek_reason') != 'BLOCKED'
         and o.get('deepseek_label') in ('positive', 'neutral', 'negative')]
sample = rng.sample(valid, 100)

# ---------- 步骤4：写 Excel ----------
wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = '汇总统计'

bold = Font(bold=True, color='FFFFFF')
head_fill = PatternFill('solid', fgColor='1D4E89')
lab_cn = {'positive': '正面', 'neutral': '中性', 'negative': '负面'}

# 标题
ws1['A1'] = 'DeepSeek 半年打分结果汇总（2026-01 ~ 2026-06）'
ws1['A1'].font = Font(bold=True, size=14)
ws1['A2'] = f'总条数：{len(all_records):,}　成功：{len(valid):,}　审核拦截(BLOCKED)：{blocked_total}'
ws1['A3'] = f'label 分布：正面 {labels["positive"]:,}（{labels["positive"]/len(valid)*100:.1f}%）　中性 {labels["neutral"]:,}（{labels["neutral"]/len(valid)*100:.1f}%）　负面 {labels["negative"]:,}（{labels["negative"]/len(valid)*100:.1f}%）'
ws1['A4'] = f'score：均值 {statistics.mean(scores):.4f}　中位数 {statistics.median(scores):.4f}　标准差 {statistics.stdev(scores):.4f}'

# 各月表头
headers = ['月份', '总条数', '正面', '中性', '负面', '拦截', 'score均值']
r = 6
for c, h in enumerate(headers, 1):
    cell = ws1.cell(r, c, h)
    cell.font = bold
    cell.fill = head_fill
    cell.alignment = Alignment(horizontal='center')
for m in monthly:
    r += 1
    ws1.cell(r, 1, m['ym'])
    ws1.cell(r, 2, m['n'])
    ws1.cell(r, 3, m['pos'])
    ws1.cell(r, 4, m['neu'])
    ws1.cell(r, 5, m['neg'])
    ws1.cell(r, 6, m['blk'])
    ws1.cell(r, 7, round(m['mean'], 4))
for c in range(1, 8):
    ws1.column_dimensions[get_column_letter(c)].width = 14

# 说明
r += 2
ws1.cell(r, 1, '说明：14 条新闻（"挪威禁止小学生使用AI"相关）触发 DeepSeek 内容审核被拦截，已标记 BLOCKED，聚合日度因子时将剔除（占比 0.007%，影响可忽略）。').font = Font(color='C0392B', size=10)

# 抽样 sheet
ws2 = wb.create_sheet('抽样100条')
h2 = ['序号', '日期', '标题', '内容(截断)', 'label', 'score', 'reason']
for c, h in enumerate(h2, 1):
    cell = ws2.cell(1, c, h)
    cell.font = bold
    cell.fill = head_fill
for i, o in enumerate(sample, 1):
    ws2.cell(i + 1, 1, i)
    ws2.cell(i + 1, 2, o.get('datetime', '')[:16])
    ws2.cell(i + 1, 3, (o.get('title') or '')[:60])
    ws2.cell(i + 1, 4, (o.get('content') or '')[:100])
    ws2.cell(i + 1, 5, lab_cn.get(o.get('deepseek_label'), o.get('deepseek_label')))
    ws2.cell(i + 1, 6, round(o.get('deepseek_score') or 0, 2))
    ws2.cell(i + 1, 7, o.get('deepseek_reason') or '')
widths2 = [6, 16, 40, 40, 8, 8, 30]
for c, w in enumerate(widths2, 1):
    ws2.column_dimensions[get_column_letter(c)].width = w

wb.save(DESKTOP)
print('已生成:', DESKTOP)
