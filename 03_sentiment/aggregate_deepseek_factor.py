#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DeepSeek 逐条打分 -> 日度情绪因子聚合

读取 D:\\mth301情绪打分_deepseek\\news_*.jsonl 的 deepseek_score，
按交易日（datetime 的日期部分）求均值，输出与词典法/FinBERT 一致的格式：
    date, sentiment_mean, news_count, sentiment_std

剔除被内容审核拦截（BLOCKED）或失败（ERROR）的记录——不伪造、不冒充分数。

输出: D:\\mth301情绪因子\\deepseek\\日度情绪因子_deepseek.csv
"""
import os
import json
import glob
import pandas as pd

IN_DIR = r'D:\mth301情绪打分_deepseek'
OUT_DIR = r'D:\mth301情绪因子\deepseek'
OUT_CSV = os.path.join(OUT_DIR, '日度情绪因子_deepseek.csv')

MONTHS = ['2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06']

rows = []          # (date, score)
blocked = 0
missing = 0

for ym in MONTHS:
    p = os.path.join(IN_DIR, f'news_{ym}.jsonl')
    if not os.path.exists(p):
        print(f'[跳过] {p} 不存在')
        continue
    with open(p, encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                o = json.loads(line)
            except Exception:
                continue
            reason = o.get('deepseek_reason')
            if reason in ('BLOCKED', 'ERROR'):
                blocked += 1
                continue
            score = o.get('deepseek_score')
            if score is None:
                missing += 1
                continue
            try:
                score = float(score)
            except (TypeError, ValueError):
                missing += 1
                continue
            dt = str(o.get('datetime') or '')[:10]
            if not dt:
                missing += 1
                continue
            rows.append((dt, score))

print(f'有效打分记录: {len(rows)}')
print(f'剔除 BLOCKED/ERROR: {blocked}')
print(f'剔除缺失/异常: {missing}')

df = pd.DataFrame(rows, columns=['date', 'score'])
g = df.groupby('date')['score']
out = pd.DataFrame({
    'date': g.mean().index,
    'sentiment_mean': g.mean().round(6).to_numpy(),
    'news_count': g.count().to_numpy(),
    'sentiment_std': g.std().round(6).fillna(0.0).to_numpy(),
})
out = out.sort_values('date').reset_index(drop=True)

os.makedirs(OUT_DIR, exist_ok=True)
out.to_csv(OUT_CSV, index=False, encoding='utf-8-sig')

print(f'\n日度因子已保存: {OUT_CSV}')
print(f'交易日数: {len(out)}')
print(f'日期范围: {out["date"].min()} ~ {out["date"].max()}')
print(f'sentiment_mean 范围: {out["sentiment_mean"].min():.4f} ~ {out["sentiment_mean"].max():.4f}')
print(f'日均新闻条数: {out["news_count"].mean():.0f}')
print(f'\n前5行:')
print(out.head().to_string(index=False))
