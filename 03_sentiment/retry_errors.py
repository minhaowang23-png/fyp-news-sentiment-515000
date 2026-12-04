#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""重打 2026-06 中 14 条 ERROR 记录并写回。"""
import json
from deepseek_score_v2 import call_deepseek

API_KEY = 'sk-286649f9d2ba49399c069894205d619c'
p = r'D:\mth301情绪打分_deepseek\news_2026-06.jsonl'

records = []
with open(p, encoding='utf-8') as f:
    for line in f:
        line = line.strip()
        if line:
            records.append(json.loads(line))

fixed = 0
for o in records:
    if o.get('deepseek_reason') == 'ERROR':
        parsed = call_deepseek(API_KEY, o.get('title') or '', o.get('content') or '')
        if parsed:
            label, score, reason = parsed
            o['deepseek_label'] = label
            o['deepseek_score'] = score
            o['deepseek_reason'] = reason
            fixed += 1
            print('修复:', (o.get('title') or '')[:25], '->', label, score, flush=True)
        else:
            print('仍失败:', (o.get('title') or '')[:25], flush=True)

with open(p, 'w', encoding='utf-8') as f:
    for o in records:
        f.write(json.dumps(o, ensure_ascii=False) + '\n')

print('成功修复', fixed, '条 / 共14条')
