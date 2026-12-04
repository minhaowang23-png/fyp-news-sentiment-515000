#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DeepSeek 情绪打分脚本 v2（边打边写 + 条级断点续传）

与 v1（sentiment_deepseek_score.py）的关系：
  - SYSTEM_PROMPT 提示词【原封不动】复制自 v1，与 100 条人工校验抽样时完全一致
  - 模型名 / temperature / max_tokens / 内容截断长度 均保持 v1 原值
  - 仅新增：边打边写（打一条存一条，中断不丢）、条级断点续传、--start/--end 月份过滤

输入:  D:\\mth301科技新闻筛选\\news_*.jsonl（含 datetime/title/content/hit_keywords/hit_categories）
输出:  D:\\mth301情绪打分_deepseek\\news_*.jsonl（边打边写，可断点续传）

每条输出完整留存：
  原始字段: datetime, title, content, hit_keywords, hit_categories
  打分字段: deepseek_label, deepseek_score, deepseek_reason
  辅助字段: _uid（datetime+title 的 hash，用于断点续传去重）

用法:
  python deepseek_score_v2.py --api-key sk-xxxx --start 2026-01 --end 2026-06
"""
import os
import sys
import json
import glob
import time
import argparse
import re
import hashlib
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests

# ---- 默认路径 ----
IN_DIR = r'D:\mth301科技新闻筛选'
OUT_DIR = r'D:\mth301情绪打分_deepseek'
API_URL = 'https://api.deepseek.com/chat/completions'
MODEL = 'deepseek-chat'      # 保持 v1 原值（DeepSeek 官方现已路由至 deepseek-flash）
MAX_WORKERS = 16
MAX_RETRY = 3
MAX_LEN = 1500

SYSTEM_PROMPT = '''你是一名中文金融新闻情绪分析专家，任务是基于给定新闻文本，判断它对被报道主体（科技公司/标的，或行业整体）的股价情绪倾向。

判断规则：
1. 情绪主体：优先判断新闻中被报道的具体公司/标的；若描述的是行业整体，则判断行业层面情绪。
2. 以正文为准，标题仅作参考（标题与正文矛盾时以正文为主）。
3. 中性标准：只有纯事实陈述、不含任何利好或利空倾向时才判 neutral；只要有任何方向性倾向，就给出非零 score。
4. 分数锚点（务必按此尺度打分）：
   +0.8 ~ +1.0  重大利好（业绩大增、重大突破、获大单）
   +0.4 ~ +0.7  明显利好（上涨、增长、合作）
   +0.1 ~ +0.3  轻微利好
   0            中性
   -0.1 ~ -0.3  轻微利空
   -0.4 ~ -0.7  明显利空（下跌、亏损、减持）
   -0.8 ~ -1.0  重大利空（暴雷、退市、重大诉讼）

只输出一个 JSON 对象，不要输出任何其他文字、不要用代码块包裹，格式如下：
{"label":"positive|neutral|negative","score":-1到1之间的小数,"reason":"一句话判断依据(不超过30字，需具体可验证，如'净利增长20%'，不要只写'利好')"}

示例：
输入：新闻标题：某科技公司一季度净利润同比增长20.6%
输出：{"label":"positive","score":0.7,"reason":"净利同比增长20.6%，业绩明显改善"}'''


def parse_response(text):
    """稳健解析模型输出，提取 (label, score, reason)。"""
    text = (text or '').strip()
    try:
        o = json.loads(text)
        return _norm(o)
    except Exception:
        pass
    m = re.search(r'\{.*?\}', text, re.S)
    if m:
        try:
            o = json.loads(m.group(0))
            return _norm(o)
        except Exception:
            pass
    label = re.search(r'(positive|neutral|negative)', text, re.I)
    score = re.search(r'score["\']?\s*[:：]\s*["\']?(-?\d+(?:\.\d+)?)', text, re.I)
    reason = re.search(r'reason["\']?\s*[:：]\s*["\']([^"\']{1,60})', text, re.I)
    if label:
        return _norm({'label': label.group(1).lower(),
                      'score': float(score.group(1)) if score else 0.0,
                      'reason': reason.group(1) if reason else ''})
    return None


def _norm(o):
    label = str(o.get('label', '')).lower()
    if label not in ('positive', 'neutral', 'negative'):
        label = 'neutral'
    try:
        score = float(o.get('score', 0.0))
    except Exception:
        score = 0.0
    score = max(-1.0, min(1.0, score))
    return label, score, str(o.get('reason', ''))[:60]


def call_deepseek(api_key, title, content, idx=None):
    """单条调用 DeepSeek，返回 (label, score, reason) 或 None。"""
    text = f'新闻标题：{title}\n新闻内容：{content[:MAX_LEN]}'
    payload = {
        'model': MODEL,
        'messages': [
            {'role': 'system', 'content': SYSTEM_PROMPT},
            {'role': 'user', 'content': text},
        ],
        'temperature': 0.0,
        'max_tokens': 128,
        'stream': False,
    }
    headers = {
        'Authorization': f'Bearer {api_key}',
        'Content-Type': 'application/json',
    }
    last_err = None
    for attempt in range(1, MAX_RETRY + 1):
        try:
            r = requests.post(API_URL, headers=headers, json=payload, timeout=60)
            if r.status_code == 200:
                msg = r.json()['choices'][0]['message']['content']
                parsed = parse_response(msg)
                if parsed:
                    return parsed
                last_err = f'解析失败: {msg[:80]!r}'
            else:
                last_err = f'HTTP {r.status_code}: {r.text[:120]}'
        except Exception as e:
            last_err = str(e)
        time.sleep(2 ** attempt)
    return None


def _uid(o):
    """生成记录唯一键，用于断点续传去重。"""
    key = (o.get('datetime') or '') + '||' + (o.get('title') or '')[:60]
    return hashlib.md5(key.encode('utf-8')).hexdigest()


def score_file(api_key, in_path, out_path):
    """对单个 jsonl 文件边打边写，返回 (本次处理条数, 失败条数)。"""
    records = []
    with open(in_path, encoding='utf-8') as fin:
        for line in fin:
            line = line.strip()
            if line:
                records.append(json.loads(line))

    # 读取已完成的 uid 集合（断点续传）
    done_uids = set()
    if os.path.exists(out_path):
        with open(out_path, encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    o = json.loads(line)
                    done_uids.add(o.get('_uid') or _uid(o))
                except Exception:
                    pass

    todo = [(i, o) for i, o in enumerate(records) if _uid(o) not in done_uids]
    if not todo:
        print(f'    {os.path.basename(in_path)} 已全部完成，跳过', flush=True)
        return 0, 0

    print(f'    {os.path.basename(in_path)}: 共 {len(records)} 条，'
          f'已完成 {len(records) - len(todo)} 条，待打 {len(todo)} 条', flush=True)

    lock = threading.Lock()
    fout = open(out_path, 'a', encoding='utf-8')
    fail = 0
    done = 0

    def work(item):
        i, o = item
        parsed = call_deepseek(api_key, o.get('title') or '', o.get('content') or '', i)
        return o, parsed

    try:
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
            futs = [ex.submit(work, (i, o)) for i, o in todo]
            for fut in as_completed(futs):
                o, parsed = fut.result()
                if parsed:
                    label, score, reason = parsed
                    o['deepseek_label'] = label
                    o['deepseek_score'] = score
                    o['deepseek_reason'] = reason
                else:
                    o['deepseek_label'] = None
                    o['deepseek_score'] = None
                    o['deepseek_reason'] = 'ERROR'
                    fail += 1
                o['_uid'] = _uid(o)
                with lock:
                    fout.write(json.dumps(o, ensure_ascii=False) + '\n')
                    fout.flush()
                done += 1
                if done % 200 == 0:
                    print(f'      进度 {done}/{len(todo)}，失败 {fail}', flush=True)
    finally:
        fout.close()

    print(f'    完成 {done} 条，失败 {fail} 条', flush=True)
    return done, fail


def _ym(f):
    m = re.search(r'news_(\d{4}-\d{2})\.jsonl', os.path.basename(f))
    return m.group(1) if m else ''


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--api-key', default=os.environ.get('DEEPSEEK_API_KEY', ''))
    ap.add_argument('--input', default='', help='单个输入文件；留空则处理 IN_DIR 下月份文件')
    ap.add_argument('--output', default='', help='单个输出文件（配合 --input 使用）')
    ap.add_argument('--start', default='', help='起始月份 YYYY-MM（含）')
    ap.add_argument('--end', default='', help='结束月份 YYYY-MM（含）')
    args = ap.parse_args()

    if not args.api_key:
        print('缺少 DeepSeek API Key。请用 --api-key sk-xxxx 或设置环境变量 DEEPSEEK_API_KEY')
        sys.exit(1)

    t0 = time.time()

    if args.input:
        os.makedirs(os.path.dirname(args.output) or '.', exist_ok=True)
        n, fail = score_file(args.api_key, args.input, args.output)
        print(f'完成 {n} 条，失败 {fail} 条，耗时 {time.time() - t0:.0f}s')
        return

    os.makedirs(OUT_DIR, exist_ok=True)
    files = sorted(glob.glob(os.path.join(IN_DIR, 'news_*.jsonl')))
    if args.start:
        files = [f for f in files if _ym(f) >= args.start]
    if args.end:
        files = [f for f in files if _ym(f) <= args.end]
    print(f'待处理 {len(files)} 个月份文件，model={MODEL}，并发={MAX_WORKERS}')
    if files:
        print(f'范围: {_ym(files[0])} ~ {_ym(files[-1])}')
    total = 0
    for i, f in enumerate(files, 1):
        base = os.path.basename(f)
        out = os.path.join(OUT_DIR, base)
        print(f'[{i}/{len(files)}] 处理 {base} ...', flush=True)
        n, fail = score_file(args.api_key, f, out)
        total += n
        print(f'  累计 {total} 条，耗时 {time.time() - t0:.0f}s', flush=True)

    print(f'全部完成，总条数 {total}，总耗时 {time.time() - t0:.0f}s')


if __name__ == '__main__':
    main()
