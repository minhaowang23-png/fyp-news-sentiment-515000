#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DeepSeek 打分实时进度监控

每 20 秒读取一次打分输出文件的完成条数，更新桌面的 HTML 进度面板。
HTML 带 <meta refresh>，用浏览器打开后每 15 秒自动刷新，实时看到进度。

桌面文件: C:\\Users\\98097\\Desktop\\DeepSeek打分进度.html
"""
import os
import glob
import json
import time
from datetime import datetime

IN_DIR = r'D:\mth301科技新闻筛选'
OUT_DIR = r'D:\mth301情绪打分_deepseek'
HTML_PATH = r'C:\Users\98097\Desktop\DeepSeek打分进度.html'

MONTHS = ['2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06']


def count_lines(path):
    if not os.path.exists(path):
        return 0
    return sum(1 for _ in open(path, encoding='utf-8'))


def count_error(path):
    if not os.path.exists(path):
        return 0
    n = 0
    for line in open(path, encoding='utf-8'):
        if '"deepseek_reason": "ERROR"' in line:
            n += 1
    return n


def render_html(rows, total_done, total_all, errors):
    pct = (total_done / total_all * 100) if total_all else 0.0
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    rows_html = []
    for ym, done, total in rows:
        mp = (done / total * 100) if total else 0.0
        color = '#2ecc71' if done >= total else '#3498db'
        rows_html.append(
            f'<tr><td>{ym}</td><td class="num">{done:,}</td><td class="num">{total:,}</td>'
            f'<td><div class="bar"><div style="width:{mp:.1f}%;background:{color}"></div></div></td>'
            f'<td class="num">{mp:.1f}%</td></tr>'
        )
    rows_str = '\n'.join(rows_html)
    overall_color = '#2ecc71' if total_done >= total_all else '#3498db'
    html = f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta http-equiv="refresh" content="15">
<title>DeepSeek 打分进度</title>
<style>
  body {{ font-family: "Microsoft YaHei", sans-serif; background:#f5f6f8; color:#1f2937; margin:0; padding:32px; }}
  .card {{ max-width:720px; margin:0 auto; background:#fff; border-radius:12px; padding:28px 32px; box-shadow:0 2px 12px rgba(0,0,0,.08); }}
  h1 {{ font-size:22px; margin:0 0 4px; }}
  .sub {{ color:#6b7280; font-size:13px; margin:0 0 24px; }}
  .big {{ font-size:40px; font-weight:700; color:#1f2937; }}
  .big small {{ font-size:16px; color:#6b7280; font-weight:400; }}
  .bar {{ background:#e5e7eb; border-radius:999px; height:20px; overflow:hidden; margin:10px 0; }}
  .bar div {{ height:100%; border-radius:999px; transition:width .5s; }}
  table {{ width:100%; border-collapse:collapse; margin-top:20px; }}
  th, td {{ padding:10px 8px; text-align:left; font-size:14px; border-bottom:1px solid #f0f0f0; }}
  th {{ color:#6b7280; font-weight:600; }}
  .num {{ text-align:right; font-variant-numeric:tabular-nums; }}
  .err {{ color:#e74c3c; font-weight:600; }}
  .foot {{ margin-top:20px; color:#9ca3af; font-size:12px; text-align:center; }}
</style>
</head>
<body>
<div class="card">
  <h1>DeepSeek 半年打分进度</h1>
  <p class="sub">数据源：D:\\mth301科技新闻筛选 → 输出：D:\\mth301情绪打分_deepseek（边打边写，可断点续传）</p>
  <div class="big">{total_done:,} <small>/ {total_all:,} 条 · {pct:.1f}%</small></div>
  <div class="bar"><div style="width:{pct:.1f}%;background:{overall_color}"></div></div>
  <p style="font-size:14px;color:#6b7280;">失败（ERROR）<span class="err">{errors:,}</span> 条</p>
  <table>
    <tr><th>月份</th><th style="text-align:right">已打</th><th style="text-align:right">总数</th><th style="width:40%">进度</th><th style="text-align:right">完成率</th></tr>
    {rows_str}
  </table>
  <p class="foot">最后更新：{now} · 本页每 15 秒自动刷新</p>
</div>
</body>
</html>'''
    with open(HTML_PATH, 'w', encoding='utf-8') as f:
        f.write(html)


def main():
    print('进度监控启动，每 20 秒更新桌面 HTML ...', flush=True)
    while True:
        rows = []
        total_done = 0
        total_all = 0
        errors = 0
        for ym in MONTHS:
            inp = os.path.join(IN_DIR, f'news_{ym}.jsonl')
            out = os.path.join(OUT_DIR, f'news_{ym}.jsonl')
            total = count_lines(inp)
            done = count_lines(out)
            err = count_error(out)
            rows.append((ym, done, total))
            total_done += done
            total_all += total
            errors += err
        render_html(rows, total_done, total_all, errors)
        print(f'[{datetime.now().strftime("%H:%M:%S")}] '
              f'进度 {total_done:,}/{total_all:,} '
              f'({total_done / total_all * 100:.1f}%)，失败 {errors}', flush=True)
        if total_all > 0 and total_done >= total_all:
            print('全部完成，监控结束。', flush=True)
            break
        time.sleep(20)


if __name__ == '__main__':
    main()
