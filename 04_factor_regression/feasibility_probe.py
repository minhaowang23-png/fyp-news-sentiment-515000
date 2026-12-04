# -*- coding: utf-8 -*-
"""
个股新闻情绪可行性探测：
1. 拉取 A 股全量列表（代码+名称+总市值）
2. 扫描全部科技新闻的 hit_keywords，统计频次
3. 关键词 -> A股名称 精确匹配，统计可归因到个股的新闻占比、覆盖股票数
4. 按市值分组看大小盘新闻覆盖差异
"""
import json, glob, urllib.request
from collections import Counter, defaultdict

NEWS_DIR = r'D:\mth301科技新闻筛选'
PROXY = urllib.request.ProxyHandler({})  # 直连，不走代理
opener = urllib.request.build_opener(PROXY)
opener.addheaders = [('User-Agent', 'Mozilla/5.0')]

def fetch_stock_list():
    """东财接口拉全量 A 股：name -> (code, total_mktcap)"""
    stocks = {}
    fs = 'm:0+t:6,m:0+t:80,m:1+t:2,m:1+t:23'
    for pn in range(1, 200):
        url = (f'http://push2.eastmoney.com/api/qt/clist/get?pn={pn}&pz=100&po=1'
               f'&np=1&fltt=2&invt=2&fid=f20&fs={fs}&fields=f12,f14,f20')
        try:
            data = json.loads(opener.open(url, timeout=30).read().decode('utf-8', 'ignore'))
        except Exception as e:
            print(f'拉列表失败 pn={pn}: {e}')
            break
        diff = (data.get('data') or {}).get('diff') or []
        if not diff:
            break
        for d in diff:
            code = d['f12']; name = d['f14']; cap = d.get('f20') or 0
            stocks[name] = (code, cap)
        if pn >= 60:
            break
    return stocks

def main():
    print('== 1. 拉取 A 股列表 ==')
    stocks = fetch_stock_list()
    print(f'A 股总数: {len(stocks)}')
    name2cap = {name: cap for name, (code, cap) in stocks.items()}
    name_set = set(name2cap.keys())

    print('\n== 2. 扫描全部新闻 hit_keywords ==')
    files = sorted(glob.glob(NEWS_DIR + r'\news_*.jsonl'))
    print(f'新闻文件数: {len(files)}')
    kw_counter = Counter()          # 关键词 -> 频次
    total_news = 0
    # 每条新闻：是否有至少一个关键词精确命中 A 股名称
    stock_news = Counter()          # 股票名 -> 命中新闻条数
    matched_news = 0
    no_kw_news = 0
    for f in files:
        with open(f, encoding='utf-8', errors='ignore') as fin:
            for line in fin:
                line = line.strip()
                if not line:
                    continue
                try:
                    o = json.loads(line)
                except Exception:
                    continue
                total_news += 1
                kws = o.get('hit_keywords') or []
                if not kws:
                    no_kw_news += 1
                    continue
                hit_names = set()
                for kw in kws:
                    kw_counter[kw] += 1
                    if kw in name_set:
                        hit_names.add(kw)
                if hit_names:
                    matched_news += 1
                    for nm in hit_names:
                        stock_news[nm] += 1

    print(f'新闻总条数: {total_news:,}')
    print(f'无关键词新闻: {no_kw_news:,} ({no_kw_news/total_news*100:.1f}%)')
    print(f'去重关键词数: {len(kw_counter):,}')
    print(f'精确命中 A 股名称的新闻: {matched_news:,} ({matched_news/total_news*100:.1f}%)')
    print(f'被命中的 A 股股票数: {len(stock_news)}')

    print('\n== 3. top 30 高频关键词（看是公司名还是主题词）==')
    for kw, c in kw_counter.most_common(30):
        mark = '  [A股]' if kw in name_set else ''
        print(f'  {kw:<12} {c:>7,}{mark}')

    print('\n== 4. 被命中的股票按市值分档（大小盘新闻覆盖）==')
    # 用总市值分三档
    def bucket(cap):
        if cap >= 500e8: return '大盘(≥500亿)'
        if cap >= 100e8: return '中盘(100~500亿)'
        return '小盘(<100亿)'
    bucket_news = Counter()
    bucket_stocks = Counter()
    for nm, c in stock_news.items():
        cap = name2cap.get(nm, 0)
        b = bucket(cap)
        bucket_news[b] += c
        bucket_stocks[b] += 1
    for b in ['大盘(≥500亿)', '中盘(100~500亿)', '小盘(<100亿)']:
        print(f'  {b:<16} 覆盖股票 {bucket_stocks[b]:>4} 只, 新闻 {bucket_news[b]:>7,} 条')

    print('\n== 5. 新闻最多的 top 20 只股票 ==')
    for nm, c in stock_news.most_common(20):
        code, cap = stocks[nm]
        print(f'  {nm:<8} {code}  市值 {cap/1e8:>7.0f}亿  新闻 {c:>6,} 条')

    # 小盘股新闻稀疏度
    print('\n== 6. 小盘股新闻稀疏度（<100亿）==')
    small_caps = [nm for nm in stock_news if name2cap.get(nm, 0) < 100e8]
    if small_caps:
        counts = [stock_news[nm] for nm in small_caps]
        avg = sum(counts) / len(small_caps)
        print(f'  小盘股 {len(small_caps)} 只, 平均每只 {avg:.1f} 条新闻(5.8年累计), '
              f'中位数 {sorted(counts)[len(counts)//2]} 条')
        print(f'  日均新闻 < 1 条的小盘股: {sum(1 for c in counts if c < 2113)} 只')
    else:
        print('  无小盘股被命中')

if __name__ == '__main__':
    main()
