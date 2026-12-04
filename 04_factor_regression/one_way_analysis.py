#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
One-way analysis: sentiment factor vs excess return.

For each sentiment scoring method, produce two figures plus statistics:
  1) Scatter plot: x-axis = sentiment score (day t), y-axis = excess return (day t+1),
     with an OLS fitted line.
  2) Box plot: group trading days into 5 quintiles by sentiment score and show the
     distribution of next-day excess return in each group.

Data alignment (to avoid look-ahead bias):
  - The sentiment factor is computed after the close of day t and only predicts
    returns from day t+1 onward.
  - Therefore both the scatter and the grouping use sentiment_{t} against
    excess_return_{t+1} (the factor is lagged by one period).

Usage:
  python one_way_analysis.py --source dictionary --start 2026-01-01 --end 2026-06-30
  python one_way_analysis.py --source finbert   --start 2026-01-01 --end 2026-06-30
  python one_way_analysis.py --source deepseek  --start 2026-01-01 --end 2026-06-30
"""
import os
import argparse
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from scipy import stats as sps

# Use the minus sign glyph instead of the Unicode minus (no CJK fonts needed).
plt.rcParams['axes.unicode_minus'] = False

# ---- Paths ----
FUND = r'D:\大学（本科）\mth301\FUND_MKT_Quotation.xlsx'
RF = r'D:\大学（本科）\mth301\无风险利率文件141014171(仅供西交利物浦大学使用)\TRD_Nrrate.xlsx'
# Source key -> (display name, CSV path)
SOURCES = {
    'dictionary': ('Dictionary (CFSD)', r'D:\mth301情绪因子\词典法\日度情绪因子_词典法.csv'),
    'finbert': ('FinBERT', r'D:\mth301情绪因子\模型\日度情绪因子_模型.csv'),
    'deepseek': ('DeepSeek', r'D:\mth301情绪因子\deepseek\日度情绪因子_deepseek.csv'),
}
OUT_DIR = r'c:\Users\98097\WorkBuddy\2026-10-05-16-36-21\output\one_way_analysis'
N_GROUPS = 5


def read_csmar(path):
    return pd.read_excel(path, header=0, skiprows=[1, 2])


def load_excess_return(start, end):
    """Read the 515000 technology ETF daily return and the risk-free rate, then
    compute the daily excess return."""
    fund = read_csmar(FUND)
    fund = fund[fund['Symbol'] == 515000][['TradingDate', 'ReturnDaily', 'ClosePrice']].copy()
    fund['TradingDate'] = pd.to_datetime(fund['TradingDate'])

    rf = read_csmar(RF)[['Clsdt', 'Nrrdaydt']].copy()
    rf['Clsdt'] = pd.to_datetime(rf['Clsdt'])

    df = fund.merge(rf, left_on='TradingDate', right_on='Clsdt', how='left')
    df['excess'] = df['ReturnDaily'] - df['Nrrdaydt'] / 100
    df = df.sort_values('TradingDate').reset_index(drop=True)
    df = df[(df['TradingDate'] >= start) & (df['TradingDate'] <= end)]
    return df[['TradingDate', 'excess']].copy()


def build_analysis(sent, excess):
    """Merge the sentiment factor with the excess return and lag by one period.
    Return the aligned DataFrame."""
    df = excess.merge(sent[['date', 'sentiment_mean']],
                      left_on='TradingDate', right_on='date', how='left')
    df = df.sort_values('TradingDate').reset_index(drop=True)
    # Lag by one period: sentiment_{t} predicts excess_{t+1}
    df['sent_lag'] = df['sentiment_mean'].shift(1)
    df = df.dropna(subset=['sent_lag', 'excess'])
    return df


def scatter_fit(df, display, key, start, end, out_dir):
    """Scatter plot with an OLS fitted line."""
    x = df['sent_lag'].to_numpy()
    y = df['excess'].to_numpy()
    res = sps.linregress(x, y)

    fig, ax = plt.subplots(figsize=(8, 5.5))
    ax.scatter(x, y, s=28, alpha=0.6, color='#1f77b4', edgecolors='white', linewidths=0.4)
    xs = np.linspace(x.min(), x.max(), 100)
    ax.plot(xs, res.slope * xs + res.intercept, color='#d62728', lw=2,
            label=f'Fitted line  y={res.slope:.4f}x{res.intercept:+.4f}')
    ax.axhline(0, color='gray', lw=0.8, ls='--')
    ax.set_xlabel('Sentiment Score (day t)', fontsize=12)
    ax.set_ylabel('Excess Return (day t+1)', fontsize=12)
    ax.set_title(f'{display} Sentiment Factor vs Excess Return ({start} to {end})', fontsize=13)
    ax.legend(fontsize=10)
    ax.grid(alpha=0.25)
    txt = (f'n={len(df)}\nSlope={res.slope:.5f}\np-value={res.pvalue:.4f}\n'
           f'R\u00b2={res.rvalue**2:.4f}\nCorr.={res.rvalue:.4f}')
    ax.text(0.03, 0.97, txt, transform=ax.transAxes, va='top', fontsize=9,
            bbox=dict(boxstyle='round', fc='#f5f5f5', ec='#cccccc'))
    fig.tight_layout()
    p = os.path.join(out_dir, f'{key}_scatter_{start}_{end}.png')
    fig.savefig(p, dpi=150)
    plt.close(fig)
    return p, res


def box_plot(df, display, key, start, end, out_dir):
    """Box plot of excess return grouped into 5 sentiment quintiles."""
    df = df.copy()
    df['group'] = pd.qcut(df['sent_lag'], N_GROUPS, labels=[f'Q{i+1}' for i in range(N_GROUPS)])
    gmeans = df.groupby('group', observed=True)['excess'].mean()

    fig, ax = plt.subplots(figsize=(8, 5.5))
    groups = list(df['group'].cat.categories)
    data = [df.loc[df['group'] == g, 'excess'].to_numpy() for g in groups]
    bp = ax.boxplot(data, patch_artist=True, showmeans=True, widths=0.6)
    ax.set_xticks(range(1, len(groups) + 1))
    ax.set_xticklabels(groups)
    colors = ['#c6dbef', '#9ecae1', '#6baed6', '#4292c6', '#2171b5']
    for patch, c in zip(bp['boxes'], colors):
        patch.set_facecolor(c)
    ax.plot(range(1, N_GROUPS + 1), gmeans.to_numpy(), color='#d62728', lw=2,
            marker='o', label='Group mean')
    ax.axhline(0, color='gray', lw=0.8, ls='--')
    ax.set_xlabel('Sentiment Quintile (Q1 = most negative to Q5 = most positive)', fontsize=12)
    ax.set_ylabel('Excess Return (day t+1)', fontsize=12)
    ax.set_title(f'{display}: Excess Return by Sentiment Quintile ({start} to {end})', fontsize=13)
    ax.legend(fontsize=10)
    ax.grid(axis='y', alpha=0.25)
    fig.tight_layout()
    p = os.path.join(out_dir, f'{key}_box_{start}_{end}.png')
    fig.savefig(p, dpi=150)
    plt.close(fig)

    # Group-mean summary table
    stat = pd.DataFrame({
        'Group': list(df['group'].cat.categories),
        'Sentiment mean': df.groupby('group', observed=True)['sent_lag'].mean().round(4).to_numpy(),
        'N': df.groupby('group', observed=True)['excess'].count().to_numpy(),
        'Excess return mean': gmeans.round(6).to_numpy(),
    })
    return p, stat


def main():
    global N_GROUPS
    ap = argparse.ArgumentParser()
    ap.add_argument('--source', default='dictionary', choices=list(SOURCES.keys()))
    ap.add_argument('--start', default='2026-01-01')
    ap.add_argument('--end', default='2026-06-30')
    ap.add_argument('--groups', type=int, default=N_GROUPS)
    args = ap.parse_args()
    N_GROUPS = args.groups
    key = args.source
    display, csv_path = SOURCES[args.source]

    os.makedirs(OUT_DIR, exist_ok=True)

    sent = pd.read_csv(csv_path)
    sent['date'] = pd.to_datetime(sent['date'])

    excess = load_excess_return(args.start, args.end)
    df = build_analysis(sent, excess)

    print('=' * 60)
    print(f'One-way analysis: {display}  {args.start} ~ {args.end}')
    print(f'Valid observations (after lagging the factor by one period): {len(df)}')
    print(f'Sentiment factor range: {df["sent_lag"].min():.4f} ~ {df["sent_lag"].max():.4f}')
    print(f'Excess return mean: {df["excess"].mean():.6f}')
    print('=' * 60)

    p1, res = scatter_fit(df, display, key, args.start, args.end, OUT_DIR)
    print(f'\n[Scatter plot + fitted line]')
    print(f'  Slope={res.slope:.5f}  Intercept={res.intercept:.5f}  t={res.slope/res.stderr:.3f}  '
          f'p-value={res.pvalue:.4f}  R\u00b2={res.rvalue**2:.4f}')
    print(f'  Figure: {p1}')

    p2, stat = box_plot(df, display, key, args.start, args.end, OUT_DIR)
    print(f'\n[Box plot group statistics]')
    print(stat.to_string(index=False))
    print(f'  Figure: {p2}')

    # Monotonicity check: Q5 - Q1 long-short spread
    q1 = stat['Excess return mean'].iloc[0]
    q5 = stat['Excess return mean'].iloc[-1]
    print(f'\n[Long-short spread] Q5 (most positive) - Q1 (most negative) = {q5 - q1:.6f}')

    # Save statistics to a text file
    txt_path = os.path.join(OUT_DIR, f'{key}_{args.start}_{args.end}_stats.txt')
    with open(txt_path, 'w', encoding='utf-8') as f:
        f.write(f'One-way analysis: {display}  {args.start} ~ {args.end}\n')
        f.write(f'Valid observations: {len(df)}\n')
        f.write(f'Fitted slope={res.slope:.5f}  t={res.slope/res.stderr:.3f}  '
                f'p={res.pvalue:.4f}  R\u00b2={res.rvalue**2:.4f}\n\n')
        f.write(stat.to_string(index=False) + '\n')
        f.write(f'\nLong-short spread Q5 - Q1 = {q5 - q1:.6f}\n')
    print(f'\nStatistics saved: {txt_path}')


if __name__ == '__main__':
    main()
