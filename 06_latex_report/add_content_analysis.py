# -*- coding: utf-8 -*-
"""
补数据脚本：为中期报告补充
  1) 描述性统计表（2026-H1 三方法情绪分 + 超额收益 + 相关系数）
  2) Carhart 四因子回归结果（2026-H1 三方法，n=116；全样本词典/模型 n=1372 作对照）

复用 regression.py / one_way_analysis.py 的路径与口径，只输出真实计算值。
"""
import os, json
import pandas as pd
import numpy as np
import statsmodels.api as sm

FUND = r'D:\大学（本科）\mth301\FUND_MKT_Quotation.xlsx'
FF3 = r'D:\大学（本科）\mth301\三因子模型指标(日)132201088(仅供西交利物浦大学使用)\STK_MKT_THRFACDAY.xlsx'
FF4 = r'D:\大学（本科）\mth301\STK_MKT_CARHARTFOURFACTORS.xlsx'
RF = r'D:\大学（本科）\mth301\无风险利率文件141014171(仅供西交利物浦大学使用)\TRD_Nrrate.xlsx'
SENT = {
    'dictionary': r'D:\mth301情绪因子\词典法\日度情绪因子_词典法.csv',
    'finbert': r'D:\mth301情绪因子\模型\日度情绪因子_模型.csv',
    'deepseek': r'D:\mth301情绪因子\deepseek\日度情绪因子_deepseek.csv',
}
MARKET = 'P9714'

def read_csmar(path):
    return pd.read_excel(path, header=0, skiprows=[1, 2])

def build_panel(start, end):
    """合并 515000 ETF 超额收益 + 四因子 + 情绪（滞后一期），返回带 sent_lag 的宽表。"""
    fund = read_csmar(FUND)
    fund = fund[fund['Symbol'] == 515000][['TradingDate', 'ReturnDaily', 'ClosePrice']].copy()
    fund['TradingDate'] = pd.to_datetime(fund['TradingDate'])

    ff3 = read_csmar(FF3)
    ff3 = ff3[ff3['MarkettypeID'] == MARKET][['TradingDate', 'RiskPremium1', 'SMB1', 'HML1']].copy()
    ff3['TradingDate'] = pd.to_datetime(ff3['TradingDate'])

    ff4 = read_csmar(FF4)
    ff4 = ff4[ff4['MarkettypeID'] == MARKET][['TradingMonth', 'UMD1']].copy()
    ff4['TradingMonth'] = ff4['TradingMonth'].astype(str).str.strip()

    rf = read_csmar(RF)[['Clsdt', 'Nrrdaydt']].copy()
    rf['Clsdt'] = pd.to_datetime(rf['Clsdt'])

    df = fund.merge(rf, left_on='TradingDate', right_on='Clsdt', how='left')
    df = df.merge(ff3, on='TradingDate', how='left')
    df['ym'] = df['TradingDate'].dt.strftime('%Y-%m')
    df = df.merge(ff4[['TradingMonth', 'UMD1']], left_on='ym', right_on='TradingMonth', how='left')
    df['excess'] = df['ReturnDaily'] - df['Nrrdaydt'] / 100
    df = df.sort_values('TradingDate').reset_index(drop=True)

    out = {}
    for name, path in SENT.items():
        s = pd.read_csv(path)
        s['date'] = pd.to_datetime(s['date'])
        d = df.merge(s[['date', 'sentiment_mean']], left_on='TradingDate', right_on='date', how='left')
        d = d.sort_values('TradingDate').reset_index(drop=True)
        d['sent_lag'] = d['sentiment_mean'].shift(1)
        out[name] = d
    return out

def reg(y, X4, X5):
    """返回四因子/五因子回归的关键统计量。"""
    X4c = sm.add_constant(X4)
    X5c = sm.add_constant(X5)
    kw = dict(cov_type='HAC', cov_kwds={'maxlags': max(1, int(len(y) ** 0.5))})
    m4 = sm.OLS(y, X4c).fit(**kw)
    m5 = sm.OLS(y, X5c).fit(**kw)
    return m4, m5

def main():
    result = {'descriptive': {}, 'regression': {}}

    # ============ 描述性统计（2026-H1） ============
    panels = build_panel('2026-01-01', '2026-06-30')
    corr_rows = {}
    desc = {}
    excess_desc = None
    for name, d in panels.items():
        d = d[(d['TradingDate'] >= '2026-01-01') & (d['TradingDate'] <= '2026-06-30')]
        d = d.dropna(subset=['sent_lag', 'excess'])
        s = d['sent_lag']
        desc[name] = {
            'n': int(len(s)),
            'mean': float(s.mean()),
            'median': float(s.median()),
            'std': float(s.std()),
            'min': float(s.min()),
            'max': float(s.max()),
            'skew': float(s.skew()),
            'kurt': float(s.kurtosis()),
        }
        corr_rows[name] = d['sent_lag'].to_numpy()
        if excess_desc is None:
            e = d['excess']
            excess_desc = {
                'n': int(len(e)), 'mean': float(e.mean()), 'median': float(e.median()), 'std': float(e.std()),
                'min': float(e.min()), 'max': float(e.max()),
                'skew': float(e.skew()), 'kurt': float(e.kurtosis()),
            }

    # 三方法相关系数（按共同日期对齐）
    corr_df = pd.DataFrame(corr_rows)
    corr = corr_df.corr().round(4)
    result['descriptive'] = {
        'sentiment': desc,
        'excess': excess_desc,
        'correlation': corr.to_dict(),
    }

    # ============ 四因子回归 ============
    def run_window(start, end, methods):
        win = {}
        for name in methods:
            d = panels[name]
            d = d[(d['TradingDate'] >= start) & (d['TradingDate'] <= end)]
            d = d.dropna(subset=['excess', 'RiskPremium1', 'SMB1', 'HML1', 'UMD1', 'sent_lag'])
            y = d['excess'].to_numpy()
            X4 = d[['RiskPremium1', 'SMB1', 'HML1', 'UMD1']].to_numpy()
            X5 = d[['RiskPremium1', 'SMB1', 'HML1', 'UMD1', 'sent_lag']].to_numpy()
            m4, m5 = reg(y, X4, X5)
            n = len(y)
            # UMD 唯一值数（诊断月频填充是否退化）
            umd_uniq = int(d['UMD1'].nunique())
            win[name] = {
                'n': n,
                'umd_unique': umd_uniq,
                'base': {
                    'alpha': round(float(m4.params[0]), 6), 'alpha_p': round(float(m4.pvalues[0]), 4),
                    'mkt': round(float(m4.params[1]), 4), 'mkt_p': round(float(m4.pvalues[1]), 4),
                    'smb': round(float(m4.params[2]), 4), 'smb_p': round(float(m4.pvalues[2]), 4),
                    'hml': round(float(m4.params[3]), 4), 'hml_p': round(float(m4.pvalues[3]), 4),
                    'umd': round(float(m4.params[4]), 4), 'umd_p': round(float(m4.pvalues[4]), 4),
                    'r2': round(float(m4.rsquared), 4),
                },
                'ext': {
                    'alpha': round(float(m5.params[0]), 6), 'alpha_p': round(float(m5.pvalues[0]), 4),
                    'mkt': round(float(m5.params[1]), 4), 'mkt_p': round(float(m5.pvalues[1]), 4),
                    'smb': round(float(m5.params[2]), 4), 'smb_p': round(float(m5.pvalues[2]), 4),
                    'hml': round(float(m5.params[3]), 4), 'hml_p': round(float(m5.pvalues[3]), 4),
                    'umd': round(float(m5.params[4]), 4), 'umd_p': round(float(m5.pvalues[4]), 4),
                    'sent': round(float(m5.params[5]), 6), 'sent_t': round(float(m5.tvalues[5]), 3),
                    'sent_p': round(float(m5.pvalues[5]), 4),
                    'r2': round(float(m5.rsquared), 4),
                    'dr2': round(float(m5.rsquared - m4.rsquared), 6),
                },
            }
        return win

    result['regression']['H1_2026'] = run_window('2026-01-01', '2026-06-30', ['dictionary', 'finbert', 'deepseek'])
    result['regression']['full_2021_2026'] = run_window('2021-01-01', '2026-10-31', ['dictionary', 'finbert'])

    out_path = os.path.join(os.path.dirname(__file__), 'add_content_results.json')
    with open(out_path, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    print('\n已保存:', out_path)

if __name__ == '__main__':
    main()
