# -*- coding: utf-8 -*-
"""生成 100 条新闻的人工打分表（不含任何已有方法分数，避免先入为主）。"""
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

SRC = r'D:\mth301情绪因子\抽样100条_已deepseek打分.jsonl'
DESKTOP = os.path.join(os.path.expanduser('~'), 'Desktop')
OUT = os.path.join(DESKTOP, '人工打分表_100条新闻.xlsx')

with open(SRC, encoding='utf-8') as f:
    rows = [json.loads(l) for l in f if l.strip()]

wb = Workbook()
ws = wb.active
ws.title = '人工打分'

# 表头
headers = ['序号', '日期', '标题', '内容', '人工打分(正面/中性/负面)']
header_fill = PatternFill('solid', fgColor='1F3B73')
header_font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
for c, h in enumerate(headers, 1):
    cell = ws.cell(row=1, column=c, value=h)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center')

# 数据
for i, r in enumerate(rows, 1):
    dt = (r.get('datetime') or '')[:10]
    title = r.get('title') or ''
    content = (r.get('content') or '').strip()
    ws.cell(row=i + 1, column=1, value=i)
    ws.cell(row=i + 1, column=2, value=dt)
    ws.cell(row=i + 1, column=3, value=title)
    ws.cell(row=i + 1, column=4, value=content)
    # 第 5 列留空，供用户填

# 样式：内容列自动换行，各列对齐
for row in ws.iter_rows(min_row=2, max_row=101, min_col=1, max_col=5):
    for cell in row:
        cell.font = Font(name='微软雅黑', size=10)
        if cell.column in (1, 2, 5):
            cell.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
        else:
            cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)

# 人工打分列下拉验证（正面/中性/负面）
dv = DataValidation(type='list', formula1='"正面,中性,负面"', allow_blank=True)
dv.error = '请选择：正面 / 中性 / 负面'
dv.errorTitle = '输入无效'
ws.add_data_validation(dv)
dv.add(f'E2:E101')

# 列宽
ws.column_dimensions['A'].width = 6
ws.column_dimensions['B'].width = 12
ws.column_dimensions['C'].width = 42
ws.column_dimensions['D'].width = 90
ws.column_dimensions['E'].width = 22

# 冻结首行
ws.freeze_panes = 'A2'

wb.save(OUT)
print(f'已生成人工打分表: {OUT}')
print(f'共 {len(rows)} 条新闻，请在第 E 列逐条选择 正面/中性/负面')
