# -*- coding: utf-8 -*-
"""生成四份"打分相关脚本逐段通俗讲解"Word 文档到桌面。"""
import os
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

DESKTOP = os.path.join(os.path.expanduser('~'), 'Desktop')


def set_font(run, size=10.5, bold=False, mono=False, color=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = 'Consolas' if mono else '微软雅黑'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑' if not mono else '宋体')
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_font(r, size=16, bold=True, color=(0x1F, 0x3B, 0x73))
    p.space_after = Pt(4)


def add_subtitle(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_font(r, size=11, bold=False, color=(0x55, 0x55, 0x55))
    p.space_after = Pt(12)


def add_h1(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    set_font(r, size=13, bold=True, color=(0x1F, 0x3B, 0x73))
    p.space_before = Pt(12)
    p.space_after = Pt(6)


def add_h2(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    set_font(r, size=11, bold=True, color=(0x2E, 0x5B, 0x9E))
    p.space_before = Pt(8)
    p.space_after = Pt(4)


def add_code(doc, code):
    for line in code.split('\n'):
        p = doc.add_paragraph()
        r = p.add_run(line if line else ' ')
        set_font(r, size=9, mono=True, color=(0x33, 0x33, 0x33))
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.left_indent = Pt(12)


def add_text(doc, text, indent=0):
    p = doc.add_paragraph()
    r = p.add_run(text)
    set_font(r, size=10.5, color=(0x22, 0x22, 0x22))
    p.paragraph_format.left_indent = Pt(indent)
    p.paragraph_format.space_after = Pt(4)


def add_bullet(doc, text):
    p = doc.add_paragraph()
    r = p.add_run('• ' + text)
    set_font(r, size=10.5, color=(0x22, 0x22, 0x22))
    p.paragraph_format.left_indent = Pt(16)
    p.paragraph_format.space_after = Pt(2)


def build_doc(title, subtitle, blocks):
    doc = Document()
    add_title(doc, title)
    add_subtitle(doc, subtitle)
    for b in blocks:
        kind = b[0]
        if kind == 'h1':
            add_h1(doc, b[1])
        elif kind == 'h2':
            add_h2(doc, b[1])
        elif kind == 'code':
            add_code(doc, b[1])
        elif kind == 'text':
            add_text(doc, b[1])
        elif kind == 'bullet':
            add_bullet(doc, b[1])
    return doc


# ============================================================
# 文档 1：sample_compare.py
# ============================================================
doc1 = build_doc(
    'sample_compare.py 逐段讲解',
    '随机抽样 + 三方法打分对比表生成脚本',
    [
        ('h1', '一、这个脚本是干什么的'),
        ('text', '它干两件事（用 --step 参数切换）：'),
        ('bullet', '① 抽样：从 104 万条新闻里随机抽出 100 条，存成"待 DeepSeek 打分"的清单文件；'),
        ('bullet', '② 合并：把词典法、FinBERT、DeepSeek 三种分数拼成一张对照表，导出到桌面 Excel/CSV，并算三者方向一致性。'),
        ('text', '它本身不打分，只是"抽样 + 合并"的中间环节。'),

        ('h1', '二、逐段讲解'),

        ('h2', '第 1 块：文件头（第 1-23 行）'),
        ('text', '开头一大段三个引号包起来的文字是"文档注释"，程序不会执行它，纯粹是写给看代码的人的操作说明。它讲了三阶段用法和依赖。'),

        ('h2', '第 2 块：导入工具 + 设定常量（第 24-37 行）'),
        ('code', "import os, json, glob, random, argparse\nimport pandas as pd\n\nDICT_DIR = r'D:\\mth301情绪打分_词典法'   # 词典法打分结果目录\nFIN_DIR  = r'D:\\mth301情绪打分_模型'     # FinBERT 打分结果目录\nTMP_DIR  = r'D:\\mth301情绪因子'           # 中间文件目录\nSEED = 42                                 # 固定随机种子\nCONTENT_MAX = 120                         # 导出时正文截断字数"),
        ('bullet', 'import：把别人写好的工具搬进来用，省得自己造轮子。random 负责抽样，pandas 负责表格，glob 负责按通配符找文件。'),
        ('bullet', '常量（全大写变量名）是"固定不变的设置"，集中写在开头方便统一改。'),
        ('bullet', 'SEED=42 就是你之前问的随机种子，用来锁定随机序列。'),

        ('h2', '第 3 块：load_scored() 加载打分结果（第 40-53 行）'),
        ('code', "def load_scored(method):\n    d = {}\n    in_dir = DICT_DIR if method == 'dict' else FIN_DIR\n    for f in glob.glob(os.path.join(in_dir, 'news_*.jsonl')):\n        with open(f, encoding='utf-8') as fh:\n            for line in fh:\n                o = json.loads(line)\n                key = f\"{o.get('datetime','')}|{o.get('title','')}|{o.get('content','')[:200]}\"\n                d[key] = o\n    return d"),
        ('text', '作用：把某一套打分结果（词典法或 FinBERT）读进内存，装进一个"字典"。'),
        ('bullet', 'in_dir = ... if method == "dict" else ...：传 "dict" 就读词典法目录，否则读 FinBERT 目录，一个函数伺候两套数据。'),
        ('bullet', 'glob.glob("news_*.jsonl")：找出该目录下所有 news_ 开头的月份文件。'),
        ('bullet', '关键：key 用"日期|标题|内容前200字"拼成唯一身份证，这样词典法和 FinBERT 两套不同字段的文件，才能把"同一条新闻"的两种分数对号入座。'),

        ('h2', '第 4 块：sample_step() 抽样（第 56-88 行）'),
        ('code', "def sample_step(n):\n    dct = load_scored('dict')      # 读词典法\n    fin = load_scored('fin')       # 读 FinBERT\n    keys = [k for k in dct if k in fin]   # 两方法交集\n\n    random.seed(SEED)              # 锁种子\n    sampled = random.sample(keys, n)      # 随机抽 n 条\n\n    for k in sampled:\n        o = dict(dct[k])           # 词典法记录\n        f = fin[k]                 # FinBERT 记录\n        o['sentiment_label'] = f.get('sentiment_label')  # 把 FinBERT 的5个字段\n        o['sentiment_score'] = f.get('sentiment_score')  # 复制到同一条记录上\n        ...\n        rows.append(o)\n\n    # 写入 D:\\mth301情绪因子\\抽样100条_待deepseek打分.jsonl"),
        ('bullet', 'keys = [k for k in dct if k in fin]：只保留两套数据里都存在的新闻（理论上完全一致，因为同源）。'),
        ('bullet', 'random.seed(SEED) + random.sample(keys, n)：这就是你前面问的"随机抽 100 条"的两行核心——先锁种子，再随机不重复地抽。'),
        ('bullet', 'for k in sampled 这段：把抽中的每条新闻，从 FinBERT 记录里拿 5 个字段（label/score/p_pos/p_neg/p_neu）复制粘贴到词典法记录上，让一条记录同时有两套分数。'),
        ('bullet', '最后把合并好的 100 条逐行写成 jsonl，存成"待 deepseek 打分"清单。'),

        ('h2', '第 5 块：merge_step() 合并导出（第 91-157 行）'),
        ('text', '这是最长的一块，分三小步：'),
        ('text', '① 读 DeepSeek 打分结果（第 91-105 行）：先检查"已 deepseek 打分"文件存不存在，不存在就打印提示并 return（停下）；存在就逐行读进 rows 列表。'),
        ('code', "data = []\nfor i, o in enumerate(rows, 1):\n    data.append({\n        '序号': i,\n        '日期': (o.get('datetime') or '')[:10],\n        '标题': (o.get('title') or '')[:60],\n        '词典法得分(-1~1)': o.get('dict_sentiment'),\n        'FinBERT得分(-1~1)': o.get('sentiment_score'),\n        'DeepSeek得分(-1~1)': o.get('deepseek_score'),\n        ...\n    })\ndf = pd.DataFrame(data)"),
        ('text', '② 组装表格（第 107-127 行）：enumerate(rows,1) 一边循环一边从 1 编号；对每条新闻挑出 15 个字段塞进一个字典（一个字典=表格一行）；pd.DataFrame(data) 把这些字典转成表格对象。'),
        ('code', "df.to_excel(xlsx_path, index=False)   # 存 Excel 到桌面\ndf.to_csv(csv_path, index=False, encoding='utf-8-sig')  # 再存一份 CSV\n\ndef sign(x):\n    if x > 0.05: return '+'\n    if x < -0.05: return '-'\n    return '0'\n\nagree = (df['_d'] == df['_f']).mean()   # 两列符号一致的比例"),
        ('text', '③ 导出 + 一致性统计（第 129-157 行）：'),
        ('bullet', 'to_excel / to_csv：把表格存成 Excel 和 CSV 放桌面；utf-8-sig 是为了让 Excel 打开中文不乱码；index=False 是不把行号写进去。'),
        ('bullet', 'sign()：把连续分数转成方向符号——>0.05 记"+"（正面）、<−0.05 记"-"（负面）、其余记"0"（中性）。'),
        ('bullet', '(df["_d"] == df["_f"]).mean()：两列符号一致的比例，就是打印出来的"词典法 vs FinBERT 一致性 50%"这些数字的来源。'),

        ('h2', '第 6 块：main() 入口（第 160-173 行）'),
        ('code', "ap.add_argument('--step', default='sample', choices=['sample','merge'])\nap.add_argument('--n', type=int, default=100)\n\nif args.step == 'sample':\n    sample_step(args.n)\nelse:\n    merge_step(args.n)"),
        ('bullet', 'argparse 负责读你敲的命令（--step、--n）。'),
        ('bullet', 'if args.step == "sample"：传 sample 就跑抽样，传 merge 就跑合并，一个脚本干两件事。'),
        ('bullet', 'if __name__ == "__main__"：Python 固定写法，表示"直接运行这个文件时才执行 main()"，被别的脚本 import 时不自动跑。'),

        ('h1', '三、一句话总结'),
        ('text', '读两套打分结果 → 按"日期|标题|内容"对号入座 → 随机 seed=42 抽 100 条 → 合并三方法对照表导出桌面 + 算一致性。整份脚本就是一个"抽样 + 合并"的两段式流水线。'),
    ],
)

# ============================================================
# 文档 2：sentiment_dict_score.py
# ============================================================
doc2 = build_doc(
    'sentiment_dict_score.py 逐段讲解',
    'CFSD 词典法情绪打分脚本（稳健性检验用）',
    [
        ('h1', '一、这个脚本是干什么的'),
        ('text', '用姜富伟等(2021)的 CFSD 中文金融情感词典，对每条科技新闻做"jieba 分词 → 查词典数正负词 → 套公式"打分。'),
        ('text', '打分公式：(积极词数 − 消极词数) / (积极词数 + 消极词数)，结果落在 [−1, +1]。'),

        ('h1', '二、逐段讲解'),

        ('h2', '第 1 块：文件头（第 1-15 行）'),
        ('text', '文档注释说明输入目录（D:\\mth301科技新闻筛选）、输出目录（D:\\mth301情绪打分_词典法），以及依赖 jieba、pandas、openpyxl。输出写独立目录，不碰上游数据。'),

        ('h2', '第 2 块：导入 + 路径常量（第 16-26 行）'),
        ('code', "import jieba\nimport pandas as pd\n\nDICT_PATH = r'...\\cfsd_dictionary.xlsx'   # CFSD 词典文件\nIN_DIR  = r'D:\\mth301科技新闻筛选'        # 输入\nOUT_DIR = r'D:\\mth301情绪打分_词典法'      # 输出"),
        ('bullet', 'jieba：中文分词库；pandas：读 Excel 词典。'),
        ('bullet', 'DICT_PATH 指向 cfsd_dictionary.xlsx，就是姜富伟(2021)的 CFSD 词典。'),

        ('h2', '第 3 块：load_dict() 加载词典（第 29-42 行）'),
        ('code', "def load_dict(path):\n    dfs = pd.read_excel(path, sheet_name=None)   # 读所有 sheet\n    pos = set(); neg = set()\n    if 'positive' in dfs:\n        pos = set(dfs['positive'].iloc[:, 0].dropna().astype(str).str.strip())\n        pos.discard('Positive Word')   # 去掉表头文字\n        pos.discard('')\n    if 'negative' in dfs:\n        neg = set(dfs['negative'].iloc[:, 0].dropna().astype(str).str.strip())\n        neg.discard('Negative Word')\n    return pos, neg"),
        ('bullet', 'sheet_name=None：读 Excel 的所有 sheet（positive 积极词表、negative 消极词表）。'),
        ('bullet', 'iloc[:, 0]：取第一列（词本身）；dropna 去空；astype(str).str.strip() 去首尾空格；set() 转集合去重。'),
        ('bullet', 'discard("Positive Word")：把 Excel 的表头文字删掉，否则这几个英文会被误当成积极词。'),
        ('text', '最后得到两个集合：pos_words（积极词集合）、neg_words（消极词集合）。'),

        ('h2', '第 4 块：score() 打分核心（第 45-57 行）—— 整个方法的心脏'),
        ('code', "def score(text, pos_words, neg_words):\n    words = jieba.lcut(text)          # ① 分词\n    p = 0; n = 0\n    for w in words:                   # ② 逐词查集合\n        if w in pos_words: p += 1\n        elif w in neg_words: n += 1\n    if p + n == 0:                    # ③ 没命中任何情感词\n        return 0.0, p, n              #    记 0（中性）\n    return round((p - n) / (p + n), 6), p, n   # ④ 套公式"),
        ('bullet', 'jieba.lcut(text)：把整条新闻切成词列表（中文没空格，必须分词才能查词典）。'),
        ('bullet', 'for w in words：循环每个词，在积极集合里 p+1，在消极集合里 n+1，都不在就跳过。'),
        ('bullet', 'p+n==0：一条新闻一个情感词都没命中，返回 0（中性）。'),
        ('bullet', '(p−n)/(p+n)：得分公式，落在 [−1,+1]；round(...,6) 保留 6 位小数。'),

        ('h2', '第 5 块：main() 批量处理（第 60-90 行）'),
        ('code', "pos_words, neg_words = load_dict(DICT_PATH)\nfiles = sorted(glob.glob(os.path.join(IN_DIR, 'news_*.jsonl')))\n\nfor i, f in enumerate(files, 1):\n    with open(f, encoding='utf-8') as fin, open(out, 'w', encoding='utf-8') as fout:\n        for line in fin:\n            o = json.loads(line)\n            text = (o.get('title') or '') + '\\n' + (o.get('content') or '')  # 标题+正文\n            s, p, n = score(text, pos_words, neg_words)\n            o['dict_sentiment'] = s   # 写回：得分\n            o['dict_pos'] = p         # 写回：积极词数\n            o['dict_neg'] = n         # 写回：消极词数\n            fout.write(json.dumps(o, ensure_ascii=False) + '\\n')"),
        ('bullet', 'sorted(glob.glob(...))：按月份顺序处理所有新闻文件。'),
        ('bullet', 'text = 标题 + "\\n" + 正文：把标题和正文拼成一段文本再打分。'),
        ('bullet', '写回三个字段 dict_sentiment / dict_pos / dict_neg 到原记录上，输出到独立目录，不碰上游数据。'),

        ('h1', '三、一句话总结'),
        ('text', '读词典 → jieba 分词 → 逐词数正负 → 套公式 (P−N)/(P+N)。得分是纯算术算出来的，零随机，100% 可复现。'),
    ],
)

# ============================================================
# 文档 3：sentiment_model_score.py
# ============================================================
doc3 = build_doc(
    'sentiment_model_score.py 逐段讲解',
    'FinBERT 中文金融情感模型打分脚本（主方法）',
    [
        ('h1', '一、这个脚本是干什么的'),
        ('text', '用 bardsai/finance-sentiment-zh-base（一个约 1 亿参数的中文金融 BERT 分类模型，不是 LLM）对科技新闻打分。'),
        ('text', '打分公式：正面概率 − 负面概率 = P(positive) − P(negative)，落在 [−1, +1]。每条新闻输出标签、连续得分、三类概率。'),

        ('h1', '二、逐段讲解'),

        ('h2', '第 1 块：文件头（第 1-17 行）'),
        ('text', '文档注释说明：模型名、打分公式、输出字段、断点续传、依赖 torch/transformers。'),

        ('h2', '第 2 块：导入 + 常量（第 18-31 行）'),
        ('code', "MODEL_NAME = 'bardsai/finance-sentiment-zh-base'\nBATCH_SIZE = 128     # 一次喂 128 条\nMAX_LEN = 256        # 文本截断长度\n\nimport torch\nfrom transformers import AutoTokenizer, AutoModelForSequenceClassification"),
        ('bullet', 'BATCH_SIZE=128：一次喂 128 条，比一条条打快几十倍。'),
        ('bullet', 'MAX_LEN=256：中文快讯很短，256 够用，超长截断。'),
        ('bullet', 'torch：深度学习框架；transformers：HuggingFace 的模型库。'),

        ('h2', '第 3 块：get_sentiment_ids() 确定正负下标（第 34-57 行）'),
        ('code', "def get_sentiment_ids(model):\n    label2id = dict(model.config.label2id)\n    pos_id = neg_id = None\n    for label, idx in label2id.items():\n        low = str(label).lower()\n        if 'pos' in low and pos_id is None: pos_id = idx\n        elif 'neg' in low and neg_id is None: neg_id = idx\n    if pos_id is None or neg_id is None:\n        pos_id, neg_id = 2, 0   # 兜底：0=negative, 2=positive\n    return pos_id, neg_id, id2label"),
        ('bullet', '作用：动态找到"正面"和"负面"两个类别在模型输出里的位置。'),
        ('bullet', '为什么要动态找？因为不同模型的 label2id 顺序可能不一样（有的 0=neg/2=pos，有的反过来），写死会出错，所以按标签名里的 pos/neg 关键字去匹配。'),
        ('bullet', '最后兜底：匹配不到就约定 0=negative、2=positive。'),

        ('h2', '第 4 块：main() 加载模型 + 关随机（第 60-70 行）'),
        ('code', "device = 'cuda' if torch.cuda.is_available() else 'cpu'\ntokenizer = AutoTokenizer.from_pretrained(MODEL_NAME)\nmodel = AutoModelForSequenceClassification.from_pretrained(MODEL_NAME)\nmodel.eval().to(device)      # 关闭 dropout，进推理模式"),
        ('bullet', 'device：有 GPU 用 cuda，没有用 cpu（你之前跑就是 GPU）。'),
        ('bullet', 'tokenizer：把文字切成模型能吃的 token；model：分类器本体。'),
        ('bullet', 'model.eval()：关闭 dropout（随机丢弃神经元），保证结果确定可复现。这是"FinBERT 可复现"的关键。'),

        ('h2', '第 5 块：批量打分（第 86-123 行）—— 心脏'),
        ('code', "for s in range(0, len(records), BATCH_SIZE):\n    chunk = records[s:s + BATCH_SIZE]\n    texts = [t for _, t in chunk]\n    enc = tokenizer(texts, return_tensors='pt', padding=True,\n                    truncation=True, max_length=MAX_LEN)   # ① 文本→token\n    enc = {k: v.to(device) for k, v in enc.items()}       # 搬到 GPU\n    with torch.no_grad():                                  # ② 不计算梯度\n        logits = model(**enc).logits                       # ③ 前向，出三类原始分\n        probs = torch.softmax(logits, dim=-1).cpu().numpy()# ④ softmax 转概率\n\n    for (o, _), p in zip(chunk, probs):\n        score = float(p[pos_id] - p[neg_id])               # ⑤ 正概率−负概率\n        label_id = int(p.argmax())                         # ⑥ 概率最大的类=标签"),
        ('bullet', 'tokenizer(...)：把文本编码成 token，padding=True 补齐、truncation=True 超长截断到 256。'),
        ('bullet', 'with torch.no_grad()：不计算梯度，纯前向推理，进一步保证确定性和速度。'),
        ('bullet', 'logits：模型输出的原始分数（未归一化）；softmax 把它变成三个加起来等于 1 的概率。'),
        ('bullet', 'score = p[pos_id] − p[neg_id]：正面概率减负面概率，得到连续分 [−1,+1]。'),
        ('bullet', 'argmax：取概率最大的类作为 sentiment_label。'),

        ('h2', '第 6 块：写回字段 + 断点续传'),
        ('code', "o['sentiment_label'] = str(id2label.get(label_id, label_id))\no['sentiment_score'] = round(score, 6)\no['p_pos'] = round(float(p[pos_id]), 6)\no['p_neg'] = round(float(p[neg_id]), 6)\no['p_neu'] = round(float(1 - p[pos_id] - p[neg_id]), 6)   # 中性=1−正−负\n\nif os.path.exists(out):   # 断点续传\n    continue              # 已完成的月份文件跳过"),
        ('bullet', '每条新闻追加 5 个字段：标签、得分、三个概率。其中 p_neu = 1 − p_pos − p_neg。'),
        ('bullet', '断点续传：已输出完成的月份文件直接跳过，中断重跑只处理没跑完的。'),

        ('h1', '三、一句话总结'),
        ('text', '加载模型（eval 关随机）→ 批量编码成 token → softmax 出三类概率 → 正概率减负概率得到连续分。因 eval + no_grad 关死了随机性，结果确定可复现。'),
    ],
)

# ============================================================
# 文档 4：sentiment_deepseek_score.py
# ============================================================
doc4 = build_doc(
    'sentiment_deepseek_score.py 逐段讲解',
    'DeepSeek 大语言模型情绪打分脚本（第三套方法）',
    [
        ('h1', '一、这个脚本是干什么的'),
        ('text', '调 DeepSeek API（deepseek-chat，OpenAI 兼容接口）对科技新闻逐条打分。输出字段与词典法/FinBERT 对齐（label/score/reason），方便三方法横向对比。'),
        ('text', '关键特性：断点续传、多线程并发、失败重试、稳健解析（模型偶发输出非标准 JSON 时用正则兜底）。'),

        ('h1', '二、逐段讲解'),

        ('h2', '第 1 块：文件头 + 导入 + 常量（第 1-47 行）'),
        ('code', "API_URL = 'https://api.deepseek.com/chat/completions'\nMODEL = 'deepseek-chat'\nMAX_WORKERS = 16     # 并发线程数\nMAX_RETRY = 3        # 每条最大重试次数\nMAX_LEN = 1500       # 内容截断长度\n\nfrom concurrent.futures import ThreadPoolExecutor, as_completed\nimport requests"),
        ('bullet', 'API_URL：DeepSeek 的 OpenAI 兼容接口地址。'),
        ('bullet', 'MAX_WORKERS=16：16 个线程同时打分，速度快；MAX_RETRY=3：失败最多重试 3 次。'),
        ('bullet', 'ThreadPoolExecutor：多线程并发工具；requests：发 HTTP 请求。'),

        ('h2', '第 2 块：SYSTEM_PROMPT 提示词（第 49-69 行）—— 最关键'),
        ('text', '这是你之前问的"提示词"，就是这段系统提示，包含四部分：'),
        ('bullet', '① 角色设定："你是中文金融新闻情绪分析专家"。'),
        ('bullet', '② 情绪主体："优先判断被报道的具体公司/标的"。'),
        ('bullet', '③ 中性标准："只有纯事实陈述才判 neutral，只要有任何方向倾向就给非零 score"。'),
        ('bullet', '④ 分数锚点：+0.8~+1.0 重大利好、+0.4~+0.7 明显利好、+0.1~+0.3 轻微利好、0 中性、负面对称。'),
        ('text', '最后要求"只输出一个 JSON 对象"，并给了一个示例，把规则钉死。这是全量打分分数可比的保证。'),

        ('h2', '第 3 块：parse_response() 解析输出（第 72-97 行）'),
        ('code', "def parse_response(text):\n    try:\n        o = json.loads(text)      # 优先整体解析\n        return _norm(o)\n    except Exception:\n        pass\n    m = re.search(r'\\{.*?\\}', text, re.S)   # 再截取第一个 {...}\n    if m:\n        try:\n            return _norm(json.loads(m.group(0)))\n        except Exception:\n            pass\n    # 正则兜底：单独抠 label / score / reason"),
        ('bullet', '三层容错：先整体解析 JSON；不行就截取第一个 {...} 块；再不行就用正则单独抠 label/score/reason。'),
        ('bullet', '为什么这么啰嗦？因为 LLM 偶发会多输出一两句废话或包裹代码块，要保证能稳定提取出分数。'),

        ('h2', '第 4 块：_norm() 规范化（第 100-109 行）'),
        ('code', "def _norm(o):\n    label = str(o.get('label', '')).lower()\n    if label not in ('positive','neutral','negative'):\n        label = 'neutral'\n    score = float(o.get('score', 0.0))\n    score = max(-1.0, min(1.0, score))   # 钳到 [-1,1]\n    return label, score, str(o.get('reason',''))[:60]"),
        ('bullet', '把 label 统一成小写三分类；score 钳到 [−1,1] 防越界；reason 截断到 60 字。'),
        ('bullet', '保证不管模型输出多乱，最终字段都规范统一。'),

        ('h2', '第 5 块：call_deepseek() 单条调用（第 112-144 行）'),
        ('code', "payload = {\n    'model': MODEL,\n    'messages': [\n        {'role': 'system', 'content': SYSTEM_PROMPT},\n        {'role': 'user', 'content': f'新闻标题：{title}\\n新闻内容：{content[:MAX_LEN]}'},\n    ],\n    'temperature': 0.0,     # 0=确定、可复现\n    'max_tokens': 128,\n}\nheaders = {'Authorization': f'Bearer {api_key}', 'Content-Type': 'application/json'}\nfor attempt in range(1, MAX_RETRY + 1):\n    r = requests.post(API_URL, headers=headers, json=payload, timeout=60)\n    ...\n    time.sleep(2 ** attempt)   # 指数退避 2s/4s/8s"),
        ('bullet', 'messages：system 放提示词，user 放"标题+内容"。'),
        ('bullet', 'temperature=0：最关键参数，让输出确定可复现（同样的新闻打多少次都一样）。'),
        ('bullet', 'max_tokens=128：限制输出长度（只够放一个 JSON），省成本又防啰嗦。'),
        ('bullet', '重试 + 指数退避：失败后等 2 秒、4 秒、8 秒再试，最多 3 次。'),

        ('h2', '第 6 块：score_file() 并发打分（第 147-193 行）'),
        ('code', "results = [None] * len(records)\ndef work(i):\n    return i, call_deepseek(api_key, records[i].get('title') or '', ...)\n\nwith ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:\n    futs = [ex.submit(work, i) for i in range(len(records))]\n    for fut in as_completed(futs):\n        i, parsed = fut.result()\n        results[i] = parsed       # 按原顺序放回\n\n# 写回：parsed 有值就写 label/score/reason，否则写 ERROR"),
        ('bullet', 'ThreadPoolExecutor：开 16 个线程并行调 API，比单线程快 10 倍以上。'),
        ('bullet', 'results[i] = parsed：用下标 i 把结果放回原位置，保证输出顺序和输入一致。'),
        ('bullet', '打分失败的（parsed=None）写 ERROR 标记，方便后续排查。'),

        ('h2', '第 7 块：main() 入口（第 196-231 行）'),
        ('code', "ap.add_argument('--api-key', default=os.environ.get('DEEPSEEK_API_KEY', ''))\nap.add_argument('--input', default='')\nap.add_argument('--output', default='')\n\nif not args.api_key:\n    sys.exit(1)   # 没 key 直接退出\n\nif args.input:    # 指定单文件就只打这个文件\n    score_file(args.api_key, args.input, args.output)\nelse:             # 否则遍历 IN_DIR 下全部月份文件（断点续传）"),
        ('bullet', '--api-key：支持命令行传或用环境变量 DEEPSEEK_API_KEY。'),
        ('bullet', '没 key 就 sys.exit(1) 直接退出，避免空跑。'),
        ('bullet', '指定 --input 就只打一个文件（比如抽样 100 条那个）；不指定就遍历全部月份文件，带断点续传。'),

        ('h1', '三、一句话总结'),
        ('text', '发 HTTP 请求到 DeepSeek API，把"标题+内容"喂给带锚点提示词的模型，temperature=0 保证确定，多线程并发 + 断点续传 + 正则兜底保证 104 万条能稳定跑完。'),
    ],
)

# 保存四个文档
docs = [
    ('代码讲解_抽样对比脚本sample_compare.docx', doc1),
    ('代码讲解_词典法打分.docx', doc2),
    ('代码讲解_FinBERT打分.docx', doc3),
    ('代码讲解_DeepSeek打分.docx', doc4),
]
for name, doc in docs:
    path = os.path.join(DESKTOP, name)
    doc.save(path)
    print(f'已生成: {path}')

print('全部完成，共 4 份文档。')
