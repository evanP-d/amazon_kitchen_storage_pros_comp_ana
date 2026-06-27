# 亚马逊厨房储物产品 — 竞品弱点情报分析

对亚马逊 3 款热销厨房储物产品进行负向评论 NLP 分析。提取竞品弱点，按 8 大痛点分类量化排名，输出产品开发优先级建议。数据刻意筛选 1–2 星差评，聚焦竞品失败模式。

## 项目内容

- **147 条差评**，覆盖 3 款透明塑料堆叠抽屉产品（2 个品牌，3 个 SKU）
- **8 维痛点分类体系** — 设计、材料、尺寸、匹配、稳定性、退货、价格、安装
- **双引擎情感分析** — VADER + TextBlob 交叉验证
- **LDA 主题建模** — 无监督发现抱怨主题
- **竞争力加权评分** — 评分 + 情感 + 痛点密度综合指标
- **品牌维度对比** — 区分品牌级缺陷 vs listing 级缺陷
- **P0–P2 产品开发路线图** — 优先级排序的改进建议

## 交付物

| 文件 | 说明 |
|------|------|
| `main.ipynb` | 交互式分析笔记本（30 个 cell，6 个章节） |
| `generate_report.py` | 一键生成 Word + PDF 报告 |
| `Amazon_Kitchen_Storage_CI_Report_EN.docx/pdf` | 英文报告（Word + PDF） |
| `Amazon_Kitchen_Storage_CI_Report_CN.docx/pdf` | 中文报告（Word + PDF） |

## 项目结构

```
├── main.ipynb                           # 分析笔记本
├── generate_report.py                   # 报告自动化脚本
├── data/
│   ├── product_A_reviews.xlsx           # （git 忽略）
│   ├── product_B_reviews.xlsx           # （git 忽略）
│   └── product_C_reviews.xlsx           # （git 忽略）
├── output/                              # 笔记本导出的图表
├── Amazon_Kitchen_Storage_CI_Report_*   # 生成的报告文件
└── SESSION_SUMMARY.md                   # 项目过程记录
```

## 快速开始

### 环境要求
- Python 3.9+
- 依赖库：`pandas`、`numpy`、`matplotlib`、`seaborn`、`nltk`、`vaderSentiment`、`textblob`、`langdetect`、`deep-translator`、`scikit-learn`、`wordcloud`、`python-docx`、`pywin32`

```bash
pip install pandas numpy matplotlib seaborn nltk vaderSentiment textblob \
    langdetect deep-translator scikit-learn wordcloud python-docx pywin32
```

### NLTK 数据下载
```python
import nltk
nltk.download('punkt_tab')
nltk.download('stopwords')
nltk.download('vader_lexicon')
```

### 运行

**交互式探索** — 在 Jupyter 中打开 `main.ipynb`，按顺序执行 cell。

**自动出报告** — 一次生成 4 个文件（中/英文 × Word/PDF）：

```bash
python generate_report.py
```

## 分析流程

```
原始 Excel → 清洗（去 emoji、统一引号）→ 语言检测 + 翻译
→ 分词 + 词干提取 + 去停用词 → VADER/TextBlob 情感分析
→ TF-IDF + N-gram + LDA → 痛点词典匹配 → 竞争力评分
→ DOCX/PDF 报告生成
```

## 核心发现

| 痛点分类 | Product A | Product B | Product C | 合计 |
|----------|-----------|-----------|-----------|------|
| 设计缺陷 | 65 | 31 | 37 | 133 |
| 材料质量差 | 24 | 39 | 32 | 95 |
| 尺寸太小 | 15 | 25 | 16 | 56 |
| 尺寸不匹配 | 16 | 23 | 14 | 53 |
| 稳定性差 | 26 | 1 | 6 | 33 |
| 退货问题 | 10 | 16 | 6 | 32 |
| 价格过高 | 11 | 8 | 7 | 26 |
| 安装困难 | 0 | 1 | 3 | 4 |

品牌维度洞察：Product B 和 Product C 同属一个品牌，材料和结构相同，但差评画像有显著差异——小包装 SKU 的尺寸投诉明显更多，指向 listing 级的尺寸预期管理问题而非产品级缺陷。

## 技术栈

`Python 3.11` · `NLTK` · `VADER` · `TextBlob` · `scikit-learn` · `matplotlib` · `seaborn` · `WordCloud` · `python-docx` · `pywin32`（Word 转 PDF）

## 迁移到你的项目

1. 用你自己的评论数据替换 `data/product_*.xlsx`
2. 修改 `generate_report.py` 中的 `PRODUCT_MAP` 和 `PRODUCT_NAMES`
3. 根据你的品类调整 `PAIN_POINTS` 痛点词典（用 TF-IDF 输出做参考）
4. 运行 `python generate_report.py`

## 说明

仓库中的产品和品牌名均已脱敏。原始数据来源为亚马逊公开用户评论。
