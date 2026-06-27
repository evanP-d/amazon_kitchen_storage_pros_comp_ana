# Amazon Kitchen Storage — Competitive Intelligence

Negative-review NLP analysis of 3 best-selling kitchen storage products. Extracts competitor weaknesses, quantifies pain points across 8 categories, and generates actionable product development recommendations. Data is deliberately filtered to 1–2 star reviews to isolate failure modes.

## What's Inside

- **147 negative reviews** across 3 stackable plastic drawer products (2 brands, 3 SKUs)
- **8-category pain taxonomy** — Design, Materials, Size, Fit, Stability, Returns, Pricing, Installation
- **Dual NLP sentiment scoring** — VADER + TextBlob cross-validation
- **LDA topic modeling** — unsupervised discovery of complaint themes
- **Competitiveness scoring** — weighted composite index (Stars + Sentiment + Pain Density)
- **Brand-level competitive insight** — distinguishing brand-level vs. listing-level failure modes
- **P0–P2 development roadmap** — prioritized product improvement actions

## Deliverables

| File | Description |
|------|-------------|
| `main.ipynb` | Interactive analysis notebook (30 cells, 6 sections) |
| `generate_report.py` | One-click DOCX + PDF report generator |
| `Amazon_Kitchen_Storage_CI_Report_EN.docx/pdf` | English report (Word + PDF) |
| `Amazon_Kitchen_Storage_CI_Report_CN.docx/pdf` | Chinese report (Word + PDF) |

## Project Structure

```
├── main.ipynb                           # Analysis notebook
├── generate_report.py                   # Report automation script
├── data/
│   ├── product_A_reviews.xlsx           # (git-ignored)
│   ├── product_B_reviews.xlsx           # (git-ignored)
│   └── product_C_reviews.xlsx           # (git-ignored)
├── output/                              # Charts exported from notebook
├── Amazon_Kitchen_Storage_CI_Report_*   # Generated reports
└── SESSION_SUMMARY.md                   # Project session log
```

## Quick Start

### Requirements
- Python 3.9+
- Dependencies: `pandas`, `numpy`, `matplotlib`, `seaborn`, `nltk`, `vaderSentiment`, `textblob`, `langdetect`, `deep-translator`, `scikit-learn`, `wordcloud`, `python-docx`, `pywin32`

```bash
pip install pandas numpy matplotlib seaborn nltk vaderSentiment textblob \
    langdetect deep-translator scikit-learn wordcloud python-docx pywin32
```

### NLTK Data
```python
import nltk
nltk.download('punkt_tab')
nltk.download('stopwords')
nltk.download('vader_lexicon')
```

### Run

**Interactive exploration** — open `main.ipynb` in Jupyter, run cells sequentially.

**Automated reports** — generates 4 files (EN/CN × Word/PDF):

```bash
python generate_report.py
```

## Analysis Pipeline

```
Raw Excel → Clean (emoji strip, quote normalize) → Language detect + Translate
→ Tokenize + Stem + Stopword removal → VADER/TextBlob sentiment
→ TF-IDF + N-gram + LDA → Pain taxonomy matching → Competitiveness scoring
→ DOCX + PDF report generation
```

## Key Findings

| Pain Category | Product A | Product B | Product C | Total |
|---------------|-----------|-----------|-----------|-------|
| Poor Design | 65 | 31 | 37 | 133 |
| Poor Material Quality | 24 | 39 | 32 | 95 |
| Size Too Small | 15 | 25 | 16 | 56 |
| Does Not Fit | 16 | 23 | 14 | 53 |
| Poor Stability | 26 | 1 | 6 | 33 |
| Return Issue | 10 | 16 | 6 | 32 |
| Overpriced | 11 | 8 | 7 | 26 |
| Difficult Installation | 0 | 1 | 3 | 4 |

Brand-level insight: Products B and C (same brand) show divergent pain profiles despite identical materials and design — the smaller pack-size listing draws significantly more size-related complaints, suggesting listing-level photography and positioning issues rather than product-level defects.

## Tech Stack

`Python 3.11` · `NLTK` · `VADER` · `TextBlob` · `scikit-learn` · `matplotlib` · `seaborn` · `WordCloud` · `python-docx` · `pywin32` (Word-to-PDF)

## Adapting to Your Own Project

1. Replace `data/product_*.xlsx` files with your own review data
2. Update `PRODUCT_MAP` and `PRODUCT_NAMES` in `generate_report.py`
3. Adjust `PAIN_POINTS` keyword dictionary to your product category (use the TF-IDF output as a guide)
4. Run `python generate_report.py`

## Note

Product and brand names in this repository are anonymized. The original data source is publicly available Amazon customer reviews.
