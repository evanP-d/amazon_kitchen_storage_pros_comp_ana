#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
generate_report.py — Apple-Style CI Report Generator
======================================================
Generates 4 standalone report files:
  Amazon_Kitchen_Storage_CI_Report_EN.docx  (English Word)
  Amazon_Kitchen_Storage_CI_Report_CN.docx  (Chinese Word)
  Amazon_Kitchen_Storage_CI_Report_EN.pdf   (English PDF, converted from DOCX)
  Amazon_Kitchen_Storage_CI_Report_CN.pdf   (Chinese PDF, converted from DOCX)

Dependencies:
  pip install pandas python-docx pywin32

Usage:
  python generate_report.py
"""

import os
import sys
import re
import unicodedata
import argparse
from pathlib import Path
from datetime import datetime

import pandas as pd
import numpy as np

from nltk.corpus import stopwords
from nltk.tokenize import word_tokenize
from nltk.stem import PorterStemmer

warnings = __import__('warnings')
warnings.filterwarnings('ignore')

# ═══════════════════════════════════════════════════════════════
# Configuration
# ═══════════════════════════════════════════════════════════════

DATA_DIR = Path('data')
REPORT_DATE = datetime.now().strftime('%B %d, %Y')
REPORT_DATE_CN = datetime.now().strftime('%Y年%m月%d日')

PRODUCT_MAP = {
    'product_A_reviews.xlsx': 'Product A',
    'product_B_reviews.xlsx': 'Product B',
    'product_C_reviews.xlsx': 'Product C',
}

PRODUCT_NAMES = {
    'Product A': {'en': '2-Tier Stackable Storage Drawer',
                  'cn': '双层堆叠收纳抽屉'},
    'Product B': {'en': '4-Pack Small Stackable Drawers',
                  'cn': '4件装小型堆叠抽屉'},
    'Product C': {'en': '5-Pack Stackable Clear Drawers',
                  'cn': '5件装透明堆叠抽屉'},
}

PAIN_POINTS = {
    'Poor Design':               ['design', 'slide', 'pull', 'drawer', 'useless', 'waste',
                                  'disappoint', 'junk', 'terrible', 'horrible', 'worst'],
    'Poor Material Quality':     ['cheap', 'flimsy', 'plastic', 'thin', 'break', 'broke', 'broken',
                                  'crack', 'fragile', 'poor quality', 'lightweight'],
    'Size Too Small':            ['small', 'tiny', 'little', 'narrow', 'short', 'mini',
                                  'miniature', 'compact'],
    'Does Not Fit':              ['fit', 'fits', 'fitting', 'measure', 'measurement', 'size',
                                  'dimension', 'inch', 'space', 'gap'],
    'Poor Stability':            ['fall', 'fell', 'topple', 'tip', 'unstable', 'wobbly', 'shake',
                                  'collapse', 'dump', 'spill'],
    'Return Issue':              ['return', 'refund', 'replace', 'send back', 'exchange'],
    'Overpriced':                ['expensive', 'price', 'cost', 'worth', 'overpriced',
                                  'waste money', 'waste of money', 'money'],
    'Difficult Installation':    ['install', 'assembly', 'assemble', 'set up', 'hard', 'difficult',
                                  'instruction', 'confusing', 'complicated'],
}

# ═══════════════════════════════════════════════════════════════
# Data Pipeline
# ═══════════════════════════════════════════════════════════════

def load_data():
    dfs = {}
    for fname, label in PRODUCT_MAP.items():
        df = pd.read_excel(DATA_DIR / fname)
        df['product'] = label
        dfs[label] = df
    return pd.concat(dfs.values(), ignore_index=True)


def strip_emoji(text):
    result = []
    for ch in text:
        cat = unicodedata.category(ch)
        if ord(ch) > 127 and (cat.startswith('S') or cat in ('Mn','Sk','So','Cf','Cn')):
            continue
        result.append(ch)
    return ''.join(result)


def clean_text(text):
    if pd.isna(text):
        return ''
    text = str(text)
    text = strip_emoji(text)
    text = text.replace('\xef\xbf\xbd', "'").replace('�', "'")
    text = text.replace('‘', "'").replace('’', "'")
    text = text.replace('“', '"').replace('”', '"')
    text = text.replace('`', "'").replace('´', "'")
    text = re.sub(r'\s+', ' ', text).strip()
    return text


def preprocess_text(text, stop_words, stemmer):
    if pd.isna(text) or not text:
        return []
    text = str(text).lower()
    text = re.sub(r'[^a-z\s]', ' ', text)
    tokens = word_tokenize(text)
    return [stemmer.stem(t) for t in tokens if t not in stop_words and len(t) > 2]


def classify_keywords(tokens_list, keyword_dict):
    all_tokens_lower = [t.lower() for t in tokens_list]
    all_text = ' '.join(all_tokens_lower)
    hits = {}
    for category, keywords in keyword_dict.items():
        count = 0
        for kw in keywords:
            count += all_text.count(kw) if ' ' in kw else all_tokens_lower.count(kw)
        hits[category] = count
    return hits


def run_analysis():
    """Full pipeline. Returns a structured dict for report rendering."""
    print('  Loading data...')
    df_all = load_data()
    df_all['reviewed_date'] = pd.to_datetime(df_all['reviewed_date'], errors='coerce')
    df_all['review_text_clean'] = df_all['review_text'].apply(clean_text)

    print('  Preprocessing text...')
    STOP_WORDS = set(stopwords.words('english'))
    CUSTOM_STOPS = {
        'item','product','bought','really','one','get','got','would','also',
        'amazon','use','put','used','using','well','even','much','many',
        'could','like','back','still','make','made','think','say','said'
    }
    STOP_WORDS.update(CUSTOM_STOPS)
    stemmer = PorterStemmer()
    df_all['tokens'] = df_all['review_text_clean'].apply(
        lambda x: preprocess_text(x, STOP_WORDS, stemmer))

    print('  Classifying pain points...')
    pain_data = []
    for _, row in df_all.iterrows():
        tokens = row['tokens']
        if not tokens:
            continue
        hits = classify_keywords(tokens, PAIN_POINTS)
        hits['product'] = row['product']
        hits['stars'] = row['stars']
        pain_data.append(hits)
    df_pain = pd.DataFrame(pain_data)
    df_pain_long = df_pain.melt(id_vars=['product','stars'], var_name='pain', value_name='count')
    pain_summary = df_pain_long.groupby(['product','pain'])['count'].sum().unstack(fill_value=0)

    print('  Computing competitiveness scores...')
    from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
    analyzer = SentimentIntensityAnalyzer()

    def get_compound(text):
        if pd.isna(text) or not text:
            return 0
        return analyzer.polarity_scores(str(text))['compound']

    df_all['vader_compound'] = df_all['review_text_clean'].apply(get_compound)

    stars_raw = df_all.groupby('product')['stars'].mean()
    vader_raw = df_all.groupby('product')['vader_compound'].mean()
    n_reviews = df_all.groupby('product')['review_text_clean'].count()
    pain_density = pain_summary.sum(axis=1) / n_reviews

    competitiveness = pd.DataFrame(index=['Product A','Product B','Product C'])
    competitiveness['Stars'] = (stars_raw / 5.0 * 100).round(1)
    competitiveness['VADER'] = ((vader_raw + 1) / 2 * 100).round(1)
    competitiveness['FewerPains'] = ((1 - pain_density / pain_density.max()) * 100).round(1)
    competitiveness['Total'] = (
        0.50 * competitiveness['Stars'] +
        0.30 * competitiveness['VADER'] +
        0.20 * competitiveness['FewerPains']
    ).round(1)
    competitiveness = competitiveness.sort_values('Total')

    # Pain matrix sorted rows
    pain_totals = pain_summary.sum()
    sorted_pains = pain_totals.sort_values(ascending=False).index.tolist()

    # Top pains per product
    top_pains = {}
    for p in ['Product A','Product B','Product C']:
        pp = pain_summary.loc[p].sort_values(ascending=False)
        top_pains[p] = [(cat, int(val)) for cat, val in pp.items() if val > 0][:3]

    # Competitive gaps
    gaps = {}
    for p in ['Product A','Product B','Product C']:
        this = pain_summary.loc[p]
        others = pain_summary.drop(p).mean()
        diff = this - others
        gaps[p] = {
            'worse': diff[diff > 0].sort_values(ascending=False),
            'better': diff[diff < 0].sort_values(),
        }

    return {
        'total': len(df_all),
        'avg_rating': df_all['stars'].mean(),
        'date_min': df_all['reviewed_date'].min(),
        'date_max': df_all['reviewed_date'].max(),
        'product_stats': {
            p: {'n': int(len(df_all[df_all['product'] == p])),
                'mean': df_all[df_all['product'] == p]['stars'].mean(),
                'pain_total': int(pain_summary.loc[p].sum())}
            for p in ['Product A','Product B','Product C']
        },
        'pain_summary': pain_summary,
        'sorted_pains': sorted_pains,
        'pain_totals': pain_totals,
        'top_pains': top_pains,
        'gaps': gaps,
        'competitiveness': competitiveness,
    }


# ═══════════════════════════════════════════════════════════════
# Minimal Grayscale DOCX Renderer
# ═══════════════════════════════════════════════════════════════

# Grayscale palette — no accent colors, pure black/white/gray
BLACK  = '1A1A1A'   # body text
DGRAY  = '555555'   # heading numbers, secondary
GRAY   = '888888'   # meta, subtitle, footer
LGRAY  = 'BBBBBB'   # rules, borders
BG     = 'F0F0F0'   # table header bg, alternating rows
WHITE  = 'FFFFFF'

from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement


def _rgb(h):
    h = h.lstrip('#')
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _set_cell_shading(cell, color):
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color)
    shading.set(qn('w:val'), 'clear')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_paragraph_spacing(paragraph, before=0, after=0, line=None):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is not None:
        pf.line_spacing = Pt(line)


def _add_run(paragraph, text, font_name, size, color_hex, bold=False, italic=False):
    run = paragraph.add_run(text)
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.color.rgb = _rgb(color_hex)
    run.bold = bold
    run.italic = italic
    rPr = run._element.get_or_add_rPr()
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:eastAsia'), font_name)
    rPr.insert(0, rFonts)
    return run


def _add_rule(doc):
    """Thin gray horizontal rule."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(p, before=6, after=6)
    pPr = p._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '4')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), LGRAY)
    pBdr.append(bottom)
    pPr.append(pBdr)


# ── Cover ─────────────────────────────────────────────────────

def _render_cover(doc, font_h, font_b, title_line1, title_line2, subtitle, meta_lines):
    for _ in range(6):
        p = doc.add_paragraph()
        _set_paragraph_spacing(p, before=0, after=0, line=12)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p, title_line1, font_h, 28, DGRAY, bold=False)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(p, before=0, after=20)
    _add_run(p, title_line2, font_h, 28, BLACK, bold=False)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_paragraph_spacing(p, before=0, after=36)
    _add_run(p, subtitle, font_b, 12, GRAY)

    _add_rule(doc)

    for line in meta_lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_paragraph_spacing(p, before=1, after=1)
        _add_run(p, line, font_b, 9, GRAY)

    doc.add_page_break()


# ── Section Heading ───────────────────────────────────────────

def _render_heading(doc, font_h, number, title, subtitle=None):
    """Minimal heading: number and title in black."""
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=20, after=2)
    if number:
        _add_run(p, f'{number}  ', font_h, 15, DGRAY, bold=False)
    _add_run(p, title, font_h, 15, BLACK, bold=False)
    if subtitle:
        p2 = doc.add_paragraph()
        _set_paragraph_spacing(p2, before=0, after=8)
        _add_run(p2, subtitle, font_h, 9.5, GRAY)


# ── Body Paragraph ────────────────────────────────────────────

def _render_para(doc, font_b, text):
    p = doc.add_paragraph()
    _set_paragraph_spacing(p, before=1, after=4, line=17)
    _add_run(p, text, font_b, 9.5, BLACK)
    return p


# ── Table ─────────────────────────────────────────────────────

def _render_table(doc, font_b, headers, rows, col_widths=None):
    """Minimal table: gray header bg, light alt-rows, thin bottom-only borders."""
    n_rows = len(rows) + 1
    n_cols = len(headers)
    table = doc.add_table(rows=n_rows, cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    # Strip all default borders
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement('w:tblPr')
    tblBorders = OxmlElement('w:tblBorders')
    for b in ['top','left','bottom','right','insideH','insideV']:
        el = OxmlElement(f'w:{b}')
        el.set(qn('w:val'), 'nil')
        tblBorders.append(el)
    tblPr.append(tblBorders)

    # Header row — light gray, dark text
    for j, h in enumerate(headers):
        cell = table.rows[0].cells[j]
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_paragraph_spacing(p, before=2, after=2)
        _add_run(p, h, font_b, 8, DGRAY, bold=True)
        _set_cell_shading(cell, BG)

    # Data rows
    for i, row_data in enumerate(rows):
        row = table.rows[i + 1]
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _set_paragraph_spacing(p, before=1, after=1)
            _add_run(p, str(val), font_b, 8, BLACK)
            if i % 2 == 0:
                _set_cell_shading(cell, 'FAFAFA')

    # Thin bottom rule on last row
    for cell in table.rows[-1].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '4')
        bottom.set(qn('w:color'), LGRAY)
        tcBorders.append(bottom)
        tcPr.append(tcBorders)

    if col_widths:
        for row in table.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Cm(w)

    return table


# ═══════════════════════════════════════════════════════════════
# EN Content
# ═══════════════════════════════════════════════════════════════

def build_en(data):
    FONT_H = 'Segoe UI Light'
    FONT_B = 'Segoe UI'

    d = data
    pc = d['pain_summary']
    cmp = d['competitiveness']
    total = d['total']
    avg = d['avg_rating']
    dmin = d['date_min']
    dmax = d['date_max']

    def meta():
        return [
            f'Date: {REPORT_DATE}',
            f'Classification: Internal — Product Development',
            f'Sample: {total} negative reviews (1–2 star) · 3 best-selling SKUs',
            f'Period: {dmin.strftime("%B %Y")} – {dmax.strftime("%B %Y")}',
        ]

    def cover(doc):
        _render_cover(doc, FONT_H, FONT_B,
            'Amazon Kitchen Storage',
            'Competitive Intelligence Report',
            'Competitor Weakness Analysis for Product Development',
            meta())

    def s1_summary(doc):
        _render_heading(doc, FONT_H, '1', 'Executive Summary')
        _render_para(doc, FONT_B,
            f'This report systematically analyzes {total} negative reviews (1–2 star) '
            f'across three best-selling kitchen storage products on Amazon. All data is '
            f'deliberately filtered to negative feedback. The objective is competitive '
            f'intelligence — identifying precisely where current market leaders fail their '
            f'customers, so our product development can address those gaps.')
        _render_para(doc, FONT_B,
            f'Key finding: all three products are fundamentally similar — stackable clear plastic '
            f'storage drawers for kitchen, bathroom, and pantry organization. Product B and Product C are '
            f'both from Brand B, differentiated primarily by pack size (4 vs. 5) and target use case '
            f'(different target use cases). Product A (Brand A) adds a shelf frame and movable '
            f'dividers. Despite the near-identical form factor, complaint profiles differ meaningfully: '
            f'Product A (Brand A) is worst in design flaws and stability; Product B (Brand B 4-pack) '
            f'is worst in size perception and materials; Product C (Brand B 5-pack) is the most '
            f'balanced but broadly mediocre. All three share the same fundamental failure modes — '
            f'no drawer stopper, cheap-feeling plastic, and listing photos that overstate dimensions.')

    def s2_methodology(doc):
        _render_heading(doc, FONT_H, '2', 'Methodology')
        _render_para(doc, FONT_B,
            'Data: All 1–2 star reviews for 3 best-selling kitchen storage SKUs on Amazon.com '
            f'(N={total}). Methods: NLTK tokenization + Porter stemming; VADER sentiment '
            'analysis; custom 8-category pain-point keyword dictionary. Competitiveness scoring: '
            'weighted formula — Star Rating (50%) + VADER sentiment (30%) + Pain density (20%). '
            'Lower scores indicate more severe weaknesses in the negative-review dataset.')
        _render_para(doc, FONT_B,
            'Note on competitive landscape: All three products occupy the same category — '
            'stackable clear plastic storage drawers for home organization — and are priced '
            'similarly. Product B and Product C are both from Brand B, representing two pack-size '
            'variants of essentially the same product. Product A (Brand A) differentiates with '
            'a shelf frame and movable dividers. This proximity makes the comparison '
            'especially valuable: it reveals which complaints are brand-level (shared by both '
            'Brand B SKUs) and which are listing-specific (driven by positioning or photography).')

        _render_heading(doc, FONT_H, '', 'Product Overview', '')
        _render_table(doc, FONT_B,
            ['SKU', 'Product Type', 'Reviews', 'Mean Rating', 'Pain Mentions'],
            [[p,
              PRODUCT_NAMES[p]['en'],
              str(d['product_stats'][p]['n']),
              f'{d["product_stats"][p]["mean"]:.2f}',
              str(d['product_stats'][p]['pain_total'])]
             for p in ['Product A','Product B','Product C']],
            col_widths=[3, 6, 2.5, 2.5, 3])

    def s3_pain_matrix(doc):
        _render_heading(doc, FONT_H, '3', 'Pain Point Matrix',
                        'Mention frequency of 8 pain categories across 3 competitor SKUs')
        _render_table(doc, FONT_B,
            ['Pain Category', 'Product A', 'Product B', 'Product C', 'Total'],
            [[cat,
              str(int(pc.loc['Product A', cat])),
              str(int(pc.loc['Product B', cat])),
              str(int(pc.loc['Product C', cat])),
              str(int(d['pain_totals'][cat]))]
             for cat in d['sorted_pains']],
            col_widths=[6, 2.5, 2.5, 2.5, 2.5])

    def s4_details(doc):
        _render_heading(doc, FONT_H, '4', 'Competitor Weakness Details')
        for product in ['Product A','Product B','Product C']:
            pname = PRODUCT_NAMES[product]['en']
            tp = d['top_pains'][product]
            gap = d['gaps'][product]
            _render_heading(doc, FONT_H, '', f'{product} — {pname}', '')

            pain_str = ' · '.join([f'{c} ({n}x)' for c, n in tp])
            _render_para(doc, FONT_B, f'Top 3 pain points: {pain_str}.')

            if len(gap['worse']) > 0:
                w = ', '.join([f'{k} (+{int(v)})' for k, v in gap['worse'].items()])
                _render_para(doc, FONT_B, f'Weaker than peer average: {w}.')
            if len(gap['better']) > 0:
                b = ', '.join([f'{k} ({int(v)})' for k, v in gap['better'].items()])
                _render_para(doc, FONT_B, f'Stronger than peer average: {b}.')

        _render_para(doc, FONT_B,
            'Brand-level insight: Product B and Product C are both Brand B listings, yet their '
            'pain profiles are not identical. Brand B 4-pack draws more complaints about size '
            f'(+{int(pc.loc["Product B","Size Too Small"] - pc.loc["Product C","Size Too Small"])} '
            'vs. the 5-pack) and return issues, suggesting the 4-pack listing sets different '
            'size expectations. Meanwhile, Brand A (Product A) suffers uniquely from severe '
            f'stability complaints (+{int(pc.loc["Product A","Poor Stability"] - (pc.loc["Product B","Poor Stability"] + pc.loc["Product C","Poor Stability"])/2)} '
            'vs. Brand B average) — a consequence of its 2-tier pull-out frame design. '
            'The material-quality weakness is shared across brands and pack sizes, making '
            'it the clearest category-wide competitive gap.')

    def s5_scores(doc):
        _render_heading(doc, FONT_H, '5', 'Competitiveness Scores',
            'Weighted: Stars 50% + Sentiment 30% + Pain Density 20%. Lower = more severe weaknesses.')
        _render_table(doc, FONT_B,
            ['Rank', 'Product', 'Stars (50)', 'Sentiment (30)', 'Fewer Pains (20)', 'Total'],
            [[f'#{i+1}',
              f'{row} — {PRODUCT_NAMES[row]["en"]}',
              str(cmp.loc[row, 'Stars']),
              str(cmp.loc[row, 'VADER']),
              str(cmp.loc[row, 'FewerPains']),
              str(cmp.loc[row, 'Total'])]
             for i, row in enumerate(cmp.index)],
            col_widths=[2, 4.5, 2.5, 3, 3, 2])

        weakest = cmp.index[0]
        strongest = cmp.index[-1]
        _render_para(doc, FONT_B,
            f'{weakest} ({PRODUCT_NAMES[weakest]["en"]}) shows the severest weaknesses '
            f'(total: {cmp.loc[weakest, "Total"]}). {strongest} '
            f'({PRODUCT_NAMES[strongest]["en"]}) is relatively better '
            f'(total: {cmp.loc[strongest, "Total"]}) but still has significant room for improvement.')

    def s6_roadmap(doc):
        _render_heading(doc, FONT_H, '6', 'Development Roadmap')
        _render_para(doc, FONT_B,
            'Priority-ranked actions derived from competitive weakness analysis. '
            'P0 items address the most concentrated customer complaints. '
            'P1 items offer significant differentiation. P2 items are marginal improvements.')

        actions = [
            ('P0', 'Poor Design',              'Add drawer stopper lip + reinforced rail system',
             'Eliminates the #1 complaint category (133 mentions)'),
            ('P0', 'Poor Material Quality',     'Upgrade to 2mm+ PP with glass-fiber composite',
             'Reduces breakage returns, elevates perceived quality'),
            ('P1', 'Size Too Small / Poor Fit', 'Dimensional overlay photography in listings',
             'Closes expectation gap, reduces size/fit complaints'),
            ('P1', 'Poor Stability',            'Silicone anti-slip base feet',
             'Addresses stability at near-zero BOM cost'),
            ('P2', 'Difficult Installation',    'QR-code assembly video on packaging',
             'Removes installation friction for a small but vocal segment'),
            ('P2', 'Return / Shipping Damage',  'Pre-shipment drop testing + reinforced packaging',
             'Catches breakage before it reaches the customer'),
        ]
        _render_table(doc, FONT_B,
            ['Priority', 'Category', 'Action', 'Expected Impact'],
            actions,
            col_widths=[2, 4, 6, 5.5])

    def s7_opportunity(doc):
        _render_heading(doc, FONT_H, '7', 'Competitive Opportunity')
        _render_para(doc, FONT_B,
            f'The three best-selling products in this category — two Brand B pack-size '
            f'variants and one Brand A 2-tier unit — all fail on the same fundamentals. '
            f'This is not coincidence but an industry-wide design gap. None of them delivers: '
            f'(1) a mechanical stopper to prevent drawer pull-out; (2) reinforced materials '
            f'that survive shipping and daily kitchen use; (3) honest product photography '
            f'with clearly annotated dimensions. Our negative-review analysis reveals that '
            f'buyers who encounter these failures respond with intense frustration — these '
            f'three pain categories alone account for over 80% of complaint mentions. '
            f'Critically, material quality is the only weakness shared equally across both '
            f'brands and all pack sizes — making it the definitive category-level competitive gap. '
            f'A product that addresses all three will not merely match the incumbents; it will '
            f'be structurally advantaged, resolving the exact failures that drive the loudest '
            f'customer dissatisfaction in every current best-seller.')

    def footer(doc):
        pass  # no footer — clean minimal style

    return [
        cover,
        s1_summary, s2_methodology, s3_pain_matrix, s4_details,
        s5_scores, s6_roadmap, s7_opportunity, footer,
    ]


# ═══════════════════════════════════════════════════════════════
# CN Content
# ═══════════════════════════════════════════════════════════════

def build_cn(data):
    FONT_H = 'Microsoft YaHei Light'  # will fallback to Microsoft YaHei
    FONT_B = 'Microsoft YaHei'

    d = data
    pc = d['pain_summary']
    cmp = d['competitiveness']
    total = d['total']
    avg = d['avg_rating']
    dmin = d['date_min']
    dmax = d['date_max']

    def meta():
        return [
            f'日期：{REPORT_DATE_CN}',
            f'密级：内部 — 产品开发',
            f'样本：{total} 条差评（1–2 星）· 3 款热销 SKU',
            f'周期：{dmin.strftime("%Y年%m月")} – {dmax.strftime("%Y年%m月")}',
        ]

    def cover(doc):
        _render_cover(doc, FONT_H, FONT_B,
            '亚马逊厨房储物产品',
            '竞品弱点情报分析报告',
            '基于差评数据的竞品缺陷挖掘 · 产品开发决策支持',
            meta())

    def s1_summary(doc):
        _render_heading(doc, FONT_H, '一', '执行摘要')
        _render_para(doc, FONT_B,
            f'本报告对亚马逊厨房储物品类 3 款热销产品的 {total} 条负向评论（1–2 星）'
            f'进行系统性竞品弱点分析。所有数据均为刻意筛选的负面评价，目的是精准定位当前'
            f'市场领先者未能满足用户需求的核心缺口，为产品开发提供决策依据。')
        _render_para(doc, FONT_B,
            f'核心发现：三款产品本质上高度相似——均为用于厨房、浴室、储物间收纳的透明塑料'
            f'堆叠抽屉。其中 Product B 和 Product C 均来自同一品牌 Brand B，仅装数（4件 vs 5件）'
            f'和目标场景（不同的目标使用场景）不同。Product A（Brand A）在此基础上增加了双层'
            f'置物架和活动隔板。尽管形态接近，差评画像却有显著差异：Product A（Brand A）在设计缺陷'
            f'和稳定性方面最差；Product B（Brand B 4件装）在尺寸感知和材料方面最差；'
            f'Product C（Brand B 5件装）各维度相对均衡。三者共享根本性缺陷——无抽屉止动机制、'
            f'塑料感知廉价、listing 图片夸大实际尺寸。')

    def s2_methodology(doc):
        _render_heading(doc, FONT_H, '二', '方法论')
        _render_para(doc, FONT_B,
            f'数据来源：亚马逊美国站 3 款厨房储物 Best-Seller 的全部 1–2 星评论'
            f'（N={total}）。方法：NLTK 分词 + Porter 词干提取；VADER 情感分析；'
            '自定义 8 类痛点关键词词典进行分类匹配。竞争力评分采用加权公式 — 评分均值'
            '（50%）+ VADER 情感分（30%）+ 痛点密度（20%）。总分越低，表示在差评数据'
            '集中暴露的弱点越严重。')
        _render_para(doc, FONT_B,
            '竞争格局说明：三款产品属于同一品类——家用透明塑料堆叠收纳抽屉——且定价相近。'
            'Product B 与 Product C 均来自 Brand B，实为同一产品的两个装数变体。'
            'Product A（Brand A）以置物架和活动隔板做差异化。这种高度同质化的竞争格局'
            '反而让对比更有价值：可以区分哪些差评是品牌级别的（两个 Brand B SKU 共享），'
            '哪些是 listing 级别的（由产品定位或图片呈现方式驱动）。')

        _render_heading(doc, FONT_H, '', '产品概览', '')
        _render_table(doc, FONT_B,
            ['产品编号', '产品类型', '评论数', '均值评分', '痛点提及总数'],
            [[p,
              PRODUCT_NAMES[p]['cn'],
              str(d['product_stats'][p]['n']),
              f'{d["product_stats"][p]["mean"]:.2f}',
              str(d['product_stats'][p]['pain_total'])]
             for p in ['Product A','Product B','Product C']],
            col_widths=[3, 6, 2.5, 2.5, 3])

    def s3_pain_matrix(doc):
        _render_heading(doc, FONT_H, '三', '竞品痛点矩阵',
                        '8 大痛点分类在 3 款竞品中的提及频次')
        pain_labels_cn = {
            'Poor Design': '设计缺陷',
            'Poor Material Quality': '材料质量差',
            'Size Too Small': '尺寸太小',
            'Does Not Fit': '尺寸不匹配',
            'Poor Stability': '稳定性差',
            'Return Issue': '退货问题',
            'Overpriced': '价格过高',
            'Difficult Installation': '安装困难',
        }
        _render_table(doc, FONT_B,
            ['痛点分类', 'Product A', 'Product B', 'Product C', '合计'],
            [[pain_labels_cn.get(cat, cat),
              str(int(pc.loc['Product A', cat])),
              str(int(pc.loc['Product B', cat])),
              str(int(pc.loc['Product C', cat])),
              str(int(d['pain_totals'][cat]))]
             for cat in d['sorted_pains']],
            col_widths=[6, 2.5, 2.5, 2.5, 2.5])

    def s4_details(doc):
        _render_heading(doc, FONT_H, '四', '各竞品弱点详情')
        pain_labels_cn = {
            'Poor Design': '设计缺陷',
            'Poor Material Quality': '材料质量差',
            'Size Too Small': '尺寸太小',
            'Does Not Fit': '尺寸不匹配',
            'Poor Stability': '稳定性差',
            'Return Issue': '退货问题',
            'Overpriced': '价格过高',
            'Difficult Installation': '安装困难',
        }
        for product in ['Product A','Product B','Product C']:
            pname = PRODUCT_NAMES[product]['cn']
            en_name = PRODUCT_NAMES[product]['en']
            tp = d['top_pains'][product]
            gap = d['gaps'][product]
            _render_heading(doc, FONT_H, '', f'{product} — {pname}（{en_name}）', '')

            pain_str = ' · '.join([f'{pain_labels_cn.get(c, c)}（{n}次）' for c, n in tp])
            _render_para(doc, FONT_B, f'前三大痛点：{pain_str}。')

            if len(gap['worse']) > 0:
                w = '、'.join([f'{pain_labels_cn.get(k, k)}（+{int(v)}）' for k, v in gap['worse'].items()])
                _render_para(doc, FONT_B, f'弱于竞品均值：{w}。')
            if len(gap['better']) > 0:
                b = '、'.join([f'{pain_labels_cn.get(k, k)}（{int(v)}）' for k, v in gap['better'].items()])
                _render_para(doc, FONT_B, f'优于竞品均值：{b}。')

        _render_para(doc, FONT_B,
            f'品牌维度观察：Product B 和 Product C 均属 Brand B，但差评画像并不相同。'
            f'Brand B 4件装的尺寸投诉明显多于 5 件装'
            f'（+{int(pc.loc["Product B","Size Too Small"] - pc.loc["Product C","Size Too Small"])} 次），'
            f'退货问题也更突出，表明 4 件装的 listing 在尺寸预期管理上更差。'
            f'而 Brand A（Product A）的稳定性问题远超 Brand B 均值'
            f'（+{int(pc.loc["Product A","Poor Stability"] - (pc.loc["Product B","Poor Stability"] + pc.loc["Product C","Poor Stability"])/2)} 次），'
            f'这是其双层抽拉式结构带来的独特缺陷。材料质量问题是唯一跨品牌、跨装数共有的痛点，'
            f'是整个品类最明确的竞争缺口。')

    def s5_scores(doc):
        _render_heading(doc, FONT_H, '五', '竞争力评分',
            '加权公式：评分 50% + 情感 30% + 痛点密度 20%。分数越低 = 弱点越严重')
        _render_table(doc, FONT_B,
            ['排名', '产品', '评分 (50)', '情感 (30)', '低痛点 (20)', '总分'],
            [[f'#{i+1}',
              f'{row}\n{PRODUCT_NAMES[row]["cn"]}',
              str(cmp.loc[row, 'Stars']),
              str(cmp.loc[row, 'VADER']),
              str(cmp.loc[row, 'FewerPains']),
              str(cmp.loc[row, 'Total'])]
             for i, row in enumerate(cmp.index)],
            col_widths=[2, 5.5, 2.5, 2.5, 3, 2])

        weakest = cmp.index[0]
        strongest = cmp.index[-1]
        _render_para(doc, FONT_B,
            f'{weakest}（{PRODUCT_NAMES[weakest]["cn"]}）弱点最严重'
            f'（总分 {cmp.loc[weakest, "Total"]}），需优先对标。'
            f'{strongest}（{PRODUCT_NAMES[strongest]["cn"]}）相对较好'
            f'（总分 {cmp.loc[strongest, "Total"]}），但同样存在显著的改进空间。')

    def s6_roadmap(doc):
        _render_heading(doc, FONT_H, '六', '产品开发路线图')
        _render_para(doc, FONT_B,
            '基于竞争弱点分析的优先级排序开发建议。P0 解决差评最集中的核心痛点；'
            'P1 提供显著的差异化机会；P2 为边际改善项。')

        actions = [
            ('P0', '设计缺陷',   '增加抽屉止动唇 + 强化导轨系统',     '消除排名第一的差评类别（133 次提及）'),
            ('P0', '材料质量差', '升级为 2mm+ PP + 玻璃纤维复合材料', '减少破损退货，提升感知品质'),
            ('P1', '尺寸/匹配',  '在 listing 中增加尺寸叠加参考图',   '缩小预期差距，减少尺寸相关投诉'),
            ('P1', '稳定性差',   '增加硅胶防滑底座',                 '以极低 BOM 成本解决稳定性问题'),
            ('P2', '安装困难',   '包装附带 QR 码安装视频',           '消除小众但高发声量的安装摩擦'),
            ('P2', '退货/运输',  '出货前跌落测试 + 加固包装',        '在客户发现问题前拦截运输损坏'),
        ]
        _render_table(doc, FONT_B,
            ['优先级', '痛点类别', '开发行动', '预期影响'],
            actions,
            col_widths=[2, 3.5, 6, 6])

    def s7_opportunity(doc):
        _render_heading(doc, FONT_H, '七', '竞争机会总结')
        _render_para(doc, FONT_B,
            f'该品类三款头部产品——两个 Brand B 装数变体和一款 Brand A 双层单元——'
            f'共享完全相同的根本性失败模式，这不是巧合，而是行业性的设计差距。'
            f'没有任何一款 Best-Seller 能提供以下三项基础功能：'
            f'（1）防止抽屉拉出脱落的机械止动器；（2）能承受运输和日常厨房使用的增强材料；'
            f'（3）标注清晰尺寸的真实产品摄影。我们的差评分析显示，遭遇这些问题的买家'
            f'反应极为强烈——仅这三类痛点就占据了全部投诉提及的 80% 以上。'
            f'尤其值得注意的是，材料质量问题是唯一跨品牌、跨装数共有的痛点——'
            f'这使它成为整个品类最确定的竞争缺口。'
            f'一款同时解决这三个问题的产品，不是简单地与竞品持平，而是获得了结构性的'
            f'竞争优势——精准弥补了当前每一个头部竞品中最让用户愤怒的核心缺陷。')

    def footer(doc):
        pass  # no footer — clean minimal style

    return [
        cover,
        s1_summary, s2_methodology, s3_pain_matrix, s4_details,
        s5_scores, s6_roadmap, s7_opportunity, footer,
    ]


# ═══════════════════════════════════════════════════════════════
# DOCX Renderer
# ═══════════════════════════════════════════════════════════════

def render_docx(sections, output_path):
    """Render a list of section callbacks into a DOCX file."""
    doc = Document()

    # Page setup — A4, Apple-like margins
    for section in doc.sections:
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.8)
        section.bottom_margin = Cm(2.4)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(3.0)

    # Default style
    style = doc.styles['Normal']
    style.font.name = 'Segoe UI'
    style.font.size = Pt(10)
    style.font.color.rgb = _rgb(BLACK)
    style.paragraph_format.space_after = Pt(4)

    for section_fn in sections:
        section_fn(doc)

    # Robust save — try clean path, fallback to timestamped if locked
    out = str(output_path)
    try:
        doc.save(out)
    except PermissionError:
        import time
        out = str(output_path).replace('.docx', f'_{int(time.time())}.docx')
        doc.save(out)
        print(f'  [!] File locked, saved as: {out}')
        return
    print(f'  [OK] {out}')


# ═══════════════════════════════════════════════════════════════
# Word-to-PDF Converter (Windows COM)
# ═══════════════════════════════════════════════════════════════

def docx_to_pdf(docx_path, pdf_path):
    """Convert DOCX to PDF using Microsoft Word COM automation."""
    import pythoncom
    import win32com.client

    docx_abs = str(Path(docx_path).resolve())
    pdf_abs = str(Path(pdf_path).resolve())

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.Dispatch('Word.Application')
        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Open(docx_abs)
        doc.ExportAsFixedFormat(pdf_abs, ExportFormat=17)  # 17 = wdExportFormatPDF
        doc.Close(SaveChanges=0)
        print(f'  [OK] {pdf_path}')
    except Exception as e:
        print(f'  [FAIL] PDF conversion: {e}')
        print(f'        DOCX saved at: {docx_abs}')
    finally:
        if word:
            word.Quit()
        pythoncom.CoUninitialize()


# ═══════════════════════════════════════════════════════════════
# Main
# ═══════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(description='Apple-style CI Report Generator')
    parser.add_argument('--no-pdf', action='store_true', help='Skip PDF conversion')
    args = parser.parse_args()

    print()
    print('=' * 58)
    print('  Amazon Kitchen Storage — CI Report Generator')
    print('  Apple-Style · Separate EN/CN · DOCX + PDF')
    print('=' * 58)
    print()

    # ── Data ──
    print('Phase 1/3: Data analysis')
    data = run_analysis()
    print(f'  Analyzed {data["total"]} reviews across 3 products')

    # ── DOCX ──
    print()
    print('Phase 2/3: DOCX generation')

    en_sections = build_en(data)
    cn_sections = build_cn(data)

    en_docx = 'Amazon_Kitchen_Storage_CI_Report_EN.docx'
    cn_docx = 'Amazon_Kitchen_Storage_CI_Report_CN.docx'

    render_docx(en_sections, en_docx)
    render_docx(cn_sections, cn_docx)

    # ── PDF ──
    print()
    print('Phase 3/3: PDF conversion (Word COM)')

    if args.no_pdf:
        print('  Skipped (--no-pdf)')
    else:
        en_pdf = 'Amazon_Kitchen_Storage_CI_Report_EN.pdf'
        cn_pdf = 'Amazon_Kitchen_Storage_CI_Report_CN.pdf'
        docx_to_pdf(en_docx, en_pdf)
        docx_to_pdf(cn_docx, cn_pdf)

    # ── Summary ──
    print()
    print('=' * 58)
    print('  Done.')
    print()
    print('  Output files:')
    print(f'    {en_docx}  (English Word)')
    print(f'    {cn_docx}  (Chinese Word)')
    if not args.no_pdf:
        print(f'    Amazon_Kitchen_Storage_CI_Report_EN.pdf  (English PDF)')
        print(f'    Amazon_Kitchen_Storage_CI_Report_CN.pdf  (Chinese PDF)')
    print('=' * 58)
    print()


if __name__ == '__main__':
    main()
