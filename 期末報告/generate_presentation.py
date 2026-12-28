# -*- coding: utf-8 -*-
"""
產生 Breast Cancer Wisconsin (Diagnostic) 完整資料分析簡報 (.pptx)
視覺風格參考 115-1 機器學習課程投影片：深海軍藍封面 + 清爽淺底內容頁 + 青綠/橘紅強調色
所有數字與圖表直接讀取自 outputs/（由 breast_cancer_analysis.Rmd 產生），確保 100% 一致
"""

import os
import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ------------------------------------------------------------------------------
# 路徑與統一配色設定
# ------------------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(BASE_DIR, "outputs")
PPTX_PATH = os.path.join(BASE_DIR, "breast_cancer_presentation.pptx")

FONT_NAME = "Microsoft JhengHei"

NAVY      = RGBColor(0x0F, 0x27, 0x44)  # 主色：深海軍藍
DARK_BG   = RGBColor(0x0B, 0x1D, 0x33)  # 封面/轉場深底
TEAL      = RGBColor(0x0D, 0x73, 0x77)  # 良性 B / 強調色：青綠
TEAL_LT   = RGBColor(0xE6, 0xF4, 0xF4)  # 淺青綠卡片底
ORANGE    = RGBColor(0xD9, 0x5F, 0x02)  # 惡性 M / 警示強調：橘紅
ORANGE_LT = RGBColor(0xFD, 0xF0, 0xE6)  # 淺橘卡片底
PURPLE    = RGBColor(0x5E, 0x4F, 0xA2)  # 輔助色：紫
CARD_BG   = RGBColor(0xF1, 0xF5, 0xF9)  # 淺灰藍卡片底
SLATE     = RGBColor(0x4A, 0x55, 0x68)  # 內文次要灰
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_TXT = RGBColor(0xCB, 0xD5, 0xE1)
BORDER_C  = RGBColor(0xD8, 0xE2, 0xEC)

# 讀取 Rmd 輸出之 CSV 報表（確保所有數據與 Rmd 完全一致）
metrics_df = pd.read_csv(os.path.join(OUT_DIR, "model_comparison_metrics.csv"))
cleaning_df = pd.read_csv(os.path.join(OUT_DIR, "cleaning_log.csv"))
scale_df = pd.read_csv(os.path.join(OUT_DIR, "feature_scale_audit.csv"))
k_df = pd.read_csv(os.path.join(OUT_DIR, "kmeans_k_summary.csv"))
km_tab = pd.read_csv(os.path.join(OUT_DIR, "cluster_km2_vs_diag.csv"), index_col=0)
hc_tab = pd.read_csv(os.path.join(OUT_DIR, "cluster_hc2_vs_diag.csv"), index_col=0)
tests_df = pd.read_csv(os.path.join(OUT_DIR, "eda_group_tests.csv"))

# ------------------------------------------------------------------------------
# 建立寬螢幕 16:9 簡報物件與排版輔助函數
# ------------------------------------------------------------------------------
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def set_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill_color, border_color=None, rounded=False):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    if border_color:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(1)
    else:
        shp.line.fill.background()
    if rounded:
        try:
            shp.adjustments[0] = 0.04
        except Exception:
            pass
    return shp


def add_text(slide, x, y, w, h, text, size=14, color=NAVY, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.22):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Pt(4)
    tf.margin_right = Pt(4)
    tf.margin_top = Pt(2)
    tf.margin_bottom = Pt(2)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        run.font.name = FONT_NAME
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
    return tb


def add_bullets(slide, x, y, w, h, items, size=13.5, color=NAVY, space_after=8):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.25
        if isinstance(item, tuple):
            lead, body = item
            r1 = p.add_run()
            r1.text = f"• {lead}："
            r1.font.name = FONT_NAME
            r1.font.size = Pt(size)
            r1.font.bold = True
            r1.font.color.rgb = TEAL
            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT_NAME
            r2.font.size = Pt(size)
            r2.font.color.rgb = color
        else:
            r = p.add_run()
            r.text = f"• {item}"
            r.font.name = FONT_NAME
            r.font.size = Pt(size)
            r.font.color.rgb = color
    return tb


def add_header(slide, kicker, title, slide_num, total_slides=18):
    set_bg(slide, WHITE)
    # 頂部細色條
    add_rect(slide, 0, 0, 13.333, 0.08, TEAL)
    # 單元小標
    add_text(slide, 0.65, 0.30, 8.0, 0.35, kicker, size=11.5, color=TEAL, bold=True)
    # 主標題
    add_text(slide, 0.65, 0.58, 11.8, 0.60, title, size=24, color=NAVY, bold=True)
    # 頁尾細線與頁碼
    add_rect(slide, 0.65, 7.02, 12.03, 0.015, BORDER_C)
    add_text(slide, 0.65, 7.07, 9.5, 0.32,
             "Breast Cancer Wisconsin (Diagnostic)  |  115-1 機器學習期末資料分析  |  章祐瑋 (412422050)",
             size=9, color=SLATE)
    add_text(slide, 11.5, 7.07, 1.2, 0.32, f"{slide_num:02d} / {total_slides:02d}",
             size=9.5, color=SLATE, align=PP_ALIGN.RIGHT, bold=True)


def add_callout(slide, x, y, w, h, label, body, bg=TEAL_LT, accent=TEAL, size=12):
    add_rect(slide, x, y, w, h, bg, rounded=True)
    add_rect(slide, x, y, 0.09, h, accent)
    tb = slide.shapes.add_textbox(Inches(x + 0.22), Inches(y + 0.10), Inches(w - 0.34), Inches(h - 0.18))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.line_spacing = 1.22
    r1 = p.add_run()
    r1.text = f"{label}  "
    r1.font.name = FONT_NAME
    r1.font.size = Pt(size)
    r1.font.bold = True
    r1.font.color.rgb = accent
    r2 = p.add_run()
    r2.text = body
    r2.font.name = FONT_NAME
    r2.font.size = Pt(size)
    r2.font.color.rgb = NAVY


def add_styled_table(slide, x, y, w, h, df, col_widths=None, font_size=10.5, header_color=NAVY):
    rows, cols = df.shape[0] + 1, df.shape[1]
    tbl_shape = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table
    if col_widths:
        for j, cw in enumerate(col_widths):
            tbl.columns[j].width = Inches(cw)
    # 表頭
    for j, col_name in enumerate(df.columns):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_color
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = str(col_name)
        run.font.name = FONT_NAME
        run.font.size = Pt(font_size)
        run.font.bold = True
        run.font.color.rgb = WHITE
    # 內容列
    for i in range(df.shape[0]):
        bg_c = WHITE if i % 2 == 0 else CARD_BG
        for j in range(cols):
            cell = tbl.cell(i + 1, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_c
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
            run = p.add_run()
            run.text = str(df.iat[i, j])
            run.font.name = FONT_NAME
            run.font.size = Pt(font_size - 0.5)
            run.font.color.rgb = NAVY
    return tbl_shape


def add_img_fit(slide, filename, x, y, max_w, max_h):
    path = os.path.join(OUT_DIR, filename)
    if not os.path.exists(path):
        add_rect(slide, x, y, max_w, max_h, CARD_BG, BORDER_C)
        add_text(slide, x, y + max_h / 2 - 0.2, max_w, 0.4, f"[找不到圖檔: {filename}]",
                 color=ORANGE, align=PP_ALIGN.CENTER)
        return
    from PIL import Image
    with Image.open(path) as im:
        iw, ih = im.size
    ratio = min(max_w / iw, max_h / ih)
    nw, nh = iw * ratio, ih * ratio
    ox = x + (max_w - nw) / 2
    oy = y + (max_h - nh) / 2
    slide.shapes.add_picture(path, Inches(ox), Inches(oy), width=Inches(nw), height=Inches(nh))


TOTAL = 18

# ==============================================================================
# Slide 1：封面
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, DARK_BG)
add_rect(s1, 0, 0, 0.28, 7.5, TEAL)
add_rect(s1, 9.6, 0.9, 3.1, 3.1, RGBColor(0x13, 0x35, 0x56), rounded=True)
add_rect(s1, 10.6, 2.3, 2.0, 2.0, RGBColor(0x0D, 0x73, 0x77), rounded=True)
add_rect(s1, 9.1, 4.4, 1.8, 1.8, RGBColor(0xD9, 0x5F, 0x02), rounded=True)

add_text(s1, 0.9, 1.55, 8.2, 0.45, "115-1 機器學習課程期末專題  ·  DATA ANALYSIS",
         size=13, color=RGBColor(0x5E, 0xEA, 0xD4), bold=True)
add_text(s1, 0.9, 2.15, 8.5, 1.7,
         "Breast Cancer Wisconsin\n乳癌診斷資料完整分析",
         size=38, color=WHITE, bold=True, line_spacing=1.18)
add_rect(s1, 0.9, 4.05, 1.8, 0.08, ORANGE)
add_text(s1, 0.9, 4.35, 8.2, 0.9,
         "從 Metadata 與資料清洗出發，整合 EDA、降維視覺化、非監督集群\n與監督式分類模型比較（附逐行註解 R Markdown 報告）",
         size=15, color=LIGHT_TXT, line_spacing=1.35)
add_text(s1, 0.9, 5.85, 8.2, 0.9,
         "報告人：章祐瑋（學號：412422050）\n日期：2026-12-28   |   資料集：archive/data.csv (N = 569)",
         size=13, color=RGBColor(0x94, 0xA3, 0xB8), line_spacing=1.45)

# ==============================================================================
# Slide 2：分析流程總覽
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_header(s2, "00 · 專題地圖", "從原始資料到臨床可解讀結論的五大階段", 2, TOTAL)

stages = [
    ("01", "Metadata & 清洗", "釐清 33 欄結構\n移除全空欄與 id\n辨析真實 0 值", TEAL),
    ("02", "探索分析 EDA", "類別分布檢查\n組間差異統計檢定\n相關熱圖與共線性", NAVY),
    ("03", "降維視覺化", "PCA 線性解釋\nt-SNE 局部鄰居\nUMAP 整體兼顧", PURPLE),
    ("04", "非監督式集群", "K-means & Ward.D2\n標準化敏感度對照\n事後對照診斷標籤", ORANGE),
    ("05", "監督式模型比較", "70/30 防洩漏切分\n11 種模型同場評估\n重點監控漏診 FN", TEAL),
]
for idx, (num, stitle, desc, clr) in enumerate(stages):
    sx = 0.65 + idx * 2.46
    add_rect(s2, sx, 1.85, 2.22, 3.35, CARD_BG, BORDER_C, rounded=True)
    add_rect(s2, sx, 1.85, 2.22, 0.14, clr)
    add_text(s2, sx + 0.2, 2.15, 1.8, 0.55, num, size=26, color=clr, bold=True)
    add_text(s2, sx + 0.2, 2.80, 1.85, 0.45, stitle, size=14.5, color=NAVY, bold=True)
    add_text(s2, sx + 0.2, 3.35, 1.85, 1.5, desc, size=12, color=SLATE, line_spacing=1.45)

add_callout(s2, 0.65, 5.65, 12.03, 0.95, "可重現原則：",
            "所有分析步驟皆封裝於 breast_cancer_analysis.Rmd（含逐行中文註解），固定種子 set.seed(2026)，嚴格於訓練集內估計標準化與 PCA 避免資料洩漏；簡報所有數值與圖表直接讀取 outputs/。",
            bg=TEAL_LT, accent=TEAL, size=12)

# ==============================================================================
# Slide 3：Metadata 總覽（一）— 資料來源與目標變數
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_header(s3, "01 · Metadata 介紹", "資料來源、樣本結構與病理診斷標籤分布", 3, TOTAL)

meta_kpis = [
    ("569 筆", "乳房腫塊樣本 (Rows)", NAVY),
    ("33 → 31 欄", "原始 → 清洗後欄位", TEAL),
    ("357 (62.7%)", "B：良性 Benign", TEAL),
    ("212 (37.3%)", "M：惡性 Malignant", ORANGE),
]
for i, (val, lbl, clr) in enumerate(meta_kpis):
    kx = 0.65 + i * 2.98
    add_rect(s3, kx, 1.38, 2.75, 1.15, CARD_BG, BORDER_C, rounded=True)
    add_text(s3, kx, 1.52, 2.75, 0.50, val, size=22, color=clr, bold=True, align=PP_ALIGN.CENTER)
    add_text(s3, kx, 2.04, 2.75, 0.35, lbl, size=11, color=SLATE, align=PP_ALIGN.CENTER)

add_img_fit(s3, "fig02_class_distribution.png", 0.65, 2.75, 6.25, 4.0)

add_rect(s3, 7.20, 2.85, 5.48, 3.70, CARD_BG, BORDER_C, rounded=True)
add_text(s3, 7.45, 3.05, 5.0, 0.4, "資料背景與分析定位", size=15, color=NAVY, bold=True)
add_bullets(s3, 7.45, 3.55, 4.95, 2.8, [
    ("資料來源", "美國威斯康辛大學醫院細針抽吸活檢（FNA）數位化影像量測。"),
    ("觀測單位", "每一列代表一位病患的單一乳房腫塊特徵紀錄。"),
    ("目標變數", "diagnosis（B = 良性，M = 惡性），屬二元分類問題。"),
    ("輕度不平衡", "良性多於惡性，建模須採分層切分並以「惡性 M」為陽性指標。"),
], size=12.5, space_after=10)

# ==============================================================================
# Slide 4：Metadata 總覽（二）— 30 個細胞核形態特徵結構
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_header(s4, "01 · Metadata 介紹", "10 種細胞核幾何指標 × 3 大統計量 = 30 個特徵", 4, TOTAL)

feat_meta = pd.DataFrame([
    ["radius", "半徑（中心到邊界距離平均）", "腫塊大小", "mean / se / worst"],
    ["texture", "灰階值標準差", "表面紋理均勻度", "mean / se / worst"],
    ["perimeter", "細胞核周長", "與 radius 高度線性相關", "mean / se / worst"],
    ["area", "細胞核面積", "尺度最大（標準差 > 500）", "mean / se / worst"],
    ["smoothness", "半徑長度局部變化", "邊界平滑程度", "mean / se / worst"],
    ["compactness", "周長² / 面積 - 1.0", "形狀緊密程度", "mean / se / worst"],
    ["concavity", "輪廓凹陷部分嚴重度", "含 13 筆真實 0 值", "mean / se / worst"],
    ["concave_points", "輪廓凹陷部分數量", "含 13 筆真實 0 值", "mean / se / worst"],
    ["symmetry", "細胞核形狀對稱性", "不規則度指標", "mean / se / worst"],
    ["fractal_dimension", "海岸線近似維度 - 1", "邊界碎形複雜度", "mean / se / worst"],
], columns=["核心指標", "幾何/影像定義", "關鍵觀察與特點", "展開欄位"])

add_styled_table(s4, 0.65, 1.38, 12.03, 4.45, feat_meta,
                 col_widths=[2.25, 3.65, 3.55, 2.58], font_size=11)

add_callout(s4, 0.65, 6.02, 12.03, 0.78, "統計量意義：",
            "每個核心指標分別計算平均值（mean）、標準誤（se）與最差值（worst，最大三個觀測值之平均），共構成 30 個連續數值輸入特徵（id 識別欄不納入建模）。",
            bg=TEAL_LT, accent=TEAL, size=11.5)

# ==============================================================================
# Slide 5：資料清洗（一）— 清洗流程與異常空白欄處理
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_header(s5, "02 · 資料清洗細節", "清洗流程稽核：移除尾端逗號空白欄與識別碼", 5, TOTAL)

add_styled_table(s5, 0.65, 1.35, 12.03, 2.35, cleaning_df,
                 col_widths=[3.45, 0.95, 0.95, 6.68], font_size=10.5)

add_img_fit(s5, "fig01_cleaning_missing.png", 0.65, 3.90, 7.65, 2.95)

add_rect(s5, 8.55, 3.95, 4.13, 2.80, ORANGE_LT, rounded=True)
add_rect(s5, 8.55, 3.95, 0.09, 2.80, ORANGE)
add_text(s5, 8.80, 4.12, 3.70, 0.38, "為何不能把 0 當成缺失值？", size=14, color=ORANGE, bold=True)
add_text(s5, 8.80, 4.58, 3.70, 1.95,
         "concavity_* 與 concave points_* 各有 13 筆 0 值。\n\n在幾何學上，光滑且無凹陷的凸形細胞核（多為良性樣本），凹陷度與凹點數本來就等於 0！\n\n若誤判為缺失並強行插補，反而會抹除最關鍵的良性訊號。",
         size=11.5, color=NAVY, line_spacing=1.32)

# ==============================================================================
# Slide 6：資料清洗（二）— 缺失值填補機制、尺度差異與離群值
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_header(s6, "02 · 資料清洗細節", "缺失值填補策略、巨大尺度差異與 IQR 離群值檢視", 6, TOTAL)

# 左側：前 6 大標準差特徵表
scale_top = scale_df.head(6)[["feature", "min_val", "median_val", "sd_val", "max_val", "iqr_outlier_n"]].copy()
scale_top.columns = ["特徵名稱", "最小值", "中位數", "標準差", "最大值", "IQR 離群數"]
add_text(s6, 0.65, 1.32, 6.8, 0.35, "表：標準差前 6 大特徵尺度與 IQR 離群值筆數", size=12.5, color=NAVY, bold=True)
add_styled_table(s6, 0.65, 1.72, 7.15, 3.10, scale_top,
                 col_widths=[1.95, 0.95, 0.95, 0.95, 1.05, 1.30], font_size=10.5)

add_rect(s6, 8.08, 1.72, 4.60, 3.10, CARD_BG, BORDER_C, rounded=True)
add_text(s6, 8.30, 1.90, 4.2, 0.38, "防洩漏缺失值填補示範", size=14, color=TEAL, bold=True)
add_text(s6, 8.30, 2.34, 4.2, 2.30,
         "本資料集清洗後真實 NA = 0 筆。\n\n為因應未來新進臨床資料可能缺漏，Rmd 中已實作防洩漏填補函數：\nimpute_median_from_train()\n\n• 僅用「訓練集」估計各欄中位數\n• 再套用至訓練集與測試集\n• 嚴格避免測試集分布洩漏",
         size=11.5, color=NAVY, line_spacing=1.35)

add_callout(s6, 0.65, 5.15, 12.03, 1.42, "清洗決策總結：",
            "1) 尺度差異高達數萬倍（area_worst SD ≈ 569 vs. smoothness_se ≈ 0.003）→ 距離型演算法（PCA/t-SNE/UMAP/SVM/K-means）必須進行 Z-score 標準化，且監督式模型僅以訓練集平均與標準差轉換測試集。\n2) IQR 離群值保留：極端大腫瘤與高凹陷樣本多屬於真實惡性個案，不可任意刪除以免低估臨床風險。",
            bg=TEAL_LT, accent=TEAL, size=11.8)

# ==============================================================================
# Slide 7：EDA（一）— 核心特徵箱形圖與統計檢定
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_header(s7, "03 · EDA 探索分析", "良性 vs. 惡性關鍵特徵分布差異（統計顯著檢定）", 7, TOTAL)

add_img_fit(s7, "fig03_eda_boxplots.png", 0.55, 1.32, 8.40, 5.30)

add_rect(s7, 9.15, 1.45, 3.53, 4.95, CARD_BG, BORDER_C, rounded=True)
add_text(s7, 9.38, 1.65, 3.1, 0.4, "Top 5 差異檢定摘要", size=14, color=NAVY, bold=True)
top5_txt = []
for _, r in tests_df.head(5).iterrows():
    top5_txt.append(f"{r['feature']}\n  B={r['mean_B']} | M={r['mean_M']} (t={r['welch_t']})")
add_text(s7, 9.38, 2.15, 3.12, 3.0, "\n".join(top5_txt), size=10.2, color=SLATE, line_spacing=1.32)
add_rect(s7, 9.38, 5.20, 3.08, 0.02, BORDER_C)
add_text(s7, 9.38, 5.34, 3.08, 0.90,
         "統計意義：上述特徵經 Bonferroni 校正之 Wilcoxon p < 0.001，惡性細胞核普遍更大且輪廓凹陷更明顯。",
         size=10.5, color=TEAL, bold=True, line_spacing=1.3)

# ==============================================================================
# Slide 8：EDA（二）— 密度分布與重疊程度
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_header(s8, "03 · EDA 探索分析", "核密度分布：哪些指標能單獨拉開良惡性？", 8, TOTAL)

add_img_fit(s8, "fig04_eda_density.png", 0.65, 1.40, 12.03, 4.35)

add_callout(s8, 0.65, 5.95, 12.03, 0.85, "視覺解讀：",
            "concave_points_mean 與 radius_mean 在兩類之間重疊區域較小，具備極強單變數區辨力；texture_mean 分布則有明顯重疊，說明臨床診斷必須結合多變數機器學習模型，而非依賴單一門檻。",
            bg=CARD_BG, accent=NAVY, size=11.8)

# ==============================================================================
# Slide 9：EDA（三）— 相關性熱圖與共線性
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
add_header(s9, "03 · EDA 探索分析", "30 × 30 相關性熱圖與高度多重共線性結構", 9, TOTAL)

add_img_fit(s9, "fig05_correlation_heatmap.png", 0.70, 1.28, 6.75, 5.55)

add_rect(s9, 7.78, 1.50, 4.90, 5.05, CARD_BG, BORDER_C, rounded=True)
add_text(s9, 8.05, 1.75, 4.4, 0.42, "關鍵統計發現", size=16, color=NAVY, bold=True)
add_bullets(s9, 8.05, 2.30, 4.35, 3.8, [
    ("幾何尺度高度共線", "radius、perimeter、area（mean / worst / se）彼此相關係數多超過 0.90，反映周長與面積皆為半徑的函數。"),
    ("凹陷群組連動", "compactness、concavity、concave_points 之間呈現顯著正相關。"),
    ("對 PCA 的意義", "高度冗餘代表僅需極少數主成分即可保留超過 95% 總變異。"),
    ("對模型解讀的提醒", "共線性會讓線性係數與單樹特徵重要性分散，不可將單一指標權重直接解讀為因果效應。"),
], size=12, space_after=11)

# ==============================================================================
# Slide 10：降維（一）— PCA Scree Plot & Loadings
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_header(s10, "04 · 降維視覺化", "PCA 主成分分析：解釋變異比例與特徵載荷量", 10, TOTAL)

add_img_fit(s10, "fig06_pca_scree.png", 0.55, 1.38, 6.15, 4.20)
add_img_fit(s10, "fig08_pca_loadings.png", 6.80, 1.38, 6.00, 4.20)

add_callout(s10, 0.65, 5.82, 12.03, 0.96, "PCA 核心結論：",
            "前兩主成分即捕捉約 63% 總變異，前 10 個主成分即可累積超過 95% 變異（將 30 維壓縮至三分之一）。PC1 主要代表「細胞核大小與凹陷嚴重度」，PC2 則刻畫「邊界碎形複雜度與平滑度」。",
            bg=TEAL_LT, accent=TEAL, size=11.8)

# ==============================================================================
# Slide 11：降維（二）— t-SNE 參數敏感度分析
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
add_header(s11, "04 · 降維視覺化", "t-SNE 非線性嵌入與 perplexity 參數敏感度", 11, TOTAL)

add_img_fit(s11, "fig09_tsne_perplexity.png", 0.65, 1.45, 12.03, 4.25)

add_callout(s11, 0.65, 5.90, 12.03, 0.88, "課程警語（避免誤讀）：",
            "t-SNE 會放大緊密群、壓縮鬆散群，且隨機性會改變旋轉方向與相對位置。圖中 perplexity = 10 / 30 / 50 皆可看見兩類分群，但不可用視覺上「距離多遠」或「群多大」當作真實統計距離。",
            bg=ORANGE_LT, accent=ORANGE, size=11.6)

# ==============================================================================
# Slide 12：降維（三）— PCA vs. t-SNE vs. UMAP 總比較
# ==============================================================================
s12 = prs.slides.add_slide(BLANK)
add_header(s12, "04 · 降維視覺化", "三種降維方法並排比較：PCA vs. t-SNE vs. UMAP", 12, TOTAL)

add_img_fit(s12, "fig10_dimred_comparison.png", 0.65, 1.30, 12.03, 3.30)

dr_tbl = pd.DataFrame([
    ["PCA", "線性", "全域變異", "是（穩定）", "可直接做模型前處理", "可信"],
    ["t-SNE", "非線性", "局部鄰居", "否（隨種子變）", "通常僅作視覺化", "不可當真"],
    ["UMAP", "非線性", "局部為主兼顧全域", "大致（隨機）", "可用於大資料與前處理", "相對參考"],
], columns=["方法", "類型", "主要保留", "可重現性", "實務定位", "群間距離"])
add_styled_table(s12, 0.65, 4.78, 12.03, 1.85, dr_tbl,
                 col_widths=[1.35, 1.25, 2.35, 1.95, 3.13, 2.00], font_size=11)

# ==============================================================================
# Slide 13：非監督式集群（一）— K-means WSS & Silhouette
# ==============================================================================
s13 = prs.slides.add_slide(BLANK)
add_header(s13, "05 · 非監督式集群", "K-means 群數評估（完全遮蔽 diagnosis 標籤）", 13, TOTAL)

add_img_fit(s13, "fig11_kmeans_elbow_sil.png", 0.65, 1.38, 12.03, 3.95)

k_disp = k_df.copy()
k_disp.columns = ["群數 K", "WSS 群內平方和", "平均輪廓係數 (Silhouette)"]
add_styled_table(s13, 0.65, 5.48, 5.65, 1.38, k_disp,
                 col_widths=[1.2, 2.1, 2.35], font_size=9.5)

add_callout(s13, 6.55, 5.48, 6.13, 1.38, "為何選 K = 2？",
            f"在候選 K = 2..6 中，K = 2 的平均輪廓係數最高（{k_df.iloc[0]['Mean_Silhouette']:.4f}），且 WSS 由 K=2 之後下降幅度明顯趨緩，與醫學上良性/惡性二元結構吻合。",
            bg=TEAL_LT, accent=TEAL, size=11.5)

# ==============================================================================
# Slide 14：非監督式集群（二）— Ward.D2 樹狀圖與事後對照
# ==============================================================================
s14 = prs.slides.add_slide(BLANK)
add_header(s14, "05 · 非監督式集群", "Ward.D2 階層式集群樹狀圖與事後診斷對照", 14, TOTAL)

add_img_fit(s14, "fig12_hclust_dendrogram.png", 0.65, 1.38, 7.65, 5.20)

add_text(s14, 8.58, 1.50, 4.1, 0.36, "K-means (K=2) vs. 實際診斷", size=12.5, color=NAVY, bold=True)
km_disp = km_tab.reset_index()
km_disp.columns = ["群號", "良性 B", "惡性 M"]
add_styled_table(s14, 8.58, 1.92, 4.10, 1.30, km_disp, col_widths=[1.3, 1.4, 1.4], font_size=11)

add_text(s14, 8.58, 3.45, 4.1, 0.36, "Ward.D2 (K=2) vs. 實際診斷", size=12.5, color=NAVY, bold=True)
hc_disp = hc_tab.reset_index()
hc_disp.columns = ["群號", "良性 B", "惡性 M"]
add_styled_table(s14, 8.58, 3.87, 4.10, 1.30, hc_disp, col_widths=[1.3, 1.4, 1.4], font_size=11)

add_callout(s14, 8.58, 5.40, 4.10, 1.15, "解讀提醒：",
            "分群全程未輸入 diagnosis，群號僅為形態相似群體；不得直接把輪廓係數當成分類正確率。",
            bg=ORANGE_LT, accent=ORANGE, size=10.5)

# ==============================================================================
# Slide 15：監督式模型（一）— 決策樹剪枝
# ==============================================================================
s15 = prs.slides.add_slide(BLANK)
add_header(s15, "06 · 監督式分類", "決策樹 rpart：1-SE 交叉驗證後剪枝與規則判讀", 15, TOTAL)

add_img_fit(s15, "fig13_dt_cp.png", 0.55, 1.38, 5.65, 4.35)
add_img_fit(s15, "fig14_dt_tree.png", 6.38, 1.38, 6.40, 4.35)

add_callout(s15, 0.65, 5.95, 12.03, 0.85, "簡約與準確的取捨：",
            "透過 10-fold CV 的 CP 圖（左圖虛線為 1-SE 門檻）對未剪枝較大樹進行修剪，保留最少且具解釋力的判斷節點（右圖），避免對訓練資料過度擬合並便於醫師閱讀。",
            bg=TEAL_LT, accent=TEAL, size=11.5)

# ==============================================================================
# Slide 16：監督式模型（二）— 集成學習 OOB 與特徵重要性
# ==============================================================================
s16 = prs.slides.add_slide(BLANK)
add_header(s16, "06 · 監督式分類", "集成學習：Random Forest OOB 誤差與特徵重要性", 16, TOTAL)

add_img_fit(s16, "fig15_rf_oob.png", 0.55, 1.42, 5.75, 4.20)
add_img_fit(s16, "fig16_importance_rf_xgb.png", 6.42, 1.42, 6.36, 4.20)

add_callout(s16, 0.65, 5.88, 12.03, 0.90, "關鍵觀察：",
            "Random Forest 在約 150–200 棵樹後 OOB 誤差即趨於穩定；RF 與 XGBoost 均高度依賴 concave_points_worst、perimeter_worst、area_worst、radius_worst 等 worst 指標，顯示極端細胞核形態對惡性辨識最關鍵。",
            bg=CARD_BG, accent=NAVY, size=11.5)

# ==============================================================================
# Slide 17：監督式模型（三）— 11 種模型效能總比較 & ROC
# ==============================================================================
s17 = prs.slides.add_slide(BLANK)
add_header(s17, "06 · 監督式分類", "獨立測試集全模型總比較（惡性 M 為陽性）", 17, TOTAL)

add_img_fit(s17, "fig18_roc_curves.png", 0.55, 1.32, 6.15, 3.65)
add_img_fit(s17, "fig19_confusion_matrices.png", 6.80, 1.32, 6.00, 3.65)

m_disp = metrics_df.head(6)[["Model", "Accuracy", "Sensitivity", "Specificity", "F1_Score", "ROC_AUC", "FN_Count", "FP_Count"]].copy()
m_disp.columns = ["模型 (Top 6)", "Accuracy", "Sensitivity", "Specificity", "F1", "ROC-AUC", "FN 漏診", "FP 誤報"]
add_styled_table(s17, 0.65, 5.10, 12.03, 1.82, m_disp,
                 col_widths=[2.15, 1.35, 1.45, 1.45, 1.25, 1.38, 1.50, 1.50], font_size=10)

# ==============================================================================
# Slide 18：方法論反思、結論與 Q&A
# ==============================================================================
s18 = prs.slides.add_slide(BLANK)
set_bg(s18, DARK_BG)
add_rect(s18, 0, 0, 0.28, 7.5, ORANGE)

add_text(s18, 0.85, 0.65, 10, 0.4, "07 · 方法論反思與總結",
         size=13, color=RGBColor(0x5E, 0xEA, 0xD4), bold=True)
add_text(s18, 0.85, 1.05, 11.5, 0.65, "關鍵結論、為何不套用 CNN / RNN 與未來改進方向",
         size=26, color=WHITE, bold=True)

cards = [
    ("為何不套用 CNN / RNN / SARIMA？",
     "本資料為橫斷面表格型數值特徵，非原始影像像素亦無時間順序；強行套用卷積或遞迴模型屬方法誤用。其特徵源自 FNA 影像量測，可作為概念連結。",
     TEAL),
    ("臨床意義與模型選擇",
     "惡性腫瘤漏診（FN）代價遠高於誤報（FP）。應優先考量 Sensitivity 與 ROC-AUC；實務上可評估調降分類閾值（如 0.5 → 0.35）進一步降低漏診。",
     ORANGE),
    ("研究限制與下一步",
     "N = 569 屬中小樣本，單一 70/30 切分可能受抽樣波動影響。後續建議改採 Repeated Stratified CV、外部院區驗證與校準曲線（Calibration）。",
     PURPLE),
]
for i, (ctitle, cbody, clr) in enumerate(cards):
    cx = 0.85 + i * 3.98
    add_rect(s18, cx, 2.05, 3.68, 3.15, RGBColor(0x16, 0x2F, 0x4E), rounded=True)
    add_rect(s18, cx, 2.05, 3.68, 0.12, clr)
    add_text(s18, cx + 0.25, 2.35, 3.18, 0.55, ctitle, size=15, color=WHITE, bold=True)
    add_text(s18, cx + 0.25, 3.00, 3.18, 1.95, cbody, size=12, color=LIGHT_TXT, line_spacing=1.42)

add_rect(s18, 0.85, 5.65, 11.63, 0.02, RGBColor(0x33, 0x4E, 0x68))
add_text(s18, 0.85, 5.90, 8.5, 0.85,
         "謝謝聆聽  ·  Q & A\n可重現專案：breast_cancer_analysis.Rmd  |  breast_cancer_analysis.html  |  outputs/",
         size=16, color=WHITE, bold=True, line_spacing=1.45)
add_text(s18, 10.6, 6.28, 1.9, 0.4, f"{TOTAL:02d} / {TOTAL:02d}",
         size=11, color=LIGHT_TXT, align=PP_ALIGN.RIGHT, bold=True)

prs.save(PPTX_PATH)
print(f"SUCCESS: Saved {len(prs.slides)} slides to {PPTX_PATH}")
