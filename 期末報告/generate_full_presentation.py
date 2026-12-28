# -*- coding: utf-8 -*-
"""
產生完整期末報告簡報 (25 頁, 16:9)：涵蓋四大評分項目
1. GitHub 網站內容與數位簡歷 (40%)
2. 各授課教師作業結果檢視與上傳狀態 (35%)
3. 額外自主資料分析：Breast Cancer Wisconsin (15%)
4. 授課教師問答準備 Q&A (10%)
"""

import os
import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(BASE_DIR, "outputs")
W12_DIR = r"c:\輔仁大學\課程檔案\115-1\機器學習\W12 遞迴神經網路：Colab 練習與作業\W12_上傳github檔案"
W15_DIR = r"c:\輔仁大學\課程檔案\115-1\機器學習\week15\week15_outputs"
PPTX_PATH = os.path.join(BASE_DIR, "breast_cancer_presentation.pptx")

FONT_NAME = "Microsoft JhengHei"

NAVY      = RGBColor(0x0F, 0x27, 0x44)
DARK_BG   = RGBColor(0x0B, 0x1D, 0x33)
TEAL      = RGBColor(0x0D, 0x73, 0x77)
TEAL_LT   = RGBColor(0xE6, 0xF4, 0xF4)
ORANGE    = RGBColor(0xD9, 0x5F, 0x02)
ORANGE_LT = RGBColor(0xFD, 0xF0, 0xE6)
PURPLE    = RGBColor(0x5E, 0x4F, 0xA2)
PURPLE_LT = RGBColor(0xEF, 0xED, 0xF8)
CARD_BG   = RGBColor(0xF1, 0xF5, 0xF9)
SLATE     = RGBColor(0x4A, 0x55, 0x68)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_TXT = RGBColor(0xCB, 0xD5, 0xE1)
BORDER_C  = RGBColor(0xD8, 0xE2, 0xEC)
GREEN     = RGBColor(0x16, 0x7C, 0x4E)

# 讀取 Rmd 輸出之 CSV（確保所有數據與報告 100% 一致）
metrics_df  = pd.read_csv(os.path.join(OUT_DIR, "model_comparison_metrics.csv"))
cleaning_df = pd.read_csv(os.path.join(OUT_DIR, "cleaning_log.csv"))
scale_df    = pd.read_csv(os.path.join(OUT_DIR, "feature_scale_audit.csv"))
k_df        = pd.read_csv(os.path.join(OUT_DIR, "kmeans_k_summary.csv"))
km_tab      = pd.read_csv(os.path.join(OUT_DIR, "cluster_km2_vs_diag.csv"), index_col=0)
hc_tab      = pd.read_csv(os.path.join(OUT_DIR, "cluster_hc2_vs_diag.csv"), index_col=0)
tests_df    = pd.read_csv(os.path.join(OUT_DIR, "eda_group_tests.csv"))

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
TOTAL = 25


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill_color, border_color=None, rounded=False):
    st = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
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
    for idx, line in enumerate(text.split("\n")):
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


def add_bullets(slide, x, y, w, h, items, size=12.5, color=NAVY, space_after=8, lead_color=TEAL):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.24
        if isinstance(item, tuple):
            lead, body = item
            r1 = p.add_run()
            r1.text = f"• {lead}："
            r1.font.name = FONT_NAME
            r1.font.size = Pt(size)
            r1.font.bold = True
            r1.font.color.rgb = lead_color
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


def add_header(slide, kicker, title, slide_num, accent_color=TEAL):
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.333, 0.08, accent_color)
    add_text(slide, 0.65, 0.28, 9.5, 0.34, kicker, size=11.5, color=accent_color, bold=True)
    add_text(slide, 0.65, 0.56, 12.0, 0.58, title, size=23, color=NAVY, bold=True)
    add_rect(slide, 0.65, 7.02, 12.03, 0.015, BORDER_C)
    add_text(slide, 0.65, 7.07, 10.2, 0.32,
             "115-1 機器學習期末總報告  |  章祐瑋 (412422050)  |  github.com/Youwei04",
             size=9, color=SLATE)
    add_text(slide, 11.5, 7.07, 1.2, 0.32, f"{slide_num:02d} / {TOTAL:02d}",
             size=9.5, color=SLATE, align=PP_ALIGN.RIGHT, bold=True)


def add_callout(slide, x, y, w, h, label, body, bg=TEAL_LT, accent=TEAL, size=11.5):
    add_rect(slide, x, y, w, h, bg, rounded=True)
    add_rect(slide, x, y, 0.09, h, accent)
    tb = slide.shapes.add_textbox(Inches(x + 0.22), Inches(y + 0.08), Inches(w - 0.34), Inches(h - 0.16))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.line_spacing = 1.24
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


def add_img_path(slide, path, x, y, max_w, max_h):
    if not os.path.exists(path):
        add_rect(slide, x, y, max_w, max_h, CARD_BG, BORDER_C)
        add_text(slide, x, y + max_h / 2 - 0.2, max_w, 0.4, f"[找不到圖檔: {os.path.basename(path)}]",
                 color=ORANGE, align=PP_ALIGN.CENTER, size=11)
        return
    with Image.open(path) as im:
        iw, ih = im.size
    ratio = min(max_w / iw, max_h / ih)
    nw, nh = iw * ratio, ih * ratio
    ox = x + (max_w - nw) / 2
    oy = y + (max_h - nh) / 2
    slide.shapes.add_picture(path, Inches(ox), Inches(oy), width=Inches(nw), height=Inches(nh))


def add_img_fit(slide, filename, x, y, max_w, max_h):
    add_img_path(slide, os.path.join(OUT_DIR, filename), x, y, max_w, max_h)


# ==============================================================================
# Slide 1：總封面
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, DARK_BG)
add_rect(s1, 0, 0, 0.28, 7.5, TEAL)
add_rect(s1, 9.7, 0.85, 3.0, 3.0, RGBColor(0x13, 0x35, 0x56), rounded=True)
add_rect(s1, 10.65, 2.35, 1.95, 1.95, TEAL, rounded=True)
add_rect(s1, 9.2, 4.45, 1.75, 1.75, ORANGE, rounded=True)

add_text(s1, 0.9, 1.45, 8.2, 0.42, "115-1 機器學習課程  ·  期末學習歷程與專題總報告",
         size=13.5, color=RGBColor(0x5E, 0xEA, 0xD4), bold=True)
add_text(s1, 0.9, 2.02, 8.6, 1.75,
         "數位簡歷 × 課程作業檢視\n× 乳癌診斷自主資料分析",
         size=36, color=WHITE, bold=True, line_spacing=1.22)
add_rect(s1, 0.9, 3.98, 2.0, 0.08, ORANGE)
add_text(s1, 0.9, 4.28, 8.4, 0.95,
         "整合 GitHub 作品集（40%）｜授課教師作業成果（35%）\nBreast Cancer Wisconsin 完整分析（15%）｜授課教師問答準備（10%）",
         size=14.5, color=LIGHT_TXT, line_spacing=1.42)
add_text(s1, 0.9, 5.75, 8.5, 0.95,
         "報告人：章祐瑋 / You-Wei Zhang（學號：412422050）\nGitHub：https://github.com/Youwei04   |   日期：2026-12-28",
         size=13, color=RGBColor(0x94, 0xA3, 0xB8), line_spacing=1.48)

# ==============================================================================
# Slide 2：評分項目導覽
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
add_header(s2, "00 · 簡報架構與評分對照", "期末報告四大核心面向與頁次導覽", 2, NAVY)

rubric = [
    ("40%", "GitHub 與數位簡歷", "Slide 03 – 05\n個人檔案 README\n5 大公開 Repo 盤點\n技術能力與發展方向", TEAL),
    ("35%", "授課教師作業檢視", "Slide 06 – 10\nSVM / Git / 集成學習\nRNN 血糖預測 (已傳)\nCO₂ 時序 vs RNN", PURPLE),
    ("15%", "自主資料分析", "Slide 11 – 22\nBreast Cancer (N=569)\n清洗 / EDA / 降維\n集群與 11 模型比較", ORANGE),
    ("10%", "授課教師問答 Q&A", "Slide 23 – 25\n版本控制與方法比較\n資料清洗與臨床風險\n研究限制與改進方向", NAVY),
]
for i, (wt, title, desc, clr) in enumerate(rubric):
    cx = 0.65 + i * 3.06
    add_rect(s2, cx, 1.75, 2.82, 3.65, CARD_BG, BORDER_C, rounded=True)
    add_rect(s2, cx, 1.75, 2.82, 0.16, clr)
    add_text(s2, cx + 0.2, 2.10, 2.4, 0.65, wt, size=32, color=clr, bold=True)
    add_text(s2, cx + 0.2, 2.85, 2.4, 0.45, title, size=15.5, color=NAVY, bold=True)
    add_text(s2, cx + 0.2, 3.42, 2.4, 1.75, desc, size=12, color=SLATE, line_spacing=1.52)

add_callout(s2, 0.65, 5.75, 12.03, 0.88, "報告主軸：",
            "本簡報以「可重現、透明盤點、以證據解讀」為原則，所有數據皆直接取自 GitHub 公開頁面、課程實測輸出檔，以及本次撰寫的 breast_cancer_analysis.Rmd。",
            bg=TEAL_LT, accent=TEAL, size=12)

# ==============================================================================
# Slide 3：Part 1 — GitHub 個人主頁與數位簡歷 (40%)
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
add_header(s3, "PART 1 · GitHub 網站與數位簡歷 (40%)", "GitHub 個人主頁與數位簡歷：You-Wei Zhang (@Youwei04)", 3, TEAL)

# 左側：GitHub 個人名片模擬卡
add_rect(s3, 0.65, 1.42, 4.35, 5.20, DARK_BG, rounded=True)
add_rect(s3, 0.65, 1.42, 4.35, 0.14, TEAL)
add_rect(s3, 1.75, 1.80, 2.15, 1.05, TEAL, rounded=True)
add_text(s3, 1.75, 1.98, 2.15, 0.70, "YZ", size=34, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
add_text(s3, 0.90, 3.05, 3.85, 0.45, "You-Wei Zhang（章祐瑋）", size=19, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
add_text(s3, 0.90, 3.50, 3.85, 0.35, "@Youwei04  ·  學號 412422050", size=12, color=RGBColor(0x5E, 0xEA, 0xD4), align=PP_ALIGN.CENTER)
add_rect(s3, 1.05, 4.00, 3.55, 0.02, RGBColor(0x33, 0x4E, 0x68))
add_text(s3, 1.00, 4.18, 3.65, 2.10,
         "🎓 經歷：輔仁大學 統計資訊學系 大四\n"
         "📊 Bio：Senior student in FJU\n"
         "🎯 專長：統計時序建模 & 資料分析\n"
         "📧 Email：chang66346652@gmail.com\n"
         "🔗 github.com/Youwei04\n"
         "📅 加入時間：2023-07-21 ｜ 公開 Repo：5 個",
         size=11.5, color=LIGHT_TXT, line_spacing=1.55)

# 右側：Youwei04 Profile README 與亮點
add_rect(s3, 5.30, 1.42, 7.38, 2.35, CARD_BG, BORDER_C, rounded=True)
add_text(s3, 5.58, 1.62, 6.8, 0.38, "Youwei04 / README.md（個人數位簡歷核心內容）", size=14, color=TEAL, bold=True)
add_text(s3, 5.58, 2.10, 6.8, 1.45,
         "專長：統計時序建模 & 資料分析\n"
         "經歷：輔仁大學統資系就學中\n"
         "信箱：chang66346652@gmail.com",
         size=14, color=NAVY, bold=True, line_spacing=1.65)

add_rect(s3, 5.30, 4.00, 7.38, 2.62, TEAL_LT, rounded=True)
add_rect(s3, 5.30, 4.00, 0.09, 2.62, TEAL)
add_text(s3, 5.58, 4.18, 6.8, 0.38, "個人定位與數位簡歷優勢", size=14, color=NAVY, bold=True)
add_bullets(s3, 5.58, 4.62, 6.8, 1.85, [
    ("跨課程累積", "同時涵蓋《機器學習》與《醫療大數據》之公開程式碼與資料實作。"),
    ("雙語言能力", "依問題特性靈活切換 R（統計分析/Rmd/集成學習）與 Python（Colab/深度學習）。"),
    ("後續精進方向", "計畫於 Profile README 補充中英雙語介紹、專題徽章與 GitHub Pages 作品集網頁。"),
], size=12, space_after=8)

# ==============================================================================
# Slide 4：Part 1 — 5 大公開 Repository 盤點
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
add_header(s4, "PART 1 · GitHub 網站與數位簡歷 (40%)", "GitHub 公開 Repository 總覽（github.com/Youwei04）", 4, TEAL)

repos_df = pd.DataFrame([
    ["Youwei04", "Markdown", "2026-11-09", "README.md", "個人數位簡歷（專長、經歷、聯絡信箱）"],
    ["git-tutorial", "HTML", "2026-11-09", "index.html, fih.jpg, git-logo.jpg", "1109 Git & GitHub 課堂版控與網頁實作"],
    ["ML1116_Ensemble-Learning", "R", "2026-11-16", "1116v1.R, .rmd, README.md", "1116 集成學習課堂程式與分析報告"],
    ["ML1130_RNN", "Jupyter NB", "2026-12-13", ".ipynb, PDF, 3 張圖, week12_rnn.md", "W12 RNN / LSTM / GRU 血糖預測作業"],
    ["Big-Data-Analytics-in-Healthcare_M2", "CSV Data", "2026-12-02", "mental_health_finaldata_1.csv", "醫療大數據課程心理健康資料集"],
], columns=["Repository 名稱", "主要語言", "最後更新", "包含核心檔案", "定位與內容說明"])

add_styled_table(s4, 0.65, 1.48, 12.03, 3.85, repos_df,
                 col_widths=[3.10, 1.25, 1.35, 3.03, 3.30], font_size=10.5, header_color=TEAL)

add_callout(s4, 0.65, 5.62, 12.03, 1.05, "作品集亮點：",
            "Repository 命名依課程週次與主題清晰分類（ML1116、ML1130），並保留原始程式碼（.R / .rmd / .ipynb）、說明文件（.md）與可視化結果圖檔，具備良好的可追蹤性與作品集展示價值。",
            bg=CARD_BG, accent=TEAL, size=12)

# ==============================================================================
# Slide 5：Part 1 — 技術能力矩陣與學習曲線
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
add_header(s5, "PART 1 · GitHub 網站與數位簡歷 (40%)", "統計資訊技術能力矩陣與未來作品集規劃", 5, TEAL)

skill_cards = [
    ("統計與資料分析 (R)", "tidyverse / dplyr / ggplot2\nR Markdown 動態報告撰寫\n統計檢定、EDA 與相關性分析\nPCA / 集群分析 (K-means, Ward.D2)", TEAL),
    ("機器學習與深度學習", "LDA / QDA / SVM (Linear, RBF)\n決策樹剪枝、Random Forest、XGBoost\nSimpleRNN / LSTM / GRU (Colab)\nCNN 影像辨識概念實作", PURPLE),
    ("時間序列與工程化工具", "SARIMA 季節性時序建模與診斷\nGit & GitHub 分支/上傳/文件維護\nPython (pandas, python-pptx)\n可重現環境管理與防洩漏驗證", ORANGE),
]
for i, (st, sb, clr) in enumerate(skill_cards):
    sx = 0.65 + i * 4.08
    add_rect(s5, sx, 1.50, 3.82, 3.15, CARD_BG, BORDER_C, rounded=True)
    add_rect(s5, sx, 1.50, 3.82, 0.14, clr)
    add_text(s5, sx + 0.24, 1.82, 3.34, 0.45, st, size=15, color=clr, bold=True)
    add_text(s5, sx + 0.24, 2.38, 3.34, 2.0, sb, size=12.5, color=NAVY, line_spacing=1.55)

add_rect(s5, 0.65, 4.95, 12.03, 1.72, TEAL_LT, rounded=True)
add_rect(s5, 0.65, 4.95, 0.09, 1.72, TEAL)
add_text(s5, 0.92, 5.12, 11.4, 0.36, "GitHub 數位簡歷後續升級清單（自我檢視）", size=14, color=NAVY, bold=True)
add_bullets(s5, 0.92, 5.55, 11.4, 1.0, [
    ("補齊專題上傳", "新增本期末 Breast Cancer 分析 repo，並補上傳 HW1 (1019SVM) 與 W15 時序比較成果。"),
    ("強化展示頁面", "利用 GitHub Pages 部署個人靜態網頁，並為每個 repo 撰寫完整 README（目的、方法、結果圖表）。"),
], size=12, space_after=6)

# ==============================================================================
# Slide 6：Part 2 — 授課教師作業結果檢視與上傳狀態總表 (35%)
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
add_header(s6, "PART 2 · 授課教師作業結果檢視與上傳 (35%)", "全學期各單元作業盤點與 GitHub 上傳狀態總表", 6, PURPLE)

hw_df = pd.DataFrame([
    ["1019 SVM / HW1", "乳癌 LDA / QDA / SVM 分類", "hw1/HW1_412422050.R, PDF v1–v4", "待補上傳", "本地已完成，建議建立獨立 Repo"],
    ["1109 Git & GitHub", "版控與個人網頁練習", "index.html, 圖片素材", "✅ 已上傳", "Repo：git-tutorial"],
    ["1116 集成學習", "Random Forest & XGBoost 實作", "1116v1.R, .rmd, README.md", "✅ 已上傳", "Repo：ML1116_Ensemble-Learning"],
    ["W12 遞迴神經網路", "30 分鐘 CGM 血糖預測", ".ipynb, PDF, 3 圖, week12_rnn.md", "✅ 已上傳", "Repo：ML1130_RNN（可補反思文字）"],
    ["W15 時序 vs. RNN", "CO₂ 五年預測比較 (SARIMA/LSTM)", ".ipynb, .py, 6 圖, md 報告", "待補上傳", "本地已完成，建議補姓名學號後上傳"],
    ["期末自主分析 (15%)", "Breast Cancer 完整 Rmd 與簡報", ".Rmd, .html, .pptx, outputs/", "準備上傳", "本專題已完成，待 Push 至 GitHub"],
], columns=["課程單元", "作業主題", "主要產出檔案", "上傳狀態", "說明 / 對應 Repo"])

add_styled_table(s6, 0.65, 1.48, 12.03, 4.15, hw_df,
                 col_widths=[2.05, 2.55, 2.85, 1.35, 3.23], font_size=10.2, header_color=PURPLE)

add_callout(s6, 0.65, 5.88, 12.03, 0.82, "透明稽核精神：",
            "已上傳 3 項核心課堂作業（1109 Git、1116 集成學習、W12 RNN），本地另有 2 項已完成作業（1019 SVM/HW1、W15 時序比較）與本專題將於彙整後一併補齊上傳。",
            bg=PURPLE_LT, accent=PURPLE, size=11.6)

# ==============================================================================
# Slide 7：Part 2 — 1019 SVM/HW1 與 1109 Git & GitHub 回顧
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
add_header(s7, "PART 2 · 授課教師作業結果檢視與上傳 (35%)", "單元回顧：1019 SVM / HW1 與 1109 Git & GitHub", 7, PURPLE)

add_rect(s7, 0.65, 1.50, 5.80, 4.95, CARD_BG, BORDER_C, rounded=True)
add_rect(s7, 0.65, 1.50, 5.80, 0.14, PURPLE)
add_text(s7, 0.92, 1.80, 5.25, 0.42, "1019 SVM / HW1（本地已完成 · 待補上傳）", size=15.5, color=PURPLE, bold=True)
add_bullets(s7, 0.92, 2.38, 5.25, 3.7, [
    ("作業檔案", "hw1/HW1_412422050.R 與 4 版報告（v1–v4）。"),
    ("分析資料", "Breast Cancer Wisconsin 良性/惡性二元分類。"),
    ("關鍵技術", "70/30 分層切分、僅以訓練集進行標準化與 PCA（保留 95% 變異）。"),
    ("模型涵蓋", "LDA（Raw / PCA）、QDA（Raw / PCA）、Linear SVM、RBF SVM。"),
    ("學習收穫", "建立「防資料洩漏」習慣，並理解醫療情境中惡性 M 的 Sensitivity / FN 比單看 Accuracy 更關鍵。"),
], size=12, space_after=10, lead_color=PURPLE)

add_rect(s7, 6.88, 1.50, 5.80, 4.95, CARD_BG, BORDER_C, rounded=True)
add_rect(s7, 6.88, 1.50, 5.80, 0.14, TEAL)
add_text(s7, 7.15, 1.80, 5.25, 0.42, "1109 Git & GitHub（✅ 已上傳：git-tutorial）", size=15.5, color=TEAL, bold=True)
add_bullets(s7, 7.15, 2.38, 5.25, 3.7, [
    ("Repo 連結", "github.com/Youwei04/git-tutorial"),
    ("上傳內容", "index.html、fih.jpg、git-logo.jpg。"),
    ("學習重點", "掌握 init / add / commit / push 版本控制流程，以及透過 GitHub 管理靜態網頁資源。"),
    ("後續串聯", "同日建立個人同名倉庫 Youwei04/Youwei04 撰寫數位簡歷 README，作為本學期所有作業的統一入口。"),
], size=12, space_after=12, lead_color=TEAL)

# ==============================================================================
# Slide 8：Part 2 — 1116 集成學習 (已上傳)
# ==============================================================================
s8 = prs.slides.add_slide(BLANK)
add_header(s8, "PART 2 · 授課教師作業結果檢視與上傳 (35%)", "單元回顧：1116 集成學習（✅ 已上傳至 GitHub）", 8, PURPLE)

add_rect(s8, 0.65, 1.50, 5.45, 4.45, CARD_BG, BORDER_C, rounded=True)
add_text(s8, 0.92, 1.75, 4.9, 0.42, "Repo：ML1116_Ensemble-Learning", size=15.5, color=PURPLE, bold=True)
add_bullets(s8, 0.92, 2.32, 4.9, 3.3, [
    ("1116v1.R", "課堂上機實作 R 腳本，練習 Random Forest 與集成模型建立與評估。"),
    ("ML1116_Ensemble Learning.rmd", "以 R Markdown 整合程式碼、圖表與文字分析，建立動態報告習慣。"),
    ("README.md", "標註主題「Ensemble learning」與課堂截圖上傳紀錄。"),
    ("更新日期", "2026-11-16（課堂當日即時完成版本上傳）。"),
], size=12.5, space_after=11, lead_color=PURPLE)

add_rect(s8, 6.45, 1.50, 6.23, 4.45, TEAL_LT, rounded=True)
add_rect(s8, 6.45, 1.50, 0.09, 4.45, TEAL)
add_text(s8, 6.75, 1.75, 5.6, 0.42, "核心學習與期末專題連結", size=15.5, color=NAVY, bold=True)
add_bullets(s8, 6.75, 2.32, 5.6, 3.3, [
    ("Bagging (Random Forest)", "透過 Bootstrap 有放回抽樣與節點隨機特徵子集（mtry）降低單棵決策樹的高變異性，並能由 OOB 誤差內部估計表現。"),
    ("Boosting (XGBoost)", "以梯度提升序列修正前輪殘差，配合學習率（eta）與子抽樣防止過擬合。"),
    ("延伸應用", "已將相同雙模型框架與「正規化特徵重要性比較圖」完整遷移至本次 Breast Cancer 自主分析（Slide 21–22）。"),
], size=12.5, space_after=11, lead_color=TEAL)

add_callout(s8, 0.65, 6.12, 12.03, 0.66, "優化建議：",
            "未來可將課堂產出之 HTML 報告與關鍵結果圖檔一併加入該 Repo，並於 README 補上環境套件版本與模型效能摘要表。",
            bg=ORANGE_LT, accent=ORANGE, size=11.5)

# ==============================================================================
# Slide 9：Part 2 — W12 遞迴神經網路 RNN (已上傳)
# ==============================================================================
s9 = prs.slides.add_slide(BLANK)
add_header(s9, "PART 2 · 授課教師作業結果檢視與上傳 (35%)", "單元回顧：W12 遞迴神經網路 — 30 分鐘血糖預測（✅ 已上傳）", 9, PURPLE)

add_img_path(s9, os.path.join(W12_DIR, "w12_fig3_forecast.png"), 0.55, 1.42, 7.20, 4.55)

w12_df = pd.DataFrame([
    ["Naive (persistence)", "13.98", "9.99", "0"],
    ["SimpleRNN", "12.02", "8.21", "1,121"],
    ["LSTM", "12.11", "8.20", "4,385"],
    ["GRU（最佳）", "11.40", "7.72", "3,393"],
], columns=["模型", "RMSE", "MAE", "參數量"])

add_text(s9, 8.00, 1.48, 4.7, 0.36, "測試集效能比較（mg/dL）", size=13, color=NAVY, bold=True)
add_styled_table(s9, 8.00, 1.90, 4.68, 2.05, w12_df,
                 col_widths=[1.88, 0.90, 0.90, 1.00], font_size=10.5, header_color=PURPLE)

add_rect(s9, 8.00, 4.18, 4.68, 1.85, CARD_BG, BORDER_C, rounded=True)
add_text(s9, 8.22, 4.34, 4.25, 0.36, "Repo：ML1130_RNN（已上傳 6 檔）", size=12.5, color=PURPLE, bold=True)
add_text(s9, 8.22, 4.76, 4.25, 1.15,
         "含 .ipynb、Colab PDF、3 張結果圖與 week12_rnn.md。\n資料為 14 天模擬 CGM（訓練 10 / 驗證 2 / 測試 2 天），以過去 120 分鐘預測 30 分鐘後血糖。",
         size=11, color=SLATE, line_spacing=1.35)

add_callout(s9, 0.65, 6.12, 12.03, 0.66, "統計解讀：",
            "GRU 表現最佳（RMSE 11.40，較 Naive 基準 13.98 降低約 18.5%），且參數量少於 LSTM，展現中短序列預測上較佳的參數效率；提醒可補填 week12_rnn.md 末尾的「我的觀察」。",
            bg=TEAL_LT, accent=TEAL, size=11.3)

# ==============================================================================
# Slide 10：Part 2 — W15 傳統時間序列 vs RNN (本地完成待補上傳)
# ==============================================================================
s10 = prs.slides.add_slide(BLANK)
add_header(s10, "PART 2 · 授課教師作業結果檢視與上傳 (35%)", "單元回顧：W15 傳統時間序列 vs. RNN — CO₂ 五年預測（待補上傳）", 10, PURPLE)

add_img_path(s10, os.path.join(W15_DIR, "w15_fig4_compare.png"), 0.55, 1.42, 7.15, 4.55)

w15_df = pd.DataFrame([
    ["SARIMA(1,1,1)(0,1,1)12", "0.945", "0.850", "0.678"],
    ["LSTM (recursive)", "1.731", "1.558", "1.244"],
    ["Drift", "3.208", "2.698", "2.154"],
    ["Seasonal naive", "5.727", "5.159", "4.119"],
    ["Naive", "6.188", "5.504", "4.394"],
], columns=["模型 (最後 60 個月測試)", "RMSE", "MAE", "MASE"])

add_text(s10, 7.95, 1.48, 4.75, 0.36, "Mauna Loa CO₂ 測試期比較", size=13, color=NAVY, bold=True)
add_styled_table(s10, 7.95, 1.90, 4.73, 2.35, w15_df,
                 col_widths=[2.23, 0.83, 0.83, 0.84], font_size=10, header_color=PURPLE)

add_rect(s10, 7.95, 4.45, 4.73, 1.55, ORANGE_LT, rounded=True)
add_rect(s10, 7.95, 4.45, 0.09, 1.55, ORANGE)
add_text(s10, 8.20, 4.62, 4.30, 0.36, "上傳前檢核待辦", size=12.5, color=ORANGE, bold=True)
add_text(s10, 8.20, 5.02, 4.30, 0.85,
         "補填 week15_ts_vs_rnn.md 的姓名、學號與反思段落，並建立 ML_W15_TS_vs_RNN repo 上傳。",
         size=11, color=NAVY, line_spacing=1.35)

add_callout(s10, 0.65, 6.12, 12.03, 0.66, "核心洞見：",
            "對具強線性趨勢與穩定季節週期（S=12）的單變量月資料，SARIMA RMSE (0.945) 顯著優於遞迴式 LSTM (1.731)，證明「並非越複雜的深度學習就一定越好」。",
            bg=TEAL_LT, accent=TEAL, size=11.3)

# ==============================================================================
# Slide 11：Part 3 轉場 — 自主資料分析地圖 (15%)
# ==============================================================================
s11 = prs.slides.add_slide(BLANK)
add_header(s11, "PART 3 · 額外自主資料分析 (15%)", "Breast Cancer Wisconsin 完整分析流程地圖", 11, ORANGE)

stages = [
    ("01", "Metadata & 清洗", "釐清 33 欄結構\n移除全空欄與 id\n辨析真實 0 值", TEAL),
    ("02", "探索分析 EDA", "類別分布檢查\n組間差異統計檢定\n相關熱圖與共線性", NAVY),
    ("03", "降維視覺化", "PCA 線性解釋\nt-SNE 局部鄰居\nUMAP 整體兼顧", PURPLE),
    ("04", "非監督式集群", "K-means & Ward.D2\n標準化敏感度對照\n事後對照診斷標籤", ORANGE),
    ("05", "監督式模型比較", "70/30 防洩漏切分\n11 種模型同場評估\n重點監控漏診 FN", TEAL),
]
for idx, (num, stitle, desc, clr) in enumerate(stages):
    sx = 0.65 + idx * 2.46
    add_rect(s11, sx, 1.85, 2.22, 3.35, CARD_BG, BORDER_C, rounded=True)
    add_rect(s11, sx, 1.85, 2.22, 0.14, clr)
    add_text(s11, sx + 0.2, 2.15, 1.8, 0.55, num, size=26, color=clr, bold=True)
    add_text(s11, sx + 0.2, 2.80, 1.85, 0.45, stitle, size=14.5, color=NAVY, bold=True)
    add_text(s11, sx + 0.2, 3.35, 1.85, 1.5, desc, size=12, color=SLATE, line_spacing=1.45)

add_callout(s11, 0.65, 5.65, 12.03, 0.92, "可重現交付物：",
            "已撰寫附逐行中文註解之 breast_cancer_analysis.Rmd 並成功編譯為 HTML 報告；全流程固定 set.seed(2026)，產出 19 張高解析圖表與 8 份 CSV 報表。",
            bg=ORANGE_LT, accent=ORANGE, size=11.8)

# ==============================================================================
# Slide 12：Part 3 — Metadata 總覽（一）
# ==============================================================================
s12 = prs.slides.add_slide(BLANK)
add_header(s12, "PART 3 · 自主分析 (15%) · Metadata", "資料來源、樣本結構與病理診斷標籤分布", 12, ORANGE)

meta_kpis = [
    ("569 筆", "乳房腫塊樣本 (Rows)", NAVY),
    ("33 → 31 欄", "原始 → 清洗後欄位", TEAL),
    ("357 (62.7%)", "B：良性 Benign", TEAL),
    ("212 (37.3%)", "M：惡性 Malignant", ORANGE),
]
for i, (val, lbl, clr) in enumerate(meta_kpis):
    kx = 0.65 + i * 2.98
    add_rect(s12, kx, 1.38, 2.75, 1.15, CARD_BG, BORDER_C, rounded=True)
    add_text(s12, kx, 1.52, 2.75, 0.50, val, size=22, color=clr, bold=True, align=PP_ALIGN.CENTER)
    add_text(s12, kx, 2.04, 2.75, 0.35, lbl, size=11, color=SLATE, align=PP_ALIGN.CENTER)

add_img_fit(s12, "fig02_class_distribution.png", 0.65, 2.75, 6.25, 4.0)

add_rect(s12, 7.20, 2.85, 5.48, 3.70, CARD_BG, BORDER_C, rounded=True)
add_text(s12, 7.45, 3.05, 5.0, 0.4, "資料背景與分析定位", size=15, color=NAVY, bold=True)
add_bullets(s12, 7.45, 3.55, 4.95, 2.8, [
    ("資料來源", "美國威斯康辛大學醫院細針抽吸活檢（FNA）數位化影像量測。"),
    ("觀測單位", "每一列代表一位病患的單一乳房腫塊特徵紀錄。"),
    ("目標變數", "diagnosis（B = 良性，M = 惡性），屬二元分類問題。"),
    ("輕度不平衡", "良性多於惡性，建模須採分層切分並以「惡性 M」為陽性指標。"),
], size=12.5, space_after=10)

# ==============================================================================
# Slide 13：Part 3 — Metadata 總覽（二）30 個特徵結構
# ==============================================================================
s13 = prs.slides.add_slide(BLANK)
add_header(s13, "PART 3 · 自主分析 (15%) · Metadata", "10 種細胞核幾何指標 × 3 大統計量 = 30 個特徵", 13, ORANGE)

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

add_styled_table(s13, 0.65, 1.38, 12.03, 4.45, feat_meta,
                 col_widths=[2.25, 3.65, 3.55, 2.58], font_size=11)

add_callout(s13, 0.65, 6.02, 12.03, 0.78, "統計量意義：",
            "每個核心指標分別計算平均值（mean）、標準誤（se）與最差值（worst，最大三個觀測值之平均），共構成 30 個連續數值輸入特徵（id 識別欄不納入建模）。",
            bg=TEAL_LT, accent=TEAL, size=11.5)

# ==============================================================================
# Slide 14：Part 3 — 資料清洗（一）
# ==============================================================================
s14 = prs.slides.add_slide(BLANK)
add_header(s14, "PART 3 · 自主分析 (15%) · 資料清洗", "清洗流程稽核：移除尾端逗號空白欄與識別碼", 14, ORANGE)

add_styled_table(s14, 0.65, 1.35, 12.03, 2.35, cleaning_df,
                 col_widths=[3.45, 0.95, 0.95, 6.68], font_size=10.5)

add_img_fit(s14, "fig01_cleaning_missing.png", 0.65, 3.90, 7.65, 2.95)

add_rect(s14, 8.55, 3.95, 4.13, 2.80, ORANGE_LT, rounded=True)
add_rect(s14, 8.55, 3.95, 0.09, 2.80, ORANGE)
add_text(s14, 8.80, 4.12, 3.70, 0.38, "為何不能把 0 當成缺失值？", size=14, color=ORANGE, bold=True)
add_text(s14, 8.80, 4.58, 3.70, 1.95,
         "concavity_* 與 concave points_* 各有 13 筆 0 值。\n\n在幾何學上，光滑且無凹陷的凸形細胞核（多為良性樣本），凹陷度與凹點數本來就等於 0！\n\n若誤判為缺失並強行插補，反而會抹除關鍵良性訊號。",
         size=11.5, color=NAVY, line_spacing=1.32)

# ==============================================================================
# Slide 15：Part 3 — 資料清洗（二）缺失填補策略、尺度與 IQR
# ==============================================================================
s15 = prs.slides.add_slide(BLANK)
add_header(s15, "PART 3 · 自主分析 (15%) · 資料清洗", "缺失值填補機制、巨大尺度差異與 IQR 離群值", 15, ORANGE)

scale_top = scale_df.head(6)[["feature", "min_val", "median_val", "sd_val", "max_val", "iqr_outlier_n"]].copy()
scale_top.columns = ["特徵名稱", "最小值", "中位數", "標準差", "最大值", "IQR 離群數"]
add_text(s15, 0.65, 1.32, 6.8, 0.35, "表：標準差前 6 大特徵尺度與 IQR 離群值筆數", size=12.5, color=NAVY, bold=True)
add_styled_table(s15, 0.65, 1.72, 7.15, 3.10, scale_top,
                 col_widths=[1.95, 0.95, 0.95, 0.95, 1.05, 1.30], font_size=10.5)

add_rect(s15, 8.08, 1.72, 4.60, 3.10, CARD_BG, BORDER_C, rounded=True)
add_text(s15, 8.30, 1.90, 4.2, 0.38, "防洩漏缺失值填補示範", size=14, color=TEAL, bold=True)
add_text(s15, 8.30, 2.34, 4.2, 2.30,
         "本資料集清洗後真實 NA = 0 筆。\n\n為因應未來新進臨床資料可能缺漏，Rmd 中已實作防洩漏填補函數：\nimpute_median_from_train()\n\n• 僅用「訓練集」估計各欄中位數\n• 再套用至訓練集與測試集\n• 嚴格避免測試集分布洩漏",
         size=11.5, color=NAVY, line_spacing=1.35)

add_callout(s15, 0.65, 5.15, 12.03, 1.42, "清洗決策總結：",
            "1) 尺度差異高達數萬倍（area_worst SD ≈ 569 vs. smoothness_se ≈ 0.003）→ 距離型演算法必須進行 Z-score 標準化，監督式模型僅以訓練集參數轉換測試集。\n2) IQR 離群值保留：極端大腫瘤與高凹陷樣本多屬於真實惡性個案，不可任意刪除以免低估臨床風險。",
            bg=TEAL_LT, accent=TEAL, size=11.8)

# ==============================================================================
# Slide 16：Part 3 — EDA 箱形圖與統計檢定
# ==============================================================================
s16 = prs.slides.add_slide(BLANK)
add_header(s16, "PART 3 · 自主分析 (15%) · EDA", "良性 vs. 惡性關鍵特徵分布差異與統計檢定", 16, ORANGE)

add_img_fit(s16, "fig03_eda_boxplots.png", 0.55, 1.32, 8.40, 5.30)

add_rect(s16, 9.15, 1.45, 3.53, 4.95, CARD_BG, BORDER_C, rounded=True)
add_text(s16, 9.38, 1.65, 3.1, 0.4, "Top 5 差異檢定摘要", size=14, color=NAVY, bold=True)
top5_txt = [f"{r['feature']}\n  B={r['mean_B']} | M={r['mean_M']} (t={r['welch_t']})"
            for _, r in tests_df.head(5).iterrows()]
add_text(s16, 9.38, 2.15, 3.12, 3.0, "\n".join(top5_txt), size=10.2, color=SLATE, line_spacing=1.32)
add_rect(s16, 9.38, 5.20, 3.08, 0.02, BORDER_C)
add_text(s16, 9.38, 5.34, 3.08, 0.90,
         "統計意義：上述特徵經 Bonferroni 校正之 Wilcoxon p < 0.001，惡性細胞核普遍更大且凹陷更明顯。",
         size=10.5, color=TEAL, bold=True, line_spacing=1.3)

# ==============================================================================
# Slide 17：Part 3 — EDA 密度分布與相關性熱圖
# ==============================================================================
s17 = prs.slides.add_slide(BLANK)
add_header(s17, "PART 3 · 自主分析 (15%) · EDA", "核密度重疊度與 30 × 30 相關性共線結構", 17, ORANGE)

add_img_fit(s17, "fig04_eda_density.png", 0.55, 1.38, 6.25, 4.10)
add_img_fit(s17, "fig05_correlation_heatmap.png", 6.90, 1.32, 5.88, 4.45)

add_callout(s17, 0.65, 5.88, 12.03, 0.88, "統計解讀：",
            "concave_points_mean 分離度最高而 texture_mean 重疊較多，需仰賴多變數模型；熱圖顯示 radius / perimeter / area 彼此高度正相關（r > 0.90），屬典型共線性，直接支持 PCA 降維。",
            bg=CARD_BG, accent=NAVY, size=11.5)

# ==============================================================================
# Slide 18：Part 3 — PCA Scree Plot & Loadings
# ==============================================================================
s18 = prs.slides.add_slide(BLANK)
add_header(s18, "PART 3 · 自主分析 (15%) · 降維視覺化", "PCA 主成分分析：解釋變異比例與特徵載荷量", 18, ORANGE)

add_img_fit(s18, "fig06_pca_scree.png", 0.55, 1.38, 6.15, 4.20)
add_img_fit(s18, "fig08_pca_loadings.png", 6.80, 1.38, 6.00, 4.20)

add_callout(s18, 0.65, 5.82, 12.03, 0.94, "PCA 核心結論：",
            "前兩主成分即捕捉約 63% 總變異，前 10 個主成分即可累積超過 95% 變異（將 30 維壓縮至三分之一）。PC1 反映「細胞核大小與凹陷嚴重度」，PC2 刻畫「邊界複雜度與平滑度」。",
            bg=TEAL_LT, accent=TEAL, size=11.6)

# ==============================================================================
# Slide 19：Part 3 — t-SNE / UMAP 與三法並排比較
# ==============================================================================
s19 = prs.slides.add_slide(BLANK)
add_header(s19, "PART 3 · 自主分析 (15%) · 降維視覺化", "三種降維並排比較：PCA vs. t-SNE vs. UMAP", 19, ORANGE)

add_img_fit(s19, "fig10_dimred_comparison.png", 0.65, 1.30, 12.03, 3.30)

dr_tbl = pd.DataFrame([
    ["PCA", "線性", "全域變異", "是（穩定）", "可直接做模型前處理", "可信"],
    ["t-SNE", "非線性", "局部鄰居", "否（隨種子變）", "僅視覺化（勿過度解讀距離大小）", "不可當真"],
    ["UMAP", "非線性", "局部為主兼顧全域", "大致（隨機）", "可用於大資料與前處理", "相對參考"],
], columns=["方法", "類型", "主要保留", "可重現性", "實務定位", "群間距離"])
add_styled_table(s19, 0.65, 4.78, 12.03, 1.88, dr_tbl,
                 col_widths=[1.30, 1.20, 2.25, 1.85, 3.53, 1.90], font_size=10.8)

# ==============================================================================
# Slide 20：Part 3 — 非監督式集群
# ==============================================================================
s20 = prs.slides.add_slide(BLANK)
add_header(s20, "PART 3 · 自主分析 (15%) · 非監督式集群", "K-means (K=2) 與 Ward.D2 樹狀圖（完全遮蔽標籤）", 20, ORANGE)

add_img_fit(s20, "fig11_kmeans_elbow_sil.png", 0.55, 1.38, 6.20, 3.65)
add_img_fit(s20, "fig12_hclust_dendrogram.png", 6.85, 1.38, 5.90, 3.65)

km_disp = km_tab.reset_index()
km_disp.columns = ["K-means 群", "B", "M"]
add_styled_table(s20, 0.65, 5.25, 3.15, 1.35, km_disp, col_widths=[1.45, 0.85, 0.85], font_size=10.5)

hc_disp = hc_tab.reset_index()
hc_disp.columns = ["Ward.D2 群", "B", "M"]
add_styled_table(s20, 4.05, 5.25, 3.15, 1.35, hc_disp, col_widths=[1.45, 0.85, 0.85], font_size=10.5)

add_callout(s20, 7.45, 5.25, 5.23, 1.35, "核心結論：",
            f"候選 K=2..6 中以 K=2 輪廓係數最高 ({k_df.iloc[0]['Mean_Silhouette']:.4f})；不輸入 diagnosis 仍高度對應良/惡性群體（提醒：群號不等於診斷標籤）。",
            bg=TEAL_LT, accent=TEAL, size=11)

# ==============================================================================
# Slide 21：Part 3 — 決策樹剪枝與集成學習重要性
# ==============================================================================
s21 = prs.slides.add_slide(BLANK)
add_header(s21, "PART 3 · 自主分析 (15%) · 監督式分類", "1-SE 後剪枝決策樹規則 & RF / XGBoost 特徵重要性", 21, ORANGE)

add_img_fit(s21, "fig14_dt_tree.png", 0.55, 1.40, 6.05, 4.25)
add_img_fit(s21, "fig16_importance_rf_xgb.png", 6.72, 1.40, 6.05, 4.25)

add_callout(s21, 0.65, 5.88, 12.03, 0.88, "可解釋性 vs. 預測貢獻：",
            "1-SE 後剪枝樹保留最簡潔之臨床判斷規則（左圖）；RF 與 XGBoost 皆高度依賴 concave_points_worst、perimeter_worst、area_worst 等 worst 指標（非因果推論）。",
            bg=CARD_BG, accent=NAVY, size=11.5)

# ==============================================================================
# Slide 22：Part 3 — 11 種分類模型總比較 & ROC
# ==============================================================================
s22 = prs.slides.add_slide(BLANK)
add_header(s22, "PART 3 · 自主分析 (15%) · 監督式分類", "獨立測試集全模型總比較（惡性 M 為陽性）", 22, ORANGE)

add_img_fit(s22, "fig18_roc_curves.png", 0.55, 1.32, 6.15, 3.65)
add_img_fit(s22, "fig19_confusion_matrices.png", 6.80, 1.32, 6.00, 3.65)

m_disp = metrics_df.head(6)[["Model", "Accuracy", "Sensitivity", "Specificity", "F1_Score", "ROC_AUC", "FN_Count", "FP_Count"]].copy()
m_disp.columns = ["模型 (Top 6)", "Accuracy", "Sensitivity", "Specificity", "F1", "ROC-AUC", "FN 漏診", "FP 誤報"]
add_styled_table(s22, 0.65, 5.10, 12.03, 1.82, m_disp,
                 col_widths=[2.15, 1.35, 1.45, 1.45, 1.25, 1.38, 1.50, 1.50], font_size=10)

# ==============================================================================
# Slide 23：Part 4 — 授課教師問答準備（一）
# ==============================================================================
s23 = prs.slides.add_slide(BLANK)
add_header(s23, "PART 4 · 授課教師問答準備 (10%)", "預期提問與核心回應（一）：GitHub 管理與課堂方法", 23, NAVY)

qa1 = [
    ("Q1：為什麼 W15 的 SARIMA 表現會勝過深度學習 LSTM？",
     "Mauna Loa CO₂ 具高度規律的線性趨勢與固定季節週期（S=12），樣本僅數百期。SARIMA 直接對趨勢差分與季節結構建模，參數少、不易過擬合，測試期 RMSE 0.945 優於 LSTM 1.731。"),
    ("Q2：W12 血糖預測中，為什麼 GRU 比 LSTM 表現略好？",
     "教學用 CGM 資料共 14 天且輸入視窗僅 120 分鐘（24 步），屬短中序列。GRU 參數量（3,393）較 LSTM（4,385）精簡，在小樣本上更不易過擬合，故 RMSE 11.40 最低。"),
    ("Q3：GitHub 尚有未上傳的作業，後續如何規劃補齊？",
     "目前已完成盤點：1019 SVM/HW1、W15 時序比較及本期末 Breast Cancer 專案皆已備妥，報告後將依命名規範推上 GitHub，並補寫 week12_rnn.md 的反思與個人英文版 README。"),
]
for i, (q, a) in enumerate(qa1):
    qy = 1.48 + i * 1.75
    add_rect(s23, 0.65, qy, 12.03, 1.50, CARD_BG, BORDER_C, rounded=True)
    add_rect(s23, 0.65, qy, 0.10, 1.50, TEAL if i % 2 == 0 else PURPLE)
    add_text(s23, 0.95, qy + 0.14, 11.4, 0.42, q, size=14, color=NAVY, bold=True)
    add_text(s23, 0.95, qy + 0.60, 11.4, 0.78, f"建議回答：{a}", size=12, color=SLATE, line_spacing=1.32)

# ==============================================================================
# Slide 24：Part 4 — 授課教師問答準備（二）
# ==============================================================================
s24 = prs.slides.add_slide(BLANK)
add_header(s24, "PART 4 · 授課教師問答準備 (10%)", "預期提問與核心回應（二）：乳癌自主分析與臨床判斷", 24, NAVY)

qa2 = [
    ("Q4：為何乳癌資料集有 13 筆 0 值卻不做插補？",
     "這些 0 值集中於 concavity_* 與 concave points_*。幾何上光滑凸形細胞核本來就沒有凹陷，屬真實有效測量值；若誤作缺失插補反而會破壞區辨良惡性的關鍵訊號。"),
    ("Q5：SVM_RBF 準確率最高 (98.82%)，為何也高度關注 QDA_Raw？",
     "在乳癌篩檢中「惡性漏診（FN）」風險遠高於誤報（FP）。QDA_Raw 達成 Sensitivity = 100%（0 筆 FN）且 AUC = 0.9993；實務可依醫療成本在兩者間權衡或調降預測閾值。"),
    ("Q6：本專題為何沒有套用 CNN 或 RNN？",
     "archive/data.csv 屬於橫斷面表格型數值資料（無原始像素矩陣亦無時間順序）。正確原則是依資料型態選方法；但這些特徵源自 FNA 數位影像萃取，在概念上與 CNN 特徵擷取相呼應。"),
]
for i, (q, a) in enumerate(qa2):
    qy = 1.48 + i * 1.75
    add_rect(s24, 0.65, qy, 12.03, 1.50, CARD_BG, BORDER_C, rounded=True)
    add_rect(s24, 0.65, qy, 0.10, 1.50, ORANGE if i % 2 == 0 else NAVY)
    add_text(s24, 0.95, qy + 0.14, 11.4, 0.42, q, size=14, color=NAVY, bold=True)
    add_text(s24, 0.95, qy + 0.60, 11.4, 0.78, f"建議回答：{a}", size=12, color=SLATE, line_spacing=1.32)

# ==============================================================================
# Slide 25：總結與 Q&A
# ==============================================================================
s25 = prs.slides.add_slide(BLANK)
set_bg(s25, DARK_BG)
add_rect(s25, 0, 0, 0.28, 7.5, ORANGE)

add_text(s25, 0.85, 0.75, 10, 0.4, "CONCLUSION  ·  總結與致謝",
         size=13, color=RGBColor(0x5E, 0xEA, 0xD4), bold=True)
add_text(s25, 0.85, 1.18, 11.5, 0.70, "一學期的機器學習旅程：從資料清理到誠實解讀模型",
         size=28, color=WHITE, bold=True)

summary_cards = [
    ("GitHub 數位簡歷 (40%)", "github.com/Youwei04 已整合 5 個公開 Repo，呈現 R / Python / 統計時序與資料分析能力。", TEAL),
    ("課程作業檢視 (35%)", "盤點 5 單元實作：已上傳 3 項核心作業，並誠實列出待補上傳與優化項目。", PURPLE),
    ("自主資料分析 (15%)", "乳癌資料集完成防洩漏 11 模型比較（QDA 0 漏診、SVM_RBF 98.82%），附逐行註解 Rmd。", ORANGE),
]
for i, (ct, cb, clr) in enumerate(summary_cards):
    cx = 0.85 + i * 3.98
    add_rect(s25, cx, 2.25, 3.68, 2.75, RGBColor(0x16, 0x2F, 0x4E), rounded=True)
    add_rect(s25, cx, 2.25, 3.68, 0.12, clr)
    add_text(s25, cx + 0.25, 2.58, 3.18, 0.50, ct, size=15.5, color=WHITE, bold=True)
    add_text(s25, cx + 0.25, 3.22, 3.18, 1.50, cb, size=12.5, color=LIGHT_TXT, line_spacing=1.45)

add_rect(s25, 0.85, 5.55, 11.63, 0.02, RGBColor(0x33, 0x4E, 0x68))
add_text(s25, 0.85, 5.82, 9.2, 0.90,
         "謝謝各位老師聆聽！歡迎提問與指教（Q & A）\n章祐瑋（412422050）  |  chang66346652@gmail.com  |  github.com/Youwei04",
         size=15.5, color=WHITE, bold=True, line_spacing=1.48)
add_text(s25, 10.6, 6.26, 1.9, 0.4, f"{TOTAL:02d} / {TOTAL:02d}",
         size=11, color=LIGHT_TXT, align=PP_ALIGN.RIGHT, bold=True)

prs.save(PPTX_PATH)
print(f"SUCCESS: Saved {len(prs.slides)} slides to {PPTX_PATH}")
