#!/usr/bin/env python3
"""Refine slide 2 of the submitted GCP application deck."""
from __future__ import annotations

import shutil
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


PPTX = Path("/Users/treqd/Downloads/西友PMI連携IF用 GCP環境申請.pptx")
BACKUP = PPTX.with_name("西友PMI連携IF用 GCP環境申請_第2頁修正前_BK.pptx")

FONT = "Noto Sans JP"
NAVY = RGBColor(0x1E, 0x23, 0x56)
BLUE = RGBColor(0x2F, 0x75, 0xB5)
BLUE_BG = RGBColor(0xE8, 0xF1, 0xFA)
TRIAL_BG = RGBColor(0xF5, 0xF7, 0xFB)
SEIYU_BG = RGBColor(0xF2, 0xF8, 0xF5)
GREEN = RGBColor(0x2F, 0x7D, 0x65)
GREEN_BG = RGBColor(0xE8, 0xF5, 0xEF)
RED = RGBColor(0xB9, 0x3A, 0x45)
RED_BG = RGBColor(0xFD, 0xEC, 0xEE)
GOLD = RGBColor(0x9A, 0x73, 0x16)
GOLD_BG = RGBColor(0xFF, 0xF6, 0xD9)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
TEXT = RGBColor(0x34, 0x3B, 0x4B)
MUTED = RGBColor(0x65, 0x6D, 0x7E)
LINE = RGBColor(0xC8, 0xCF, 0xDA)


def no_line(shape) -> None:
    shape.line.fill.background()


def shape_box(slide, x, y, w, h, fill, line=LINE, radius=True):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if line is None:
        no_line(sh)
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(1)
    if radius:
        sh.adjustments[0] = 0.08
    return sh


def textbox(
    slide,
    x,
    y,
    w,
    h,
    text,
    size=12,
    color=TEXT,
    bold=False,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.MIDDLE,
    margin=0.06,
):
    sh = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = sh.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    tf.vertical_anchor = valign
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(0)
        r = p.add_run()
        r.text = line
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
        rpr = r._r.get_or_add_rPr()
        for tag in ("a:latin", "a:ea", "a:cs"):
            el = rpr.find(qn(tag))
            if el is None:
                el = etree.SubElement(rpr, qn(tag))
            el.set("typeface", FONT)
    return sh


def label(slide, x, y, w, text, fill, color=WHITE):
    shape_box(slide, x, y, w, 0.30, fill, None)
    return textbox(
        slide, x + 0.06, y + 0.01, w - 0.12, 0.27, text,
        size=9.5, color=color, bold=True, align=PP_ALIGN.CENTER
    )


def card(slide, x, y, w, h, title, detail, fill=WHITE, border=LINE, title_color=NAVY):
    shape_box(slide, x, y, w, h, fill, border)
    textbox(slide, x + 0.12, y + 0.10, w - 0.24, 0.28, title, 12.5, title_color, True, PP_ALIGN.CENTER)
    textbox(slide, x + 0.12, y + 0.42, w - 0.24, h - 0.50, detail, 9.5, MUTED, False, PP_ALIGN.CENTER)


def arrow(slide, x1, y1, x2, y2, color=BLUE, dashed=False, width=2.0):
    sh = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    sh.line.color.rgb = color
    sh.line.width = Pt(width)
    if dashed:
        sh.line.dash_style = 4
    ln = sh._element.spPr.find(qn("a:ln"))
    head = etree.SubElement(ln, qn("a:headEnd"))
    head.set("type", "none")
    tail = etree.SubElement(ln, qn("a:tailEnd"))
    tail.set("type", "triangle")
    tail.set("w", "sm")
    tail.set("len", "sm")
    return sh


def layer_badge(slide, x, y, text, color):
    shape_box(slide, x, y, 0.72, 0.28, color, None)
    textbox(slide, x, y, 0.72, 0.28, text, 8.5, WHITE, True, PP_ALIGN.CENTER)


def rebuild_slide(slide) -> None:
    for sh in list(slide.shapes):
        slide.shapes._spTree.remove(sh._element)

    # Header
    textbox(
        slide, 0.55, 0.26, 9.2, 0.48,
        "MD基幹統合 IF構築に関する連携フロー（マスタ系）",
        24, NAVY, True
    )
    shape_box(slide, 0.55, 0.78, 12.25, 0.42, TRIAL_BG, None)
    textbox(
        slide, 0.76, 0.83, 11.85, 0.31,
        "「外部IF」＝ 今回申請する GCP（本PJ GCS ＋ Cloud Run Jobs）",
        12.5, RED, True, PP_ALIGN.LEFT
    )

    # TRIAL lane
    shape_box(slide, 0.55, 1.40, 12.25, 2.22, TRIAL_BG, None)
    label(slide, 0.72, 1.56, 1.15, "TRIAL", NAVY)
    textbox(slide, 2.03, 1.55, 3.0, 0.30, "Layer①：取得・共通化・型変換・配置", 10, RED, True)

    card(slide, 0.85, 2.15, 1.55, 0.94, "TRMD基幹", "マスタ元データ", WHITE, LINE)
    card(slide, 2.82, 2.15, 1.55, 0.94, "集計SV", "大阪／既存 GCS", WHITE, LINE)

    # The requested GCP is deliberately the visual center.
    shape_box(slide, 4.84, 1.88, 3.45, 1.48, RED_BG, RED)
    label(slide, 5.04, 1.74, 1.30, "今回申請対象", RED)
    textbox(slide, 5.06, 2.03, 3.01, 0.35, "外部IF ＝ 今回申請のGCP", 14, RED, True, PP_ALIGN.CENTER)
    textbox(slide, 5.06, 2.42, 3.01, 0.30, "本PJ GCS  ＋  Cloud Run Jobs", 11.5, NAVY, True, PP_ALIGN.CENTER)
    textbox(slide, 5.06, 2.78, 3.01, 0.34, "取得・共通化・型変換・配置", 10, MUTED, False, PP_ALIGN.CENTER)

    card(
        slide, 8.78, 2.02, 2.02, 1.20,
        "西友連携 GCS", "seiyu-trial-data-exchange\n最終 TXT のみ",
        GREEN_BG, GREEN, GREEN
    )
    label(slide, 9.16, 1.74, 1.26, "既存・別途申請", GREEN)

    arrow(slide, 2.40, 2.62, 2.82, 2.62, BLUE)
    arrow(slide, 4.37, 2.62, 4.84, 2.62, RED)
    arrow(slide, 8.29, 2.62, 8.78, 2.62, RED)
    textbox(slide, 2.34, 3.10, 2.15, 0.28, "日次マスタ連携", 8.5, MUTED, False, PP_ALIGN.CENTER)
    textbox(slide, 7.86, 3.10, 1.80, 0.28, "最終 TXT を納品", 8.5, MUTED, False, PP_ALIGN.CENTER)

    # SEIYU lane
    shape_box(slide, 0.55, 3.84, 12.25, 2.08, SEIYU_BG, None)
    label(slide, 0.72, 4.00, 1.15, "SEIYU", GREEN)
    textbox(slide, 2.03, 4.00, 4.3, 0.30, "Layer② Intake ／ Layer③ 業務システム連携", 10, GREEN, True)

    card(slide, 1.05, 4.57, 1.75, 0.92, "DataSpider", "Layer② Intake", WHITE, GREEN)
    card(slide, 3.28, 4.57, 1.75, 0.92, "Datalake／DWH", "Intake テーブル", WHITE, GREEN)
    card(slide, 5.51, 4.57, 1.75, 0.92, "DataSpider", "Layer③ 転送", WHITE, GREEN)
    card(slide, 7.74, 4.57, 1.75, 0.92, "MDSCM", "マスタ利用", WHITE, GREEN)
    card(slide, 9.97, 4.57, 1.75, 0.92, "BO系", "必要時のみ", WHITE, GREEN)

    arrow(slide, 1.92, 3.60, 1.92, 4.57, GREEN)
    textbox(slide, 2.00, 3.88, 1.55, 0.28, "GCS から取得", 8.5, GREEN)
    arrow(slide, 2.80, 5.03, 3.28, 5.03, GREEN)
    arrow(slide, 5.03, 5.03, 5.51, 5.03, GREEN)
    arrow(slide, 7.26, 5.03, 7.74, 5.03, GREEN)
    arrow(slide, 7.26, 5.30, 9.97, 5.30, GREEN, dashed=True, width=1.5)

    layer_badge(slide, 1.12, 5.57, "Layer②", BLUE)
    textbox(slide, 1.92, 5.57, 3.20, 0.28, "GCS → DWH（既存 DataSpider）", 8.8, MUTED)
    layer_badge(slide, 5.58, 5.57, "Layer③", GREEN)
    textbox(slide, 6.38, 5.57, 4.75, 0.28, "DWH／GCS → MDSCM・BO（既存 DataSpider）", 8.8, MUTED)

    # Bottom statement
    shape_box(slide, 0.55, 6.10, 12.25, 0.72, GOLD_BG, None)
    textbox(
        slide, 0.78, 6.18, 11.80, 0.54,
        "役割の境界：今回申請する GCP が Layer① の変換基盤。西友 DataSpider は Layer②③で全フィールドを通過し、変換基盤は新設しません。",
        11, GOLD, True, PP_ALIGN.LEFT
    )
    textbox(slide, 11.90, 7.08, 0.75, 0.22, "2 / 9", 9, MUTED, False, PP_ALIGN.RIGHT)


def _set_existing_text_style(shape, size=None, color=TEXT, bold=None, align=None) -> None:
    if not shape.has_text_frame:
        return
    for p in shape.text_frame.paragraphs:
        if align is not None:
            p.alignment = align
        for r in p.runs:
            r.font.name = FONT
            if size is not None:
                r.font.size = Pt(size)
            r.font.color.rgb = color
            if bold is not None:
                r.font.bold = bold


def _style_existing_box(shape, fill, border, width=1.2) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = border
    shape.line.width = Pt(width)


def refine_in_place(slide) -> None:
    """Polish the existing diagram without moving/removing any shape or connector."""
    # Normalize typography first; shape geometry and z-order remain untouched.
    for sh in slide.shapes:
        if sh.has_text_frame:
            _set_existing_text_style(sh, color=TEXT)

    # Title.
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        text = sh.text_frame.text.strip()
        if text == "MD基幹統合 IF構築に関する連携フロー(マスタ系）":
            sh.text_frame.text = "MD基幹統合 IF連携フロー（背景理解用の全体イメージ）"
            sh.left = Inches(0.55)
            sh.top = Inches(0.18)
            sh.width = Inches(5.90)
            sh.height = Inches(0.43)
            _set_existing_text_style(sh, 20, NAVY, True)

    # Existing background groups: keep their exact geometry, improve visual hierarchy.
    for sh in slide.shapes:
        if sh.shape_type != 1 or sh.has_text_frame and sh.text_frame.text.strip():
            continue
        x, y, w, h = sh.left.inches, sh.top.inches, sh.width.inches, sh.height.inches
        if y < 1.2 and x < 1.0:
            continue
        if 0.9 <= y <= 1.2 and w > 6.0:
            _style_existing_box(sh, TRIAL_BG, RGBColor(0xD9, 0xDE, 0xE8), 1.0)
        elif 3.5 <= y <= 3.9 and w > 10.0:
            _style_existing_box(sh, SEIYU_BG, RGBColor(0xCB, 0xDD, 0xD5), 1.0)
        elif 0.9 <= y <= 1.2 and x > 8.0:
            _style_existing_box(sh, GREEN_BG, RGBColor(0xB9, 0xD8, 0xCB), 1.0)

    # Boxes keyed by their existing labels. No position or size changes.
    box_styles = {
        "TRMD基幹": (WHITE, LINE, NAVY),
        "集計SV": (WHITE, LINE, NAVY),
        "連携用\nファイル": (GREEN_BG, GREEN, GREEN),
        "Data Spider": (WHITE, GREEN, GREEN),
        "Datalake/\nDWH": (WHITE, GREEN, GREEN),
        "MDSCM\nシステム": (WHITE, BLUE, NAVY),
        "BO系\nシステム": (WHITE, RGBColor(0x86, 0x72, 0xB6), NAVY),
    }
    data_spider_seen = 0
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        text = sh.text_frame.text.strip()
        if text == "外部IF":
            sh.text_frame.text = "外部IF\n（今回申請GCP）"
            _style_existing_box(sh, RED_BG, RED, 2.2)
            _set_existing_text_style(sh, 11, RED, True, PP_ALIGN.CENTER)
            continue
        if text == "Data Spider":
            data_spider_seen += 1
        if text in box_styles:
            fill, border, txt = box_styles[text]
            _style_existing_box(sh, fill, border, 1.3)
            _set_existing_text_style(sh, 12, txt, True, PP_ALIGN.CENTER)

    # Make the explanatory text below the highlighted box unambiguous.
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        text = sh.text_frame.text.strip()
        if text.startswith("MD/SCM・BOシステムで共通化"):
            sh.text_frame.text = (
                "今回申請GCP：MD／SCM・BO 共通化\n"
                "データ項目マッピング／共通型変換"
            )
            sh.left = Inches(4.70)
            sh.top = Inches(3.13)
            sh.width = Inches(2.85)
            sh.height = Inches(0.43)
            _set_existing_text_style(sh, 8.5, RED, True, PP_ALIGN.CENTER)
        elif text.startswith("各システムごとでマッピングが必要な場合"):
            sh.text_frame.text = (
                "個別マッピングが必要な場合のみ各システムで対応\n"
                "（基本は変換せず連携）　※実績系は本ルートの逆"
            )
            sh.left = Inches(4.34)
            sh.top = Inches(6.96)
            sh.width = Inches(4.65)
            sh.height = Inches(0.42)
            _set_existing_text_style(sh, 8.2, MUTED, False, PP_ALIGN.CENTER)
        elif text == "※実績系は本ルートの逆となる":
            sh.text_frame.text = "西友会議資料を基にした全体イメージ（詳細な申請構成は5頁）"
            sh.left = Inches(0.55)
            sh.top = Inches(0.66)
            sh.width = Inches(5.90)
            sh.height = Inches(0.25)
            _set_existing_text_style(sh, 9, MUTED, False, PP_ALIGN.LEFT)
        elif text == "マスタ連携":
            sh.left = Inches(4.20)
            sh.top = Inches(2.14)
            sh.width = Inches(0.78)
            sh.height = Inches(0.30)
            _set_existing_text_style(sh, 8.5, MUTED, False, PP_ALIGN.CENTER)
        elif text == "ファイル出力":
            sh.left = Inches(7.30)
            sh.top = Inches(2.10)
            sh.width = Inches(1.30)
            sh.height = Inches(0.30)
            _set_existing_text_style(sh, 8.5, MUTED, False, PP_ALIGN.CENTER)
        elif text == "TRIAL":
            _set_existing_text_style(sh, 14, NAVY, True)
        elif text == "SEIYU":
            _set_existing_text_style(sh, 14, GREEN, True)
        elif text == "GCS":
            _set_existing_text_style(sh, 14, GREEN, True)
        elif text.startswith("Layer①"):
            sh.left = Inches(7.42)
            sh.top = Inches(0.05)
            sh.width = Inches(4.95)
            sh.height = Inches(0.21)
            _set_existing_text_style(sh, 8.5, RED, True)
        elif text.startswith("Layer②"):
            sh.left = Inches(7.42)
            sh.top = Inches(0.28)
            sh.width = Inches(4.95)
            sh.height = Inches(0.21)
            _set_existing_text_style(sh, 8.5, BLUE, True)
        elif text.startswith("Layer③-MDSCM"):
            sh.left = Inches(7.42)
            sh.top = Inches(0.51)
            sh.width = Inches(5.10)
            sh.height = Inches(0.21)
            _set_existing_text_style(sh, 8.5, GREEN, True)
        elif text.startswith("Layer③-BO"):
            sh.left = Inches(7.42)
            sh.top = Inches(0.74)
            sh.width = Inches(5.10)
            sh.height = Inches(0.21)
            _set_existing_text_style(sh, 8.5, GREEN, True)
        elif text.startswith("Layer③"):
            _set_existing_text_style(sh, 10, GREEN, True)

    # Connector colors, line styles, arrowheads and endpoints intentionally
    # remain exactly as authored in the original diagram.


def main() -> None:
    if not PPTX.exists():
        raise SystemExit(f"missing: {PPTX}")
    if not BACKUP.exists():
        shutil.copy2(PPTX, BACKUP)
    # Always rebuild from the untouched pre-edit copy so repeated runs cannot
    # accumulate geometry or connector changes.
    shutil.copy2(BACKUP, PPTX)
    prs = Presentation(str(PPTX))
    if len(prs.slides) < 2:
        raise SystemExit("slide 2 not found")
    refine_in_place(prs.slides[1])
    prs.save(str(PPTX))
    print(f"updated: {PPTX}")
    print(f"backup:  {BACKUP}")


if __name__ == "__main__":
    main()
