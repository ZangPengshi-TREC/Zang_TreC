#!/usr/bin/env python3
"""Finalize the nine-slide GCP application deck without changing its framework."""
from __future__ import annotations

import re
import shutil
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt


SOURCE = Path("/Users/treqd/Downloads/西友PMI連携IF用 GCP環境申請.pptx")
BACKUP = SOURCE.with_name("西友PMI連携IF用 GCP環境申請_最終化前_BK.pptx")
DOWNLOAD_FINAL = SOURCE.with_name("西友PMI連携IF用 GCP環境申請_最終版.pptx")
REPO_FINAL = Path(
    "/Users/treqd/Desktop/Cursor/西友PMI/PMI/Sinops/phase2-detail-design/"
    "sources/20260922-scm-if-cloud-application/"
    "西友PMI連携IF用 GCP環境申請_最終版.pptx"
)

FONT = "Noto Sans JP"
NAVY = RGBColor(0x1E, 0x23, 0x56)
MUTED = RGBColor(0x4A, 0x52, 0x63)
CARD = RGBColor(0xF1, 0xF3, 0xF8)

TITLE_TOP = Emu(457200)
TITLE_HEIGHT = Emu(513060)
BADGE_LEFT = Emu(8385870)
BADGE_TOP = Emu(553045)
BADGE_W = Emu(2990155)
BADGE_H = Emu(295870)
BADGE_TEXT_LEFT = Emu(8516045)
BADGE_TEXT_TOP = Emu(594320)
BADGE_TEXT_W = Emu(2811700)
BADGE_TEXT_H = Emu(238720)
PAGE_LEFT = Emu(10058400)
PAGE_TOP = Emu(6339880)
PAGE_W = Emu(1320800)
PAGE_H = Emu(238720)


REPLACEMENTS = {
    "背景：なぜ新しいGCPを申請するか": "背景：なぜ新しい GCP 環境を申請するか",
    "役割分担（なぜ「新GCP」か）": "役割分担（なぜ「新規 GCP」か）",
    "SCM連携GCP": "SCM連携 GCP",
    "今回申請のGCP": "今回申請の GCP",
    "本GCPディスク": "本環境のディスク",
    "本GCP永続ディスク": "本環境の永続ディスク",
    "本GCPステージング": "本環境ステージング",
    "② 本GCPの仕事": "② 今回申請 GCP の役割",
    "日次バッチ変換GCPに適合": "日次バッチ変換基盤に適合",
    "今回の IF 用GCPには過剰": "今回の IF 基盤には過剰",
    "本PJ GCS（landing）": "本PJ GCS（受入領域）",
    "本PJ GCS（本PJ付帯＝landing）": "本PJ GCS（本PJ付帯＝受入領域）",
    "1,178.4 GiB/月": "1,078.4 GiB/月",
    "最終 TXT(CSV・gz)": "最終 TXT（CSV／gz）",
    "SCM連携 GCPを": "SCM連携 GCP を",
}


TITLE_TEXTS = {
    "背景：なぜ新しい GCP 環境を申請するか",
    "MD基幹統合 IF構築に関する連携フロー（マスタ系）",
    "実施条件とテスト環境の同時進行",
    "なぜ Cloud Run Jobs を採用するか",
    "SCM連携 GCP　申請構成図",
    "日次実行フロー・権限・処理方針",
    "申請スペック・構成一覧",
    "費用試算（GCP Pricing Calculator）",
    "費用比較：Cloud Run Jobs vs GKE",
}


def _set_run_font(run, size=None, color=None, bold=None) -> None:
    run.font.name = FONT
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    if bold is not None:
        run.font.bold = bold
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rpr, qn(tag))
        el.set("typeface", FONT)


def _style_text_frame(shape, size=None, color=None, bold=None, align=None) -> None:
    if not shape.has_text_frame:
        return
    shape.text_frame.word_wrap = True
    for p in shape.text_frame.paragraphs:
        if align is not None:
            p.alignment = align
        p.space_after = Pt(0)
        for run in p.runs:
            _set_run_font(run, size, color, bold)


def _replace_text(shape) -> None:
    if not shape.has_text_frame:
        return
    # Replace per run first to preserve mixed formatting.
    for p in shape.text_frame.paragraphs:
        for run in p.runs:
            for old, new in REPLACEMENTS.items():
                run.text = run.text.replace(old, new)
    # Handle phrases split across runs.
    text = shape.text_frame.text
    replaced = text
    for old, new in REPLACEMENTS.items():
        replaced = replaced.replace(old, new)
    if replaced != text:
        shape.text_frame.text = replaced


def _set_text(shape, text, size, color, bold=False, align=PP_ALIGN.LEFT) -> None:
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(0)
        r = p.add_run()
        r.text = line
        _set_run_font(r, size, color, bold)


def _is_page_text(text: str) -> bool:
    return bool(re.match(r"^\s*\d+\s*/\s*\d+\s*$", text)) or text.strip() == "‹#›"


def _normalize_header(slide, slide_index: int) -> None:
    # Slide 2 deliberately retains its original flow-diagram header geometry.
    if slide_index == 2:
        return

    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text.strip()
        if text in TITLE_TEXTS:
            shape.top = TITLE_TOP
            shape.height = TITLE_HEIGHT
            title_size = 28 if slide_index == 3 else 32
            _style_text_frame(shape, title_size, NAVY, True)

        if text == "東京 asia-northeast1 ・ dev / stg / prod":
            shape.left = BADGE_TEXT_LEFT
            shape.top = BADGE_TEXT_TOP
            shape.width = BADGE_TEXT_W
            shape.height = BADGE_TEXT_H
            _style_text_frame(shape, 10.5, MUTED, False, PP_ALIGN.CENTER)

    # Move the pale region badge behind its text to the standard position.
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            continue
        if (
            2_800_000 <= shape.width <= 3_100_000
            and 260_000 <= shape.height <= 320_000
            and shape.top < 700_000
        ):
            shape.left = BADGE_LEFT
            shape.top = BADGE_TOP
            shape.width = BADGE_W
            shape.height = BADGE_H
            shape.fill.solid()
            shape.fill.fore_color.rgb = CARD
            shape.line.fill.background()
            break


def _normalize_page_number(slide, index: int, total: int) -> None:
    candidates = [
        sh for sh in slide.shapes
        if sh.has_text_frame and _is_page_text(sh.text_frame.text.strip())
    ]
    if not candidates:
        return
    shape = candidates[-1]
    shape.left = PAGE_LEFT
    shape.top = PAGE_TOP
    shape.width = PAGE_W
    shape.height = PAGE_H
    _set_text(shape, f"{index} / {total}", 11, MUTED, False, PP_ALIGN.RIGHT)


def _finalize_cost_note(slide) -> None:
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text
        if "prod ¥25,069／月" not in text:
            continue
        _set_text(
            shape,
            "prod ¥25,069／月、stg ¥5,568、dev ¥970。\n"
            "3環境合計は月約 ¥31,607。\n"
            "稼働：prod 90h／月、stg 20h／月、dev 2.5h／月。\n"
            "dev／stg の Cloud Run Jobs は常時起動せず、テスト実施時のみ計算費が発生。\n"
            "GCS 保管・データ転送は保持量・転送量に応じて発生。\n"
            "Storage：prod 1,200 GiB（30日）／stg 150・dev 50 GiB（7日）。",
            9.5,
            MUTED,
        )
        return


def _finalize_background_slide(slide) -> None:
    """Fix slide 1 typography and the long-title/region-badge collision."""
    styles = {
        "背景：なぜ新しい GCP 環境を申請するか": (30, NAVY, True),
        "西友 MD 基幹統合／PMI 課題 Phase2 ― TRIAL 側 Layer① の実行基盤が必要です": (13, MUTED, False),
        "いま起きていること（背景）": (14, NAVY, True),
        "だから必要なもの（目的）": (14, NAVY, True),
        "役割分担（なぜ「新規 GCP」か）": (14, NAVY, True),
        "今回申請する／しない": (14, NAVY, True),
        "申請する": (11, NAVY, True),
        "申請しない": (11, NAVY, True),
    }
    body_prefixes = {
        "西友×TRIAL の MD 基幹統合": 10.5,
        "TRIAL GCP 上の SCM 連携環境": 10.5,
        "TRIAL 既存GCS→今回申請の GCP": 10.2,
        "1 PJ・Cloud Run Jobs": 10.5,
        "GKE・本環境の永続ディスク": 10.2,
        "一言で言うと：": 11.2,
    }

    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text.strip()
        if text in styles:
            size, color, bold = styles[text]
            _style_text_frame(shape, size, color, bold)
        for prefix, size in body_prefixes.items():
            if text.startswith(prefix):
                _style_text_frame(shape, size, MUTED if prefix != "一言で言うと：" else NAVY, False)

        if text == "背景：なぜ新しい GCP 環境を申請するか":
            shape.left = Emu(812800)
            shape.top = TITLE_TOP
            shape.width = Emu(7_500_000)
            shape.height = TITLE_HEIGHT
        elif text == "東京 asia-northeast1 ・ dev / stg / prod":
            shape.left = Emu(8_650_000)
            shape.top = BADGE_TEXT_TOP
            shape.width = Emu(2_850_000)
            shape.height = BADGE_TEXT_H
            _style_text_frame(shape, 10, MUTED, False, PP_ALIGN.CENTER)

    # Slide 1 needs a right-shifted region badge because its title is longer.
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            continue
        if (
            2_800_000 <= shape.width <= 3_100_000
            and 260_000 <= shape.height <= 320_000
            and shape.top < 700_000
        ):
            shape.left = Emu(8_520_000)
            shape.top = BADGE_TOP
            shape.width = Emu(3_100_000)
            shape.height = BADGE_H
            break


def _link_first_three_slides(prs: Presentation) -> None:
    """Make slides 1–3 read as necessity -> role -> execution conditions."""
    bridge_texts = (
        (
            prs.slides[0],
            ("一言で言うと：", "結論："),
            "結論：TRIAL 側に「変換付きの統一 IF 基盤」が必要です。"
            "次頁で、全体連携上の位置と役割を確認します。",
            11.2,
            NAVY,
        ),
        (
            prs.slides[1],
            ("西友会議資料を基にした全体イメージ", "1頁の必要性を全体フローで確認"),
            "1頁の必要性を全体フローで確認"
            "（西友会議資料ベース／詳細構成は5頁）",
            9,
            RGBColor(0x65, 0x6D, 0x7E),
        ),
        (
            prs.slides[2],
            ("実施条件が成立し、", "1・2頁の役割分担を前提に、"),
            "1・2頁の役割分担を前提に、実施条件と3環境の接続先を"
            "整理できた場合に構築します。本番だけを先行しません。",
            12,
            MUTED,
        ),
    )
    for slide, prefixes, text, size, color in bridge_texts:
        for shape in slide.shapes:
            if (
                shape.has_text_frame
                and shape.text_frame.text.strip().startswith(prefixes)
            ):
                _set_text(shape, text, size, color)
                break


def finalize(prs: Presentation) -> None:
    total = len(prs.slides)
    if total != 9:
        raise ValueError(f"expected 9 slides, got {total}")

    prs.core_properties.title = "西友PMI連携IF用 GCP環境申請"
    prs.core_properties.subject = "MD基幹統合 Phase2／SCM連携 GCP環境申請 最終版"

    for index, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            _replace_text(shape)
            if shape.has_text_frame:
                _style_text_frame(shape)
        _normalize_header(slide, index)
        _normalize_page_number(slide, index, total)

    _finalize_background_slide(prs.slides[0])
    _link_first_three_slides(prs)
    _finalize_cost_note(prs.slides[7])


def main() -> None:
    if not SOURCE.exists():
        raise SystemExit(f"missing: {SOURCE}")
    if not BACKUP.exists():
        shutil.copy2(SOURCE, BACKUP)

    prs = Presentation(str(SOURCE))
    finalize(prs)
    prs.save(str(SOURCE))
    shutil.copy2(SOURCE, DOWNLOAD_FINAL)
    shutil.copy2(SOURCE, REPO_FINAL)
    print(f"updated: {SOURCE}")
    print(f"final:   {DOWNLOAD_FINAL}")
    print(f"repo:    {REPO_FINAL}")
    print(f"backup:  {BACKUP}")


if __name__ == "__main__":
    main()
