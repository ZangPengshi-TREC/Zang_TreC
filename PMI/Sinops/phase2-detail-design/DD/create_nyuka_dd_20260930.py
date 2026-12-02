#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Sinops-11 入荷実績 / Sinops-12 入荷予定 の詳細設計書をテンプレから生成。

便区分は会議方針どおり固定値 1（sinops は便設定を持たず必須項目として定数連携）。
"""

from __future__ import annotations

import shutil
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
TPL = ROOT / "templates" / "Sinops_IFレイアウト_仕入先マスタ.xlsx"
DD = ROOT / "DD"
TODAY = "2026-10-05"

NAVY = "1F4E79"
NAVY_CSS = "#1F4E79"
LIGHT = "DDEBF7"
LABEL = "F2F2F2"
BODY = "FFFDE7"
WHITE = "FFFFFF"
GRAY = "595959"
GRAY_CSS = "#595959"
WARN = "FFF2CC"
THIN = Border(
    left=Side(style="thin", color="B0B0B0"),
    right=Side(style="thin", color="B0B0B0"),
    top=Side(style="thin", color="B0B0B0"),
    bottom=Side(style="thin", color="B0B0B0"),
)


def font(size, bold=False, color="000000"):
    return Font(name="Arial", size=size, bold=bold, color=color)


def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def clear_sheet(ws, start_row=1):
    # unmerge first so cells become writable
    for rng in list(ws.merged_cells.ranges):
        try:
            ws.unmerge_cells(str(rng))
        except Exception:
            pass
    # remove images
    if hasattr(ws, "_images"):
        ws._images = []
    max_r = max(ws.max_row or 1, 80)
    max_c = max(ws.max_column or 1, 20)
    for row in ws.iter_rows(min_row=start_row, max_row=max_r, max_col=max_c):
        for cell in row:
            try:
                cell.value = None
            except AttributeError:
                pass
            cell.fill = PatternFill(fill_type=None)
            cell.font = Font(name="Arial", size=10)
            cell.border = Border()
            cell.alignment = Alignment()


def title(ws, text, row=1, col=2):
    cell = ws.cell(row, col, text)
    cell.font = font(15, True, NAVY)
    cell.alignment = Alignment(vertical="center")


def section(ws, row, text, cols=10):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=cols)
    cell = ws.cell(row, 2, text)
    cell.font = font(12, True, NAVY)
    cell.fill = fill(LIGHT)
    for c in range(3, cols + 1):
        ws.cell(row, c).fill = fill(LIGHT)


def label_value(ws, row, label, value, value_cols=(3, 8)):
    lc = ws.cell(row, 2, label)
    lc.font = font(10, True)
    lc.fill = fill(LABEL)
    lc.border = THIN
    ws.merge_cells(start_row=row, start_column=value_cols[0], end_row=row, end_column=value_cols[1])
    vc = ws.cell(row, value_cols[0], value)
    vc.font = font(10)
    vc.fill = fill(BODY)
    vc.alignment = Alignment(wrap_text=True, vertical="center")
    for c in range(value_cols[0], value_cols[1] + 1):
        ws.cell(row, c).border = THIN
        if c > value_cols[0]:
            ws.cell(row, c).fill = fill(BODY)


def header_row(ws, row, headers, start_col=2):
    for i, h in enumerate(headers):
        cell = ws.cell(row, start_col + i, h)
        cell.font = font(10, True, WHITE)
        cell.fill = fill(NAVY)
        cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        cell.border = THIN
    ws.row_dimensions[row].height = 28


def data_row(ws, row, values, start_col=2, warn_cols=()):
    for i, v in enumerate(values):
        cell = ws.cell(row, start_col + i, v)
        cell.font = font(9)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.border = THIN
        cell.fill = fill(WARN if (start_col + i) in warn_cols else BODY)
    ws.row_dimensions[row].height = max(22, 14 * (1 + max((str(x).count("\n") for x in values), default=0)))


SPECS = {
    11: {
        "name": "入荷実績",
        "file_logic": "nyuka.txt",
        "file_phys": "nyuka_YYYYMMDDhhmmss.txt",
        "outfile": "Sinops_IFレイアウト_入荷実績.xlsx",
        "drawio": "Sinops-IF-011_入荷実績_DataFlow.drawio",
        "png": "Sinops-IF-011_入荷実績_DataFlow.png",
        "src_table": "ALLSIRE_MEISAI",
        "src_label": "TRIAL ALLSIRE_MEISAI（仕入明細）",
        "src_short": "ALLSIRE\n_MEISAI",
        "items": 6,
        "timing": "勧告計算前日分を日次連携（既定 02:00 前後。確定は TBD-NY-02）",
        "scope_note": "メーカー欠品・キャンセルは数量0。店間移動は符号付き数量。抽出元は ALLSIRE_MEISAI。",
        "layout": [
            # No, 項目, 物理名, 型, 桁, 小数, 必須, 初期値・固定値, 編集仕様, 備考
            (1, "店舗コード", "store_cd", "文字", "100", "－", "○", "－", "マスタ統合後の店CD。独自切捨て禁止", "受信側は可変長文字"),
            (2, "商品コード", "item_cd", "文字", "100", "－", "○", "－", "マスタ統合後の商品CD。独自仕入JAN変換禁止", ""),
            (3, "入荷日", "nyuka_date", "日付", "8", "－", "○", "－", "YYYYMMDD。納品日を設定", ""),
            (4, "伝票No", "denpyo_no", "文字", "100", "－", "○", "－", "仕入伝票番号等を文字列化。予定側キーと揃える（TBD-NY-05）", ""),
            (5, "便区分", "bin_kbn", "整数", "2", "－", "○", "1", "固定値 1。ソースの便コードは参照しない", "G-03/G-06 本案確定"),
            (6, "入荷数量", "nyuka_qty", "整数", "8", "－", "○", "－", "整数。欠品・キャンセルは 0。店間移動は符号付き", ""),
        ],
        "map_l1": [
            # No, 受信項目, 送信元項目, 区分, 変換, GAP, 確定, 備考
            (1, "店舗コード", "店CD／拠点コード", "変換", "R11-02 統合マスタ後の店CD。切捨て禁止", "G11-02", "方針確定", ""),
            (2, "商品コード", "JAN／商品コード", "変換", "R11-03 統合マスタ後の商品CD。独自変換禁止", "G11-03", "方針確定", ""),
            (3, "入荷日", "納品日", "直連携", "R11-04 YYYYMMDD", "－", "確定", ""),
            (4, "伝票No", "伝票NO／仕入伝票番号", "変換", "R11-05 文字列化。予定とのキー揃えは TBD-NY-05", "G11-04", "確認中", ""),
            (5, "便区分", "（付与）", "固定値", "R11-06 常に 1 を設定。ソース便コードは無視", "G-03/G-06", "確定", "会議方針：必須なら 1"),
            (6, "入荷数量", "納品数", "変換", "R11-07 整数。欠品・キャンセル 0。店間移動は符号付き", "G11-05", "一部確定", ""),
        ],
        "steps_l1": [
            (10, "TRIAL ALLSIRE_MEISAI から勧告計算前日分の入荷実績を抽出", "ALLSIRE_MEISAI", "ステージング", "取得失敗は ER-NY-001 で中断", "対象日は TBD-NY-02"),
            (20, "型変換・選別・編集。便区分は固定値 1。店・商品は統合マスタコード", "ステージング", "変換後レコード", "必須欠落は ER-NY-002", "R11-02〜07"),
            (30, "連携用GCSへ配置（物理名末尾 _YYYYMMDDhhmmss）", "変換後ファイル", "gs://ods-seiyu-prod/{TBD-NY-03}/", "配置失敗は ER-NY-003", "論理 nyuka.txt"),
        ],
        "steps_l3": [
            (10, "連携用GCSから入荷実績ファイルを取得", "連携用GCS", "DSS作業領域", "取得失敗は中断・通知", ""),
            (20, "Sinops-R へ差分取込（全フィールド通過。型変換なし）", "DSS作業領域", "Sinops nyuka 取込", "取込失敗は中断・通知", "56日後削除はSinops側"),
        ],
    },
    12: {
        "name": "入荷予定",
        "file_logic": "nyuka_yotei.txt",
        "file_phys": "nyuka_yotei_YYYYMMDDhhmmss.txt",
        "outfile": "Sinops_IFレイアウト_入荷予定.xlsx",
        "drawio": "Sinops-IF-012_入荷予定_DataFlow.drawio",
        "png": "Sinops-IF-012_入荷予定_DataFlow.png",
        "src_table": "発注伝票明細",
        "src_label": "TRIAL 発注伝票明細",
        "src_short": "発注伝票\n明細",
        "items": 8,
        "timing": "本日入荷分を含む未来の未入荷発注残を日次連携（既定 02:00 前後。確定は TBD-NY-02）",
        "scope_note": "特売・本部発注・手発注も含む。数量は必ずバラ。抽出元は発注伝票明細。",
        "layout": [
            (1, "店舗コード", "store_cd", "文字", "100", "－", "○", "－", "マスタ統合後の店CD。独自切捨て禁止", ""),
            (2, "伝票No", "denpyo_no", "文字", "100", "－", "○", "－", "店×商品でユニークになる番号。空白時扱いは TBD-NY-05", ""),
            (3, "商品コード", "item_cd", "文字", "100", "－", "○", "－", "マスタ統合後の商品CD", ""),
            (4, "入荷予定数量", "yotei_qty", "整数", "8", "－", "○", "－", "バラ数。源が発注単位数なら×発注単位（TBD-NY-06）", ""),
            (5, "入荷予定日", "yotei_date", "日付", "8", "－", "○", "－", "納品日付。空白なら納品予定日付", ""),
            (6, "発注日", "order_date", "日付", "8", "－", "○", "－", "発注日付。空白なら発注予定日付", ""),
            (7, "便区分", "bin_kbn", "整数", "2", "－", "○", "1", "固定値 1。ソースの便コードは参照しない", "G-03/G-06 本案確定"),
            (8, "コメント", "comment", "文字", "100", "－", "－", "－", "発注データ区分→文言（任意）。未確定時は空可（TBD-NY-07）", "勧告計算非影響"),
        ],
        "map_l1": [
            (1, "店舗コード", "拠点コード／店CD", "変換", "R12-02 統合マスタ後店CD。切捨て禁止", "G12-04", "方針確定", ""),
            (2, "伝票No", "伝票NO／伝票管理番号", "変換", "R12-08 文字列化。空白時は TBD-NY-05", "G12-05", "確認中", ""),
            (3, "商品コード", "商品コード／JAN", "変換", "R12-02 統合マスタ後商品CD", "G12-04", "方針確定", ""),
            (4, "入荷予定数量", "発注数／発注数量・単位数", "変換", "R12-03 バラ必須。単位数源なら×発注単位（TBD-NY-06）", "G12-02", "確認中", ""),
            (5, "入荷予定日", "納品日付／納品予定日付", "変換", "R12-04 空白なら納品予定日付", "G12-06", "一部確定", ""),
            (6, "発注日", "発注日付／発注予定日付", "変換", "R12-05 空白なら発注予定日付", "G12-06", "一部確定", ""),
            (7, "便区分", "（付与）", "固定値", "R12-06 常に 1 を設定。ソース便コードは無視（0→9 等は採用しない）", "G-03/G-06", "確定", "会議方針：必須なら 1"),
            (8, "コメント", "発注データ区分等", "変換", "R12-07 コード→文言（任意）。未確定時空（TBD-NY-07）", "G12-03", "確認中", ""),
        ],
        "steps_l1": [
            (10, "TRIAL 発注伝票明細から未来の未入荷発注残（本日入荷分含む）を抽出", "発注伝票明細", "ステージング", "取得失敗は ER-NY-001 で中断", "範囲は TBD-NY-02"),
            (20, "型変換・選別・編集。便区分は固定値 1。数量はバラ化。日付 fallback", "ステージング", "変換後レコード", "必須欠落は ER-NY-002", "R12-02〜08"),
            (30, "連携用GCSへ配置（物理名末尾 _YYYYMMDDhhmmss）", "変換後ファイル", "gs://ods-seiyu-prod/{TBD-NY-03}/", "配置失敗は ER-NY-003", "論理 nyuka_yotei.txt"),
        ],
        "steps_l3": [
            (10, "連携用GCSから入荷予定ファイルを取得", "連携用GCS", "DSS作業領域", "取得失敗は中断・通知", ""),
            (20, "Sinops-R へ差分／全件取込（方式は TBD-NY-08。全フィールド通過）", "DSS作業領域", "Sinops nyuka_yotei 取込", "取込失敗は中断・通知", "キー重複は後優先候補"),
        ],
    },
}


def _load_fonts():
    try:
        return (
            ImageFont.truetype("/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc", 14),
            ImageFont.truetype("/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc", 16),
            ImageFont.truetype("/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc", 12),
            ImageFont.truetype("/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc", 13),
        )
    except Exception:
        try:
            return (
                ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial Unicode.ttf", 14),
                ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial Unicode.ttf", 16),
                ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial Unicode.ttf", 12),
                ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial Unicode.ttf", 13),
            )
        except Exception:
            d = ImageFont.load_default()
            return d, d, d, d


def make_png(spec: dict, out: Path):
    """発注勧告 DataFlow と同型：TRIAL青帯 / GCS緑帯 / 西友Azure赤帯 + 紫枠システム箱。"""
    w, h = 1680, 920
    img = Image.new("RGB", (w, h), "#FFFFFF")
    draw = ImageDraw.Draw(img)
    fnt, fnt_b, fnt_s, fnt_lab = _load_fonts()

    def lane(xy, fill_c, outline=None):
        draw.rectangle(xy, fill=fill_c, outline=outline or fill_c)

    def sys_box(xy):
        draw.rectangle(xy, fill="#ECECFF", outline="#9370DB", width=2)

    def cylinder(cx, cy, rw, rh, text):
        # simple cylinder: ellipse top + body + ellipse bottom
        x0, y0 = cx - rw // 2, cy - rh // 2
        x1, y1 = cx + rw // 2, cy + rh // 2
        draw.ellipse([x0, y0, x1, y0 + 28], fill="#FFFFFF", outline="#666666", width=2)
        draw.rectangle([x0, y0 + 14, x1, y1 - 14], fill="#FFFFFF", outline="#666666", width=2)
        draw.ellipse([x0, y1 - 28, x1, y1], fill="#FFFFFF", outline="#666666", width=2)
        draw.rectangle([x0 + 2, y0 + 14, x1 - 2, y1 - 14], fill="#FFFFFF", outline=None)
        for i, line in enumerate(text.split("\n")):
            draw.text((cx - 40, cy - 10 + i * 16), line, fill="#333333", font=fnt_s)

    def process(xy, text):
        x0, y0, x1, y1 = xy
        draw.rectangle(xy, fill="#FFF2CC", outline="#666666", width=2)
        # process side bars
        draw.rectangle([x0, y0, x0 + 10, y1], fill="#F4B183", outline="#666666", width=1)
        draw.rectangle([x1 - 10, y0, x1, y1], fill="#F4B183", outline="#666666", width=1)
        lines = text.split("\n")
        ty = y0 + (y1 - y0) // 2 - 8 * len(lines)
        for i, line in enumerate(lines):
            tw = draw.textlength(line, font=fnt_lab) if hasattr(draw, "textlength") else len(line) * 7
            draw.text((x0 + (x1 - x0 - tw) / 2, ty + i * 18), line, fill="#333333", font=fnt_lab)

    def document(xy, text):
        x0, y0, x1, y1 = xy
        fold = 18
        pts = [(x0, y0), (x1 - fold, y0), (x1, y0 + fold), (x1, y1), (x0, y1)]
        draw.polygon(pts, fill="#FFFFFF", outline="#666666")
        draw.polygon([(x1 - fold, y0), (x1 - fold, y0 + fold), (x1, y0 + fold)], fill="#E8E8E8", outline="#666666")
        lines = text.split("\n")
        for i, line in enumerate(lines):
            draw.text((x0 + 10, y0 + 20 + i * 16), line, fill="#333333", font=fnt_s)

    def arrow(p1, p2, label="", dashed=False):
        x1, y1 = p1
        x2, y2 = p2
        if dashed:
            # approximate dashed
            import math
            dx, dy = x2 - x1, y2 - y1
            length = max(1.0, (dx * dx + dy * dy) ** 0.5)
            segs = int(length / 12)
            for i in range(segs):
                if i % 2 == 0:
                    a = i / segs
                    b = min(1.0, (i + 1) / segs)
                    draw.line([(x1 + dx * a, y1 + dy * a), (x1 + dx * b, y1 + dy * b)], fill="#333333", width=2)
        else:
            draw.line([p1, p2], fill="#333333", width=2)
        # arrow head
        import math
        ang = math.atan2(y2 - y1, x2 - x1)
        ah = 10
        draw.polygon([
            (x2, y2),
            (x2 - ah * math.cos(ang - 0.4), y2 - ah * math.sin(ang - 0.4)),
            (x2 - ah * math.cos(ang + 0.4), y2 - ah * math.sin(ang + 0.4)),
        ], fill="#333333")
        if label:
            mx, my = (x1 + x2) / 2, (y1 + y2) / 2
            draw.text((mx - 20, my - 18), label, fill="#333333", font=fnt_s)

    def label(xy, text, color):
        draw.text(xy, text, fill=color, font=fnt_lab)

    # title
    draw.text((20, 8), f"Sinops-IF-{spec['if_no']:03d}_{spec['name']}　Data Flow（往路）", fill="#1F4E79", font=fnt_b)

    # lanes — same palette as 発注勧告
    lane([15, 40, 1260, 320], "#dae8fc")       # TRIAL
    lane([1285, 40, 1665, 320], "#d5e8d4")     # GCS
    lane([15, 350, 1665, 770], "#f8cecc", "#d7817e")  # 西友 Azure
    label((25, 48), "TRIAL", "#1F4E79")
    label((1295, 48), "GCS", "#548235")
    label((25, 358), "西友 Azure", "#C00000")

    # --- TOP TRIAL: 集計SV → IF処理 ---
    sys_box([40, 90, 260, 290])
    cylinder(150, 190, 100, 120, spec["src_short"])
    label((270, 155), "既存", "#3035FC")
    label((250, 190), "抽出元", "#3035FC")

    sys_box([420, 90, 620, 290])
    process([450, 155, 590, 235], "IF処理\nSCMクラウド機")
    label((340, 155), "Layer①", "#FF0000")
    label((350, 190), "新規", "#3035FC")

    sys_box([700, 90, 920, 290])
    document([730, 145, 890, 245], f"{spec['file_phys']}\n便区分=1")
    label((630, 155), "Layer①", "#FF0000")
    label((640, 190), "新規", "#3035FC")

    # --- TOP GCS ---
    sys_box([1340, 90, 1600, 290])
    document([1385, 145, 1555, 245], f"{spec['file_logic']}\n→ {spec['file_phys']}")
    label((1360, 70), "西友連携GCS", "#548235")

    # --- BOTTOM 西友 ---
    sys_box([40, 480, 260, 700])
    document([70, 540, 230, 640], f"{spec['file_phys']}\n受信")
    label((270, 545), "Layer③", "#009900")
    label((280, 585), "新規", "#3035FC")

    sys_box([420, 480, 640, 700])
    process([450, 545, 610, 625], "DataSpider\n連携ジョブ")
    label((340, 545), "Layer③", "#009900")
    label((350, 585), "新規", "#3035FC")

    sys_box([740, 480, 960, 700])
    cylinder(850, 590, 110, 130, f"Sinops\n{spec['name']}")
    label((970, 560), "既存", "#3035FC")

    sys_box([1100, 480, 1320, 700])
    label((1140, 560), "Layer②", "#666666")
    label((1140, 590), "対象外", "#666666")
    label((1140, 620), "（トラン）", "#666666")

    sys_box([1380, 480, 1600, 700])
    process([1410, 545, 1570, 625], "DataSpider\n（配置のみ）")
    label((1300, 545), "Layer③", "#009900")
    label((1310, 585), "新規", "#3035FC")

    # arrows (TRIAL top)
    arrow((260, 190), (420, 190), "抽出")
    arrow((620, 190), (700, 190), "変換")
    arrow((920, 190), (1340, 190), "配置")
    # GCS → 西友 Azure（直交）
    draw.line([(1470, 290), (1470, 400), (150, 400), (150, 480)], fill="#333333", width=2)
    draw.polygon([(150, 480), (144, 468), (156, 468)], fill="#333333")
    draw.text((700, 380), "西友連携GCS", fill="#333333", font=fnt_s)

    arrow((260, 590), (420, 590), "取得")
    arrow((640, 590), (740, 590), "差分取込")
    # GCS → DataSpider配置のみ（Layer③ 受信側）
    arrow((1470, 290), (1470, 480), "")
    arrow((1470, 480), (1490, 545), "プル")

    # legend
    legend = (
        f"Layer①　{spec['src_table']} → SCM連携クラウド機 → 西友連携GCS（変換あり・便区分固定値1・新規）\n"
        f"Layer②　対象外\n"
        f"Layer③　西友連携GCS → DataSpider → Sinops {spec['name']}（全フィールド通過・新規）\n"
        f"往路。型変換は Layer①。ソース便コードは参照しない。"
    )
    draw.multiline_text((20, 790), legend, fill="#333333", font=fnt_s, spacing=4)
    img.save(out)


def make_drawio(spec: dict, out: Path):
    """発注勧告 DataFlow と同構成（泳道・紫枠・cylinder/document/process）。往路向け。"""
    no = f"{spec['if_no']:03d}"
    name = spec["name"]
    logic = spec["file_logic"]
    phys = spec["file_phys"]
    src = spec["src_table"].replace("&", "&amp;")
    src_br = src if len(src) <= 14 else (src[:14] + "&lt;br&gt;" + src[14:])
    if spec["if_no"] == 11:
        src_br = "ALLSIRE&lt;br&gt;_MEISAI"
    elif spec["if_no"] == 12:
        src_br = "発注伝票&lt;br&gt;明細"
    xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<mxfile host="app.diagrams.net" modified="{TODAY}T00:00:00.000Z" agent="Composer" version="22.1.0" type="device" pages="1">
  <diagram id="df-{no}" name="Sinops-IF-{no}_{name}">
    <mxGraphModel dx="1400" dy="900" grid="0" gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" pageWidth="1700" pageHeight="1000" math="0" shadow="0"><root>
      <mxCell id="0"/><mxCell id="1" parent="0"/>
      <mxCell id="title" value="Sinops-IF-{no}_{name}　Data Flow（往路）" style="text;html=1;strokeColor=none;fillColor=none;align=left;fontSize=16;fontStyle=1;fontFamily=Arial;fontColor=#1F4E79;" vertex="1" parent="1"><mxGeometry x="20" y="8" width="1000" height="28" as="geometry"/></mxCell>
      <mxCell id="lane_t" value="" style="html=1;whiteSpace=wrap;strokeWidth=1;verticalAlign=top;fontFamily=Arial;fontSize=14;fillColor=#dae8fc;strokeColor=#FFFFFF;" vertex="1" parent="1"><mxGeometry x="15" y="40" width="1260" height="280" as="geometry"/></mxCell>
      <mxCell id="lane_g" value="" style="html=1;whiteSpace=wrap;strokeWidth=1;verticalAlign=top;fontFamily=Arial;fontSize=14;fillColor=#d5e8d4;strokeColor=none;" vertex="1" parent="1"><mxGeometry x="1285" y="40" width="370" height="280" as="geometry"/></mxCell>
      <mxCell id="lane_s" value="" style="html=1;whiteSpace=wrap;strokeWidth=1;verticalAlign=top;fontFamily=Arial;fontSize=14;fillColor=#f8cecc;strokeColor=#d7817e;" vertex="1" parent="1"><mxGeometry x="15" y="350" width="1640" height="420" as="geometry"/></mxCell>
      <mxCell id="lab_trial" value="TRIAL" style="text;html=1;strokeColor=none;fillColor=none;align=left;fontColor=#1F4E79;fontSize=14;fontFamily=Arial;fontStyle=1;" vertex="1" parent="1"><mxGeometry x="25" y="45" width="80" height="24" as="geometry"/></mxCell>
      <mxCell id="lab_gcs_lane" value="GCS" style="text;html=1;strokeColor=none;fillColor=none;align=left;fontColor=#548235;fontSize=14;fontFamily=Arial;fontStyle=1;" vertex="1" parent="1"><mxGeometry x="1295" y="45" width="60" height="24" as="geometry"/></mxCell>
      <mxCell id="lab_azure" value="西友 Azure" style="text;html=1;strokeColor=none;fillColor=none;align=left;fontColor=#C00000;fontSize=14;fontFamily=Arial;fontStyle=1;" vertex="1" parent="1"><mxGeometry x="25" y="355" width="120" height="24" as="geometry"/></mxCell>

      <mxCell id="sys_src" style="html=1;whiteSpace=wrap;strokeWidth=1;fillColor=#ECECFF;strokeColor=#9370DB;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="40" y="90" width="220" height="200" as="geometry"/></mxCell>
      <mxCell id="cyl_src" value="{src_br}" style="shape=cylinder3;whiteSpace=wrap;html=1;boundedLbl=1;backgroundOutline=1;size=15;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="90" y="125" width="100" height="120" as="geometry"/></mxCell>
      <mxCell id="lab_exist1" value="既存" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#3035FC;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="260" y="155" width="60" height="30" as="geometry"/></mxCell>
      <mxCell id="lab_src" value="抽出元" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#3035FC;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="250" y="190" width="80" height="30" as="geometry"/></mxCell>

      <mxCell id="sys_if" style="html=1;whiteSpace=wrap;strokeWidth=1;fillColor=#ECECFF;strokeColor=#9370DB;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="420" y="90" width="220" height="200" as="geometry"/></mxCell>
      <mxCell id="proc_if" value="IF処理&lt;br&gt;SCMクラウド機" style="shape=process;whiteSpace=wrap;html=1;backgroundOutline=1;fontSize=14;fontFamily=Arial;fillColor=#fff2cc;" vertex="1" parent="1"><mxGeometry x="450" y="145" width="160" height="80" as="geometry"/></mxCell>
      <mxCell id="lab_l1a" value="Layer①" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#FF0000;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="340" y="155" width="70" height="30" as="geometry"/></mxCell>
      <mxCell id="lab_new1" value="新規" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#3035FC;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="350" y="190" width="50" height="30" as="geometry"/></mxCell>

      <mxCell id="sys_out" style="html=1;whiteSpace=wrap;strokeWidth=1;fillColor=#ECECFF;strokeColor=#9370DB;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="740" y="90" width="240" height="200" as="geometry"/></mxCell>
      <mxCell id="doc_out" value="{phys}&lt;br&gt;便区分=固定値1" style="shape=document;whiteSpace=wrap;html=1;boundedLbl=1;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="780" y="135" width="160" height="100" as="geometry"/></mxCell>
      <mxCell id="lab_l1b" value="Layer①" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#FF0000;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="660" y="155" width="70" height="30" as="geometry"/></mxCell>
      <mxCell id="lab_new2" value="新規" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#3035FC;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="670" y="190" width="50" height="30" as="geometry"/></mxCell>

      <mxCell id="sys_link" style="html=1;whiteSpace=wrap;strokeWidth=1;fillColor=#ECECFF;strokeColor=#9370DB;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="1340" y="90" width="260" height="200" as="geometry"/></mxCell>
      <mxCell id="doc_in" value="{logic}&lt;br&gt;→ {phys}" style="shape=document;whiteSpace=wrap;html=1;boundedLbl=1;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="1385" y="135" width="170" height="100" as="geometry"/></mxCell>
      <mxCell id="lab_link" value="西友連携GCS" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#548235;fontSize=13;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="1385" y="95" width="160" height="24" as="geometry"/></mxCell>

      <mxCell id="sys_file" style="html=1;whiteSpace=wrap;strokeWidth=1;fillColor=#ECECFF;strokeColor=#9370DB;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="40" y="480" width="220" height="220" as="geometry"/></mxCell>
      <mxCell id="doc_recv" value="{phys}&lt;br&gt;受信" style="shape=document;whiteSpace=wrap;html=1;boundedLbl=1;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="70" y="530" width="160" height="100" as="geometry"/></mxCell>
      <mxCell id="lab_l3f" value="Layer③" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#009900;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="270" y="545" width="80" height="30" as="geometry"/></mxCell>
      <mxCell id="lab_newf" value="新規" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#3035FC;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="280" y="585" width="60" height="30" as="geometry"/></mxCell>

      <mxCell id="sys_dss3" style="html=1;whiteSpace=wrap;strokeWidth=1;fillColor=#ECECFF;strokeColor=#9370DB;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="420" y="480" width="220" height="220" as="geometry"/></mxCell>
      <mxCell id="proc_dss3" value="DataSpider&lt;br&gt;連携ジョブ" style="shape=process;whiteSpace=wrap;html=1;backgroundOutline=1;fontSize=16;fontFamily=Arial;fillColor=#fff2cc;" vertex="1" parent="1"><mxGeometry x="450" y="545" width="160" height="80" as="geometry"/></mxCell>
      <mxCell id="lab_l3a" value="Layer③" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#009900;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="340" y="545" width="80" height="30" as="geometry"/></mxCell>
      <mxCell id="lab_new3" value="新規" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#3035FC;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="350" y="585" width="60" height="30" as="geometry"/></mxCell>

      <mxCell id="sys_sinops" style="html=1;whiteSpace=wrap;strokeWidth=1;fillColor=#ECECFF;strokeColor=#9370DB;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="740" y="480" width="220" height="220" as="geometry"/></mxCell>
      <mxCell id="cyl_sinops" value="Sinops&lt;br&gt;{name}" style="shape=cylinder3;whiteSpace=wrap;html=1;boundedLbl=1;backgroundOutline=1;size=15;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="790" y="520" width="110" height="130" as="geometry"/></mxCell>
      <mxCell id="lab_exist2" value="既存" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#3035FC;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="970" y="560" width="60" height="30" as="geometry"/></mxCell>

      <mxCell id="sys_l2na" style="html=1;whiteSpace=wrap;strokeWidth=1;fillColor=#ECECFF;strokeColor=#9370DB;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="1100" y="480" width="220" height="220" as="geometry"/></mxCell>
      <mxCell id="txt_l2" value="Layer②&lt;br&gt;対象外&lt;br&gt;（トラン）" style="text;html=1;align=center;fontSize=14;fontFamily=Arial;fontColor=#666666;whiteSpace=wrap;" vertex="1" parent="1"><mxGeometry x="1140" y="545" width="140" height="90" as="geometry"/></mxCell>

      <mxCell id="sys_dss_up" style="html=1;whiteSpace=wrap;strokeWidth=1;fillColor=#ECECFF;strokeColor=#9370DB;fontFamily=Arial;fontSize=12;" vertex="1" parent="1"><mxGeometry x="1380" y="480" width="220" height="220" as="geometry"/></mxCell>
      <mxCell id="proc_pull" value="DataSpider&lt;br&gt;（配置のみ）" style="shape=process;whiteSpace=wrap;html=1;backgroundOutline=1;fontSize=16;fontFamily=Arial;fillColor=#fff2cc;" vertex="1" parent="1"><mxGeometry x="1410" y="545" width="160" height="80" as="geometry"/></mxCell>
      <mxCell id="lab_l3c" value="Layer③" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#009900;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="1300" y="545" width="80" height="30" as="geometry"/></mxCell>
      <mxCell id="lab_new5" value="新規" style="text;html=1;strokeColor=none;fillColor=none;align=center;fontColor=#3035FC;fontSize=14;fontFamily=Arial;" vertex="1" parent="1"><mxGeometry x="1310" y="585" width="60" height="30" as="geometry"/></mxCell>

      <mxCell id="e1" value="抽出" style="edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;strokeWidth=2;" edge="1" parent="1" source="cyl_src" target="proc_if"><mxGeometry relative="1" as="geometry"/></mxCell>
      <mxCell id="e2" value="変換" style="edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;strokeWidth=2;" edge="1" parent="1" source="proc_if" target="doc_out"><mxGeometry relative="1" as="geometry"/></mxCell>
      <mxCell id="e3" value="配置" style="edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;strokeWidth=2;" edge="1" parent="1" source="doc_out" target="doc_in"><mxGeometry relative="1" as="geometry"/></mxCell>
      <mxCell id="e4" value="西友連携GCS" style="edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;strokeWidth=2;" edge="1" parent="1" source="doc_in" target="doc_recv"><mxGeometry relative="1" as="geometry"/></mxCell>
      <mxCell id="e5" value="取得" style="edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;strokeWidth=2;" edge="1" parent="1" source="doc_recv" target="proc_dss3"><mxGeometry relative="1" as="geometry"/></mxCell>
      <mxCell id="e6" value="差分取込" style="edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;strokeWidth=2;" edge="1" parent="1" source="proc_dss3" target="cyl_sinops"><mxGeometry relative="1" as="geometry"/></mxCell>

      <mxCell id="legend" value="Layer①　{src} → SCM連携クラウド機 → 西友連携GCS（変換あり・便区分固定値1・新規）&lt;br&gt;Layer②　対象外&lt;br&gt;Layer③　西友連携GCS → DataSpider → Sinops {name}（全フィールド通過・新規）&lt;br&gt;往路。型変換は Layer①。ソース便コードは参照しない。" style="text;whiteSpace=wrap;html=1;fontFamily=Arial;fontSize=13;align=left;" vertex="1" parent="1"><mxGeometry x="20" y="790" width="900" height="120" as="geometry"/></mxCell>
    </root></mxGraphModel>
  </diagram>
</mxfile>
"""
    out.write_text(xml, encoding="utf-8")


def build_one(if_no: int):
    base = SPECS[if_no]
    spec = {**base, "if_no": if_no}
    out_xlsx = DD / spec["outfile"]
    shutil.copy2(TPL, out_xlsx)
    wb = load_workbook(out_xlsx)

    # drop unused layout sheets that confuse（TRMD/DWHは往路テンプレ残骸）
    for name in list(wb.sheetnames):
        if name.startswith("07_ファイルレイアウト(TRMD") or name.startswith("07_ファイルレイアウト(DWH"):
            del wb[name]

    # ---- 00 ----
    ws = wb["00_表紙・改訂履歴"]
    clear_sheet(ws)
    title(ws, "IF詳細設計書")
    section(ws, 4, "■ 基本情報")
    label_value(ws, 5, "IF名称", f"{spec['name']}（{spec['file_logic']}）")
    label_value(ws, 6, "対象課題", "自動補充Sinops系")
    label_value(ws, 7, "連携方向", "TRIAL基幹／集計SV → 西友連携GCS → Sinops（往路）")
    label_value(ws, 8, "対象レイヤー", "Layer① / Layer③（Layer② 対象外）")
    label_value(ws, 9, "担当者", "臧鵬仕")
    label_value(ws, 10, "レビュー者", "")
    label_value(ws, 11, "承認者", "")
    section(ws, 13, "■ 改訂履歴", 7)
    header_row(ws, 14, ["版数", "改訂日", "改訂者", "改訂内容", "承認者", "承認日"])
    data_row(ws, 15, [
        "0.1", TODAY, "臧鵬仕",
        f"初稿。Phase1①②③を詳細設計へ落とし込み。便区分は固定値1（ソース便コード不参照）。",
        "", "",
    ])
    data_row(ws, 16, [
        "0.2", TODAY, "臧鵬仕",
        f"抽出元確定：{spec['src_label']}。",
        "", "",
    ])

    # ---- 01 ----
    ws = wb["01_IF概要"]
    clear_sheet(ws)
    title(ws, "1. IF概要")
    ws.cell(2, 2, f"往路トラン。Layer①で変換（便区分=1）。Layer③は転送のみ。{spec['scope_note']}").font = font(10)
    section(ws, 4, "■ 連携条件")
    label_value(ws, 5, "送信元システム", f"TRIAL（{spec['src_label']}）")
    label_value(ws, 6, "受信先システム", "Sinops（西友自動補充）")
    label_value(ws, 7, "連携方式", "ファイル連携（TSV・可変長）")
    label_value(ws, 8, "連携頻度", "日次")
    label_value(ws, 9, "連携タイミング", spec["timing"])
    label_value(ws, 10, "処理窓", "TBD-NY-02")
    label_value(ws, 11, "想定件数", "TBD-NY-04")
    label_value(ws, 12, "想定データ量", "TBD-NY-04")
    label_value(ws, 13, "リラン可否", "可（世代・上書き方針は TBD-NY-09）")
    section(ws, 15, "■ レイヤー別スコープ", 6)
    header_row(ws, 16, ["レイヤー", "範囲", "変換有無", "処理概要", "使用技術"])
    data_row(ws, 17, [
        "Layer①", f"{spec['src_table']} → クラウド機 → 西友連携GCS", "有",
        f"抽出・型変換・選別・編集。便区分は固定値1。OUT={spec['file_phys']}",
        "SCM連携クラウド機（Cloud Run）",
    ])
    data_row(ws, 18, ["Layer②", "対象外", "無", "トランのため DWH Intake しない", "－"])
    data_row(ws, 19, [
        "Layer③", "西友連携GCS → Sinops", "無",
        "DataSpider が全フィールド転送・Sinops差分取込。型変換なし",
        "DataSpider",
    ])

    # ---- Data Flow ----
    png_path = DD / spec["png"]
    make_png(spec, png_path)
    make_drawio(spec, DD / spec["drawio"])
    ws = wb["Data Flow"]
    clear_sheet(ws)
    title(ws, f"Data Flow（draw.io より更新 {TODAY}）")
    ws.cell(2, 2, f"下図：往路 Data Flow。出典 {spec['drawio']}。便区分=固定値1。").font = font(10, False, GRAY)
    img = XLImage(str(png_path))
    img.width = 1100
    img.height = 602
    ws.add_image(img, "B4")

    # ---- 02 Layer① ----
    ws = wb["02_Layer①設計"]
    clear_sheet(ws)
    title(ws, "2. Layer① 設計（TRIAL ↔ GCS）")
    ws.cell(3, 2, "方針: 型変換・フィールド選別・コード変換・編集は本 Layer① で実施。DSS ではしない。").font = font(10)
    ws.cell(3, 2).fill = fill(WARN)
    section(ws, 5, "■ 設計条件")
    label_value(ws, 6, "処理概要", f"{spec['name']}を抽出し Sinops レイアウトへ変換。便区分は常に 1。")
    label_value(ws, 7, "抽出元", spec["src_label"])
    label_value(ws, 8, "抽出条件", spec["timing"])
    label_value(ws, 9, "出力ファイル名", f"論理：{spec['file_logic']}／物理：{spec['file_phys']}")
    label_value(ws, 10, "GCS配置先", "OUT: gs://ods-seiyu-prod/{TBD-NY-03}/")
    label_value(ws, 11, "文字コード", "UTF-8（BOMなし）候補。確定は TBD-NY-10")
    label_value(ws, 12, "世代管理", "TBD-NY-09")
    section(ws, 14, "■ 処理フロー", 8)
    header_row(ws, 15, ["STEP", "処理内容", "入力", "出力", "例外時の扱い", "備考"])
    for i, row in enumerate(spec["steps_l1"], 16):
        data_row(ws, i, list(row))

    # ---- 03 Layer② ----
    ws = wb["03_Layer②設計"]
    clear_sheet(ws)
    title(ws, "3. Layer② 設計（GCS → DWH）")
    section(ws, 4, "■ 設計条件")
    label_value(ws, 5, "取込対象ファイル", "対象外（本IFはトラン。IF一覧どおり Layer② 無）")
    label_value(ws, 6, "Intakeテーブル", "－")
    section(ws, 8, "■ 処理フロー", 7)
    header_row(ws, 9, ["STEP", "処理内容", "入力", "出力", "例外時の扱い", "備考"])
    data_row(ws, 10, ["1", "対象外。Intake しない", "－", "－", "－", "－"])

    # ---- 04 Layer③ ----
    ws = wb["04_Layer③設計"]
    clear_sheet(ws)
    title(ws, "4. Layer③ 設計（DWH・GCS ↔ 業務システム）")
    ws.cell(3, 2, "方針: DataSpider は型変換・フィールド選別をしない（全フィールド通過）。").font = font(10)
    ws.cell(3, 2).fill = fill(WARN)
    section(ws, 5, "■ 設計条件")
    label_value(ws, 6, "連携先システム", "Sinops-R")
    label_value(ws, 7, "出力対象", f"論理 {spec['file_logic']}／物理 {spec['file_phys']}")
    label_value(ws, 8, "参照", "西友連携GCS上の Layer① 成果物。二次加工しない")
    label_value(ws, 9, "出力先", "Sinops 取込（差分。予定は TBD-NY-08）")
    label_value(ws, 10, "連携タイミング", "Layer① 配置後（TBD-NY-02）")
    section(ws, 12, "■ 処理フロー", 7)
    header_row(ws, 13, ["STEP", "処理内容", "入力", "出力", "例外時の扱い", "備考"])
    for i, row in enumerate(spec["steps_l3"], 14):
        data_row(ws, i, list(row))

    # ---- 05 L① ----
    ws = wb["05_項目マッピング(Layer①)"]
    clear_sheet(ws)
    title(ws, "5. 項目マッピング — Layer①（型変換・選別・編集）")
    ws.cell(2, 2, "本設計書の中核。Phase1 ①②③の結果をここに落とし込む。").font = font(10)
    ws.cell(3, 2, "方針: 型変換・選別・コード変換・編集は本シート。便区分は固定値 1。").font = font(10)
    ws.cell(3, 2).fill = fill(WARN)
    headers = [
        "No", "【受信先】テーブル", "【受信先】項目名", "物理名", "型", "桁", "必須",
        "【送信元】テーブル", "【送信元】項目名", "物理名", "型", "桁", "必須",
        "マッピング区分", "変換ルールID／変換内容", "Phase1 GAP No.", "関連課題No.", "確定状況", "備考",
    ]
    header_row(ws, 6, headers)
    recv = f"Sinops / {spec['file_logic']}"
    for i, m in enumerate(spec["map_l1"], 7):
        no, recv_item, src_item, kbn, rule, gap, status, note = m
        lay = next(x for x in spec["layout"] if x[0] == no)
        _, _, phys, typ, dig, _, must, fixed, _, _ = lay
        warn = {16} if fixed == "1" else set()  # highlight 変換列 via index+2 later
        values = [
            no, recv, recv_item, phys, typ, dig, must,
            spec["src_table"], src_item, "—", "—", "—", "—",
            kbn, rule, gap, "G-03/G-06" if "便" in recv_item else "", status, note,
        ]
        data_row(ws, i, values)
        if fixed == "1":
            ws.cell(i, 16).fill = fill(WARN)  # 変換内容 col = start 2 + 14 = 16

    # ---- 05 L② ----
    ws = wb["05_項目マッピング(Layer②)"]
    clear_sheet(ws)
    title(ws, "5. 項目マッピング — Layer②（GCS→DWH Intake）")
    ws.cell(2, 2, "対象外（トラン）。Intake しない。").font = font(10)
    header_row(ws, 4, headers[:15])
    data_row(ws, 5, ["－"] + ["対象外"] * 14)

    # ---- 05 L③ ----
    ws = wb["05_項目マッピング(Layer③)"]
    clear_sheet(ws)
    title(ws, "5. 項目マッピング — Layer③（連携用GCS → Sinops）")
    ws.cell(2, 2, "方針: DataSpider Layer③ は全フィールド転送。マッピング区分は直連携。変換は 05_L①。").font = font(10)
    header_row(ws, 5, headers)
    for i, lay in enumerate(spec["layout"], 6):
        no, item, phys, typ, dig, _, must, fixed, edit, note = lay
        data_row(ws, i, [
            no, f"Sinops / {spec['file_logic']}", item, phys, typ, dig, must,
            f"連携用GCS / {spec['file_phys']}", item, phys, typ, dig, must,
            "直連携（全項目通過）", "変換なし（Layer①済）", "－", "－", "確定", note or edit,
        ])

    # ---- 07 Sinops layout ----
    # sheet may be named 07_ファイルレイアウト(Sinops)
    sheet07 = None
    for name in wb.sheetnames:
        if name.startswith("07_ファイルレイアウト(Sinops"):
            sheet07 = wb[name]
            break
    if sheet07 is None:
        sheet07 = wb.create_sheet("07_ファイルレイアウト(Sinops)")
    ws = sheet07
    clear_sheet(ws)
    title(ws, "7. ファイルレイアウト（成果物）")
    ws.cell(2, 2, "Layer① OUT＝Layer③ IN（西友連携GCS・物理名 _YYYYMMDDhhmmss）").font = font(10, False, GRAY)
    section(ws, 4, "■ ファイル仕様")
    label_value(ws, 5, "ファイル論理名", spec["file_logic"])
    label_value(ws, 6, "ファイル物理名", spec["file_phys"])
    label_value(ws, 7, "レコード種別", "単一")
    label_value(ws, 8, "文字コード", "UTF-8（BOMなし）候補 TBD-NY-10")
    label_value(ws, 9, "改行コード", "LF 候補（TBD-NY-10）")
    label_value(ws, 10, "区切り文字", "タブ（TSV）")
    label_value(ws, 11, "囲み文字", "なし")
    label_value(ws, 12, "ヘッダ行", "無")
    label_value(ws, 13, "圧縮", "なし")
    section(ws, 15, "■ 項目明細", 11)
    header_row(ws, 16, ["No", "項目名", "物理名", "型", "桁", "小数", "必須", "初期値・固定値", "編集仕様", "備考"])
    for i, lay in enumerate(spec["layout"], 17):
        data_row(ws, i, list(lay))
        if lay[7] == "1":
            for c in range(2, 12):
                ws.cell(i, c).fill = fill(WARN)

    # ---- 08 ----
    ws = wb["08_エラー処理"]
    clear_sheet(ws)
    title(ws, "8. エラー処理")
    ws.cell(2, 2, "本IF固有。全体共通は A-7 参照。").font = font(10, False, GRAY)
    header_row(ws, 5, ["エラーID", "発生箇所", "検知条件", "レベル", "処理", "通知先・リラン方法", "備考"])
    errs = [
        ("ER-NY-001", "Layer① 抽出", f"{spec['src_table']} 取得失敗", "エラー", "処理中断", "Hinemos 通知後リラン", ""),
        ("ER-NY-002", "Layer① 変換", "必須欠落・非数値・日付不正", "エラー", "ファイル中断（レコード単位は TBD-NY-11）", "Hinemos 通知", "便は固定1のため欠損扱いにしない"),
        ("ER-NY-003", "Layer① 配置", "西友連携GCSアップロード失敗", "エラー", "処理中断", "Hinemos 通知後リラン", "TBD-NY-03"),
        ("ER-NY-004", "Layer③ 取得", "連携用GCSに対象ファイル無し／取得失敗", "エラー", "処理中断", "西友 DSS 運用通知", ""),
        ("ER-NY-005", "Layer③ 取込", "Sinops 取込失敗", "エラー", "処理中断", "西友 DSS／Sinops 運用通知", ""),
        ("ER-NY-006", "Layer① 件数", "0件ファイル", "警告", "空ファイル方針 TBD-NY-12。継続またはスキップ", "補充/運用へ通知", ""),
    ]
    for i, e in enumerate(errs, 6):
        data_row(ws, i, list(e))

    # ---- 09 ----
    ws = wb["09_確認事項・前提"]
    clear_sheet(ws)
    title(ws, "9. 確認事項・前提（TBD管理）")
    ws.cell(2, 2, "全件クローズが詳細設計完了条件。便区分固定値1は本案で確定（G-03/G-06 を本IF範囲でクローズ）。").font = font(10)
    header_row(ws, 5, ["TBD-ID", "区分", "内容", "関連項目・箇所", "依頼先", "期限", "状態", "回答・決着内容", "課題管理表No."])
    tbds = [
        ("TBD-NY-01", "前提（確定）", "抽出元テーブル", "02 抽出元／05 送信元", "－", TODAY, "完了",
         f"{spec['src_label']}（2026-10-05 確定）", "G11/G12"),
        ("TBD-NY-02", "確認事項", "日次タイミング・対象業務日（前日分／当日含む未来）", "01 タイミング", "波多野さん／運用", "2026/10/10", "確認中", "", ""),
        ("TBD-NY-03", "確認事項", "西友連携GCSフォルダ（from_to_連番）", "02/04 GCS", "末松さん", "2026/10/10", "確認中", "", ""),
        ("TBD-NY-04", "確認事項", "想定件数・データ量", "01", "Sinops", "2026/10/17", "確認中", "", ""),
        ("TBD-NY-05", "確認事項", "伝票No のキー揃え・空白時の扱い（予定↔実績）", "05 伝票No", "波多野さん", "2026/10/17", "確認中", "", "G11-04/G12-05"),
        ("TBD-NY-06", "確認事項", "入荷予定数量：源がバラか発注単位数か（×発注単位要否）", "05 数量", "波多野さん", "2026/10/10", "確認中", "", "G12-02"),
        ("TBD-NY-07", "確認事項", "コメント（発注データ区分→文言）の値表", "05 コメント", "波多野さん", "2026/10/17", "確認中", "", "G12-03"),
        ("TBD-NY-08", "確認事項", "Sinops 取込が差分か全件か", "04 Layer③", "Sinops", "2026/10/10", "確認中", "", "G12-07"),
        ("TBD-NY-09", "確認事項", "再送時の世代・上書き", "02 世代管理", "運用", "2026/10/17", "確認中", "", ""),
        ("TBD-NY-10", "確認事項", "文字コード・改行の最終確定", "07", "波多野さん", "2026/10/10", "確認中", "", ""),
        ("TBD-NY-11", "確認事項", "変換エラーをファイル中断かレコード退避か", "08 ER-NY-002", "運用", "2026/10/17", "確認中", "", ""),
        ("TBD-NY-12", "確認事項", "0件ファイルの扱い", "08 ER-NY-006", "補充部", "2026/10/17", "確認中", "", ""),
        ("TBD-NY-BIN", "前提（確定）", "便区分は固定値 1。ソース便コードは参照しない", "05/07 便区分", "－", TODAY, "完了",
         "sinopsは便設定を持たない。必須項目のため定数1を連携（2026-09-18会議／本設計）", "G-03/G-06"),
    ]
    for i, t in enumerate(tbds, 6):
        data_row(ws, i, list(t))
        if t[0] in ("TBD-NY-BIN", "TBD-NY-01"):
            for c in range(2, 11):
                ws.cell(i, c).fill = fill(WARN)

    # widths
    for s in wb.worksheets:
        s.column_dimensions["A"].width = 3
        s.column_dimensions["B"].width = 22
        for col in range(3, 20):
            s.column_dimensions[get_column_letter(col)].width = 14
        s.column_dimensions["C"].width = 28
        s.column_dimensions["O"].width = 36
        s.column_dimensions["P"].width = 40

    wb.save(out_xlsx)
    print(f"saved {out_xlsx.name}")
    return out_xlsx


def refresh_dataflow(if_no: int):
    """既存 Excel の Data Flow 図だけ差し替え（本文は維持）。"""
    base = SPECS[if_no]
    spec = {**base, "if_no": if_no}
    png_path = DD / spec["png"]
    make_png(spec, png_path)
    make_drawio(spec, DD / spec["drawio"])
    out_xlsx = DD / spec["outfile"]
    wb = load_workbook(out_xlsx)
    ws = wb["Data Flow"]
    if hasattr(ws, "_images"):
        ws._images = []
    clear_sheet(ws)
    title(ws, f"Data Flow（draw.io より更新 {TODAY}）")
    ws.cell(2, 2, f"下図：往路 Data Flow（発注勧告と同型の泳道構図）。出典 {spec['drawio']}。便区分=固定値1。").font = font(10, False, GRAY)
    img = XLImage(str(png_path))
    img.width = 1100
    img.height = 602
    ws.add_image(img, "B4")
    wb.save(out_xlsx)
    print(f"refreshed dataflow → {out_xlsx.name}")


def main():
    import sys
    if len(sys.argv) > 1 and sys.argv[1] == "--dataflow-only":
        for if_no in (11, 12):
            refresh_dataflow(if_no)
        return
    for if_no in (11, 12):
        build_one(if_no)


if __name__ == "__main__":
    main()
