# -*- coding: utf-8 -*-
"""「データ一覧（FROM）」页のみを参照した整理LISTを新規作成する。
TBL(FROM)/TBL(TO)/TBL(DBGET) は参照しない。原本の合併セル展開・複数行分割・同上継承のみ整理として実施。"""
import datetime
import pathlib
from collections import Counter

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = pathlib.Path(__file__).resolve().parent
SRC = "/Users/treqd/Downloads/開発整理Layer①.xlsx"
OUT = HERE / "データ一覧FROM_整理_20261208.xlsx"

wb_src = openpyxl.load_workbook(SRC, data_only=True)
ws = wb_src["データ一覧（FROM）"]

# 合併セルを展開（グループ列の値を範囲内に充填）
fill = {}
for m in ws.merged_cells.ranges:
    if m.min_row < 4 or m.max_row > 49 or m.max_col > 23:
        continue
    top = ws.cell(row=m.min_row, column=m.min_col).value
    for r in range(m.min_row, m.max_row + 1):
        for c in range(m.min_col, m.max_col + 1):
            fill[(r, c)] = top

def val(r, c):
    v = fill.get((r, c), ws.cell(row=r, column=c).value)
    if isinstance(v, datetime.time):
        return v.strftime("%H:%M")
    if isinstance(v, str):
        return v.strip()
    return v

HDR = ["No", "原本項番", "関連IF", "SYS", "区分", "ファイル名称", "ファイルID", "元サーバ",
       "GCSである？", "開発必要？", "元GCS置き時間", "Type", "件数", "データ形式", "おすすめ時間",
       "サイズ(MB)", "データ元パス（GCS） sday=YYYYMMDD", "IFサーバー置き場（LV3）同期用 sday=YYYYMMDD", "備考"]

out_rows = []
last_note = ""
for r in range(4, 50):
    fid_raw = val(r, 6)
    if not fid_raw:
        continue
    fids = [p.strip() for p in str(fid_raw).splitlines() if p.strip()]
    names = [p.strip() for p in str(val(r, 5) or "").splitlines() if p.strip()]
    note = val(r, 23) or ""
    if note == "同上":
        note = last_note
    elif note:
        last_note = note
    gcs = val(r, 16) or ""
    lv3 = val(r, 22) or ""
    extra = []
    if gcs == "　":
        gcs = ""
    if "snd-trc-dwh-snd-trc-dwh-" in gcs:
        gcs = gcs.replace("snd-trc-dwh-snd-trc-dwh-", "snd-trc-dwh-")
        extra.append("原本のパス前置重複(snd-trc-dwh-snd-trc-dwh-prd)をsnd-trc-dwh-prdに修正")
    if not gcs:
        extra.append("原本にGCS元パスの記載なし（要確認）")
    for i, fid in enumerate(fids):
        name = names[i] if len(names) == len(fids) else (val(r, 5) or "")
        g, l = gcs, lv3
        ex = list(extra)
        if len(fids) > 1 and i > 0:
            g, l = "", ""
            ex.append(f"原本は同一セルに{fids[0]}のパスのみ記載。{fid}のパスは要確認")
        if g and fid + "_SABUN" in g and val(r, 11) != "差分":
            ex.append(f"ファイルID={fid}だがパスは_SABUN（差分）。全量/差分の範囲要確認")
        remarks = " / ".join([n for n in [note] + ex if n])
        out_rows.append([
            len(out_rows) + 1, val(r, 1), val(r, 2), val(r, 3), val(r, 4), name, fid, val(r, 7),
            val(r, 8), val(r, 9), val(r, 10), val(r, 11), val(r, 12), val(r, 13), val(r, 14),
            val(r, 15), g, l, remarks,
        ])

wb = openpyxl.Workbook()
HDR_FILL = PatternFill("solid", fgColor="1F4E79")
HDR_FONT = Font(name="Yu Gothic", bold=True, color="FFFFFF", size=10)
BODY = Font(name="Yu Gothic", size=10)
THIN = Border(*[Side(style="thin", color="BFBFBF")] * 4)

ws1 = wb.active
ws1.title = "01_データ一覧FROM"
ws1.append(HDR)
for c in range(1, len(HDR) + 1):
    cell = ws1.cell(row=1, column=c)
    cell.fill = HDR_FILL
    cell.font = HDR_FONT
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    cell.border = THIN
for row in out_rows:
    ws1.append(row)
    r = ws1.max_row
    for c in range(1, len(HDR) + 1):
        cell = ws1.cell(row=r, column=c)
        cell.font = BODY
        cell.border = THIN
        cell.alignment = Alignment(vertical="top", wrap_text=(c in (3, 6, 10, 17, 18, 19)))
    g = ws1.cell(row=r, column=9)
    if g.value == "〇":
        g.fill = PatternFill("solid", fgColor="C6EFCE")
    elif g.value == "✖":
        g.fill = PatternFill("solid", fgColor="FFC7CE")
    d = ws1.cell(row=r, column=10)
    dv = str(d.value or "")
    if dv and dv != "ー" and "開発完了" not in dv and "開発不要" not in dv:
        d.fill = PatternFill("solid", fgColor="FFEB9C")
    elif "開発完了" in dv or "開発不要" in dv:
        d.fill = PatternFill("solid", fgColor="DDEBF7")
for c, w in enumerate([5, 8, 30, 10, 8, 26, 26, 18, 9, 26, 14, 8, 8, 9, 14, 9, 62, 62, 60], 1):
    ws1.column_dimensions[get_column_letter(c)].width = w
ws1.freeze_panes = "D2"
ws1.auto_filter.ref = f"A1:S{len(out_rows) + 1}"

ws0 = wb.create_sheet("00_サマリ", 0)
ws0.append(["データ一覧（FROM）整理LIST"])
ws0["A1"].font = Font(name="Yu Gothic", bold=True, size=14, color="1F4E79")
ws0.append(["作成日: 2026-12-08 / 唯一の出典: 開発整理Layer①.xlsx「データ一覧（FROM）」（TBL系シートは参照しない）"])
ws0.append([])
ws0.append(["区分", "件数"])
for c in (1, 2):
    cell = ws0.cell(row=4, column=c)
    cell.fill = HDR_FILL
    cell.font = HDR_FONT
    cell.border = THIN
ws0.append(["整理後行数", len(out_rows)])
ws0.append(["GCSである？ 〇", sum(1 for r in out_rows if r[8] == "〇")])
ws0.append(["GCSである？ ✖", sum(1 for r in out_rows if r[8] == "✖")])
ws0.append(["GCSである？ 空欄", sum(1 for r in out_rows if not r[8])])
ws0.append(["開発必要？ 開発必要あり（layer2/3含む）", sum(1 for r in out_rows if r[9] and r[9] != "ー" and "開発完了" not in str(r[9]) and "開発不要" not in str(r[9]))])
ws0.append(["開発必要？ 開発完了/開発不要", sum(1 for r in out_rows if r[9] and ("開発完了" in str(r[9]) or "開発不要" in str(r[9])))])
ws0.append(["開発必要？ ー/空欄", sum(1 for r in out_rows if not r[9] or r[9] == "ー")])
for r in range(5, 12):
    for c in (1, 2):
        cell = ws0.cell(row=r, column=c)
        cell.font = BODY
        cell.border = THIN
ws0.append([])
ws0.append(["元サーバ別件数"])
ws0.cell(row=ws0.max_row, column=1).font = Font(name="Yu Gothic", bold=True, size=10)
for k, n in Counter(r[7] or "（空欄）" for r in out_rows).most_common():
    ws0.append([k, n])
    for c in (1, 2):
        ws0.cell(row=ws0.max_row, column=c).font = BODY
ws0.append([])
notes = [
    "■ 整理内容（原本の意味は変更しない）",
    "　・合併セル（関連IF/SYS/区分のグループ列、GCSパスの横合併）を展開して全行に充填。",
    "　・複数行セル（項番16: DAILY_DAY_D/DAILY_DAY_PT）を2行に分割。PT行のパスは原本に記載がないため空欄＋要確認备注。",
    "　・備考「同上」は前行の備考を継承して展開。",
    "　・時刻セル（0:30/2:30/3:30）はHH:MM表記に統一。",
    "　・GCSパス前置の重複表記 snd-trc-dwh-snd-trc-dwh-prd は snd-trc-dwh-prd に修正（备注に明記）。",
    "",
    "■ 原本の疑義（备注欄にも記載）",
    "　・GCS元パスの記載なし: 集計3の3件（DAILY_TM_PT/DAILY_DAY_CM/DAILY_DAY_D）、SCHEDULE_PC、MST_Shelf。",
    "　・項番21/22: ファイルIDはPRODUCTS/PRODUCTSTAXTYPEだがパスは_SABUN（差分）。全量/差分の範囲要確認。",
    "　・項番12 新旧紐付け: GCSパス欄が「集計６から新規項目」（パスではない）。元サーバ＝商談SV。",
    "　・項番29/43/44: GCSパス欄が「192.168.1.47DBからデータ取得（dbget）」＝DB取得対象。",
    "　・項番31 棚割マスタ（MST_Shelf）: 元サーバ「商談SV？」・GCS/開発欄空欄＝未確定。",
    "　・項番45 西友CV店舗リスト: GCSなしの固定ファイル（/DEX/LV3/TBL/SEIYUBRANCHES.csv）。",
    "",
    "■ 色の意味",
    "　GCSである？: 〇＝緑（GCSに存在）／✖＝赤（未存在）。開発必要？: 開発必要＝黄／開発完了・開発不要＝青。",
]
for n in notes:
    ws0.append([n])
    ws0.cell(row=ws0.max_row, column=1).font = BODY
ws0.column_dimensions["A"].width = 46
ws0.column_dimensions["B"].width = 10

wb.save(OUT)
print("saved:", OUT)
print("rows:", len(out_rows))
print("GCS:", Counter(r[8] or "（空欄）" for r in out_rows))
print("dev:", Counter(str(r[9])[:12] if r[9] else "（空欄/ー）" for r in out_rows))