# -*- coding: utf-8 -*-
"""12/08 GCS截图（snd-trc-dwh-dev）证据でユーザー手动整理版LISTを再判定する。
ファイル存在確認行＝準備OK＋No列赤。SDHSUMSMT_COMMONはフォルダ存在のみ＝備考注明・赤なし。"""
import pathlib
import shutil
from collections import Counter

import openpyxl
from openpyxl.styles import Font, PatternFill

HERE = pathlib.Path(__file__).resolve().parent
TARGET = pathlib.Path("/Users/treqd/Downloads/データ準備確認LIST_FROM_DBGET_20261208.xlsx")
COPY = HERE / "データ準備確認LIST_FROM_DBGET_手动再判定_20261208.xlsx"

# 截图1: snd-trc-dwh-dev/MST_TBL_COMMON（12/08 馬暁妮アップロード・ファイルレベル確認）
PRESENT = {
    "VARIETIES.gz", "SUBSEGMENTS.gz", "SUBDEPARTMENTS.gz", "SALEGROUPS.gz", "SALEGROUPBRANCHES.gz",
    "PURCHASEGROUPS.gz", "PURCHASEGROUPBRANCHES.gz", "PRODUCTSTAXTYPE.gz", "PRODUCTS.gz", "PRODUCTS_SABUN.gz",
    "ORGANIZATIONS.gz", "MST_TORIHIKI.gz", "MST_TORIHIKI_SABUN.gz", "LINES.gz", "JAN_TEN_ISSTOPORDER.mat",
    "ITEMS.gz", "FOOTHOLDS.gz", "DIVISIONS.gz", "DIFBRANCHSALESINFO_SABUN.gz", "DIFBRANCHPURCHASEINFO_SABUN.gz",
    "DEPARTMENTS.gz", "BUNDLES.gz", "BRANCHES.gz", "BLOCKS.gz", "AREAS.gz",
}
# 截图2: snd-trc-dwh-dev/SDHSUMSMT_COMMON（フォルダのみ確認・中身未確認）
FOLDERS = {"ZAIKO", "URE", "HAIKI", "HACHU", "ALLSIRE"}
PREFIX = "snd-trc-dwh-dev/"

wb = openpyxl.load_workbook(TARGET)
ws = wb["01_準備確認LIST"]
RED = PatternFill("solid", fgColor="FF0000")
WHITE_BOLD = Font(name="Yu Gothic", size=10, bold=True, color="FFFFFF")

stats = Counter()
for r in range(2, ws.max_row + 1):
    if not ws.cell(row=r, column=3).value:
        continue
    src = str(ws.cell(row=r, column=8).value or "")
    fname = str(ws.cell(row=r, column=6).value or "")
    judge_cell = ws.cell(row=r, column=11)
    remark_cell = ws.cell(row=r, column=12)
    remark = str(remark_cell.value or "")
    add = ""
    if src.startswith(PREFIX + "MST_TBL_COMMON/"):
        if fname in PRESENT:
            stats["ファイル存在確認"] += 1
            judge_cell.value = "準備OK"
            add = "12/08截图: snd-trc-dwh-dev/MST_TBL_COMMON にファイル存在確認（馬暁妮アップロード）→準備OK再判定"
            ws.cell(row=r, column=1).fill = RED
            ws.cell(row=r, column=1).font = WHITE_BOLD
        else:
            stats["MST_TBL_COMMONに記載なし"] += 1
            add = "12/08截图: MST_TBL_COMMON 一覧に当該ファイルなし（要確認）"
    elif src.startswith(PREFIX + "SDHSUMSMT_COMMON/"):
        sub = src[len(PREFIX + "SDHSUMSMT_COMMON/"):].split("/")[0]
        if sub in FOLDERS:
            stats["フォルダ存在・ファイル未確認"] += 1
            add = f"12/08截图: SDHSUMSMT_COMMON/{sub} フォルダ存在のみ確認。ファイルレベルは未確認（赤标识なし）"
        else:
            stats["SDHSUMSMT_COMMONに記載なし"] += 1
            add = f"12/08截图: SDHSUMSMT_COMMON に {sub} フォルダなし（要確認）"
    else:
        stats["截图対象外（他バケット/DB）"] += 1
    if add:
        remark_cell.value = (remark + " / " if remark else "") + add

ws0 = wb["00_サマリ"]
old = None
for r in range(1, ws0.max_row + 1):
    v = ws0.cell(row=r, column=1).value
    if isinstance(v, str) and v.startswith("■ 12/08截图再判定"):
        old = r
        break
if old:
    ws0.delete_rows(old, ws0.max_row - old + 1)
end = 0
for r in range(1, ws0.max_row + 1):
    if ws0.cell(row=r, column=1).value is not None:
        end = r
rr = end + 2
for line in [
    "■ 12/08截图再判定（snd-trc-dwh-dev・手动整理版に対して実施）",
    f"　・ファイル存在確認（MST_TBL_COMMON 25ファイル）: {stats['ファイル存在確認']}行 → 準備OKに再判定＋No列を赤标识。",
    f"　・フォルダ存在のみ（SDHSUMSMT_COMMON: ZAIKO/URE/HAIKI/HACHU/ALLSIRE）: {stats['フォルダ存在・ファイル未確認']}行 → 判定据え置き・备注にファイルレベル未確認と注明（赤なし）。",
    f"　・截图対象外（lv3-trc-jiha-stg / ods-seiyu-dev / DBGET等）: {stats['截图対象外（他バケット/DB）']}行 → 判定据え置き。",
    "　・赤Noの意味＝12/08截图でdevバケットにデータ存在を確認した行。存在＝疎通OKではなく、経路疎通は原本状態どおり。",
    "　・截图はdev対象。prd取得NG9件（WBS 2.3.x作成対象）の判定は変更しない。",
]:
    ws0.cell(row=rr, column=1, value=line).font = Font(name="Yu Gothic", size=10)
    rr += 1

wb.save(TARGET)
shutil.copyfile(TARGET, COPY)
print("updated:", TARGET)
print("copy:", COPY)
print(dict(stats))
jud = Counter()
for r in range(2, ws.max_row + 1):
    if ws.cell(row=r, column=3).value:
        jud[ws.cell(row=r, column=11).value] += 1
print("judge:", dict(jud))