# -*- coding: utf-8 -*-
"""ユーザー確認の最新準備状況（12/08）をPMI留档版として保存する。
準備OK＝本番からテスト環境へ取得済み、の口径でサマリを書き換え、準備OK行のNoを赤标识する。"""
from copy import copy
import openpyxl
from openpyxl.styles import PatternFill, Font

SRC = "/Users/treqd/Downloads/データ準備確認LIST_20261208.xlsx"
DST = "データ準備確認LIST_20261208.xlsx"

JUDGE_FILL = {
    "準備OK": "C6EFCE",
    "取得NG": "FFC7CE",
    "未検証": "FFEB9C",
    "設定未定": "FCE4D6",
    "DBGETへ移管": "DDEBF7",
    "対象外": "D9D9D9",
}
RED = PatternFill("solid", fgColor="FF0000")

wb = openpyxl.load_workbook(SRC)
ws = wb["01_準備確認LIST"]

stats = {}
red_nos = []
for r in range(2, ws.max_row + 1):
    if not ws.cell(row=r, column=3).value:
        continue
    j = ws.cell(row=r, column=11).value
    stats[j] = stats.get(j, 0) + 1
    c1 = ws.cell(row=r, column=1)
    if j == "準備OK":
        c1.fill = RED
        c1.font = Font(name="BIZ UDMincho", size=10, bold=True, color="FFFFFF")
        red_nos.append(r - 1)
    else:
        c1.fill = PatternFill(fill_type=None)
    if j in JUDGE_FILL:
        ws.cell(row=r, column=11).fill = PatternFill("solid", fgColor=JUDGE_FILL[j])
    rem = ws.cell(row=r, column=12).value
    if rem and " / " in rem:
        parts = rem.split(" / ")
        dedup = list(dict.fromkeys(parts))
        if len(dedup) != len(parts):
            ws.cell(row=r, column=12).value = " / ".join(dedup)

ws0 = wb["00_サマリ"]
L = {
    4: "　準備OK＝本番(prd)からテスト環境へ取得済み（12/08ユーザー確認の状況）。未検証＝ーまたは空欄。設定未定＝END未定・SV接続キー未定など設定が埋まっていない。",
    5: "　取得NG＝12/08時点でテスト環境へ未取得（mod_loc_item＝未取得／KANKOKU・SUBKANKOKU＝シノプス提供待ち）。",
    7: "　※準備OKはデータ取得済みの意味。業務データの内容一致（件数・値）は1→1経路テストで別途確認する。",
    16: "　・計48行（FROM 42／DBGET 6）：準備OK 43・取得NG 3・DBGETへ移管 1・対象外 1。",
    17: "　・12/08取得チェック時の取得NG10件のうち7件は取得済み（HAIKI 2・客数/売上/時間帯 3＝今回新規集計SV→集計GCS経路、STD_VENDORRESTSET・CAOCONFIG）。残3件＝mod_loc_item（未取得）・KANKOKU／SUBKANKOKU（シノプス提供）。",
    18: "　・残NGの担当：KANKOKU／SUBKANKOKU＝Sinops勧告（波多野・鳥越、WBS 2.3.7）。mod_loc_item＝WBS明示行なし（Q14・李青廷／張艶確認）。",
    19: "　・DBGET業務6行＝準備OK 5（本番DBから取得済み）＋対象外 1（新旧JANマッピング→不要）。備考のSV接続キー未定はTBL設定側の話でデータ取得とは別。接続テスト2行（TEST_MS／TEST_PG）は本版に不含（手动再判定版参照）。",
    20: "　・取得状況は12/08ユーザー確認が最終。12/08截图（devバケット）再判定は中間状況であり本版で置き換え。",
    22: "　・詳細な疑義・取得NGとWBS対応はPMI留档のデータ準備確認LIST_FROM_DBGET_20261208.xlsx（02_要確認事項／03_取得NG_WBS対応_1208）を参照。",
    24: "■ 12/08 データ準備状況（ユーザー確認・最終）",
    25: "　・準備OK 43行＝本番からテスト環境へ取得済み。該当行のNo列を赤标识。",
    26: "　・取得NG 3行：mod_loc_item（西友DWH/ods-seiyu-dev・未取得）、KANKOKU／SUBKANKOKU（シノプス提供待ち）。",
    27: "　・DBGETへ移管 1行（FROM側新旧JANマッピング→DBGET側で管理）、対象外 1行（DBGET側新旧JANマッピング→不要）。",
    28: "　・STD_VENDORRESTSET／CAOCONFIGはEND＝未定だがデータ取得済み。END設定は別途確定する。",
    29: "　・赤Noの意味＝準備OK（prd→テスト環境取得済み）。内容一致は1→1経路テストで別途確認。",
    30: "　・経緯：12/08截图（snd-trc-dwh-dev）による26行再判定は中間状況。新規集計SV→集計GCS経路・DBGET取得を含め本確認で置き換え。",
}
for r, text in L.items():
    ws0.cell(row=r, column=1).value = text
ws0.cell(row=30, column=1).font = copy(ws0.cell(row=29, column=1).font)

wb.save(DST)
print("saved:", DST)
print("judges:", stats)
print("red No count:", len(red_nos))
print("red No:", red_nos)