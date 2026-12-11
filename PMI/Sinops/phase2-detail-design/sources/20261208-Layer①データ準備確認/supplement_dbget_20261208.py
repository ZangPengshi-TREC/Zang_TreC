# -*- coding: utf-8 -*-
"""手动再判定版に不足していたDBGET接続テスト2行（TEST_MS/TEST_PG）を補完する。"""
from copy import copy
import openpyxl
from openpyxl.styles import PatternFill

PATH = "データ準備確認LIST_FROM_DBGET_手动再判定_20261208.xlsx"

TEST_ROWS = [
    ["=row()-1", "DBGET", "TEST_MS", "テストデータ（MS接続テスト）", "MS",
     "SQL_GET_TEST → TEST_MS.gz", "sdhlsctls01", "MS SQLServer MasterDB:1433",
     "/DEX/LV3/CS/${sday}/TEST_MS.gz", "/RCV/SEMAPHORE/DBGET/${sday}/TEST_MS.gz.END",
     "準備OK", "接続テスト行（業務データではない）。原本疎通〇。12/08補完。", "TBL(DBGET)!3"],
    ["=row()-1", "DBGET", "TEST_PG", "テストデータ（PG接続テスト）", "MS",
     "SQL_GET_TEST → TEST_PG.gz", "未定（SVキー空欄）", "MS SQLServer MasterDB:5432（DB区分=MSだがポートはPG系）",
     "/DEX/LV3/CS/${sday}/TEST_PG.gz", "/RCV/SEMAPHORE/DBGET/${sday}/TEST_PG.gz.END",
     "設定未定", "SV接続キー未定（STG接続先の確定が必要）／DB区分=MSだがポート5432（PG系）。テスト行の要修正/削除。12/08補完。", "TBL(DBGET)!4"],
]

wb = openpyxl.load_workbook(PATH)
ws = wb["01_準備確認LIST"]

dbget_rows = [r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=2).value == "DBGET"]
if any(ws.cell(row=r, column=3).value == "TEST_MS" for r in dbget_rows):
    raise SystemExit("TEST_MS already present; nothing to do")

start = dbget_rows[0]
old = []
for r in dbget_rows:
    old.append([(ws.cell(row=r, column=c).value, copy(ws.cell(row=r, column=c)._style)) for c in range(1, 14)])

judge_fill = {}
for r in range(2, ws.max_row + 1):
    j = ws.cell(row=r, column=11).value
    if j and j not in judge_fill:
        judge_fill[j] = copy(ws.cell(row=r, column=11).fill)

seq = []
for vals in TEST_ROWS:
    cells = []
    for c in range(1, 14):
        style = copy(old[0][c - 1][1])
        cells.append((vals[c - 1], style))
    seq.append(cells)
seq.extend(old)

for i, cells in enumerate(seq):
    r = start + i
    for c in range(1, 14):
        cell = ws.cell(row=r, column=c)
        cell.value, cell._style = cells[c - 1]
    j = ws.cell(row=r, column=11).value
    if j in judge_fill:
        ws.cell(row=r, column=11).fill = copy(judge_fill[j])
    ws.row_dimensions[r].height = 16.5

end = start + len(seq) - 1
ws.auto_filter.ref = f"A1:M{end}"

ws0 = wb["00_サマリ"]
ws0.cell(row=16, column=1).value = (
    "　・FROM 42行・DBGET 8行（計50行）。12/08截图（dev）でFROM 26行を準備OKに再判定（No列赤）。prd取得NG9件はWBS 2.3.x作成対象として据え置き。")
ws0.cell(row=19, column=1).value = (
    "　・DBGET 8行＝接続テスト2（TEST_MS＝疎通〇／TEST_PG＝SVキー空欄＋ポート不整合）＋業務6。業務6行は全件SV接続キー未定で検証に着手できない。STG接続先の確定が最優先。")
note = "　・12/08補完：DBGET接続テスト2行（TEST_MS=TBL(DBGET)!3・TEST_PG=!4）を手动版に追加。DB接続は截图で確認できないため截图再判定の対象外。"
last = max(r for r in range(1, ws0.max_row + 1) if ws0.cell(row=r, column=1).value is not None)
if not any(str(ws0.cell(row=r, column=1).value or "").startswith("　・12/08補完") for r in range(1, last + 1)):
    tgt = last + 1
    ws0.cell(row=tgt, column=1).value = note
    ws0.cell(row=tgt, column=1).font = copy(ws0.cell(row=last, column=1).font)

wb.save(PATH)
print("supplemented:", PATH, "DBGET rows now:", len(seq), "list end row:", end)