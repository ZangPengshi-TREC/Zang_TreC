from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).parent
OUT_R6 = ROOT / "24-25.発注勧告R6" / "ordersv"
OUT_W = ROOT / "22-23.発注勧告W" / "ordersv"
OUT_R6.mkdir(exist_ok=True)
OUT_W.mkdir(exist_ok=True)

BLUE = "1F4E78"
LIGHT_BLUE = "D9EAF7"
LIGHT_YELLOW = "FFF2CC"
LIGHT_RED = "FCE4D6"
LIGHT_GREEN = "E2F0D9"
GRAY = "E7E6E6"
WHITE = "FFFFFF"
THIN = Side(style="thin", color="808080")
LEGEND = "判定凡例：  ○ 直接マッピング可  △ 変換・加工が必要  ✕ GAPあり（要対応）  ― 固定値／非更新／sinops余剰"


def style_header(ws, columns, widths, freeze="A5"):
    ws.freeze_panes = freeze
    ws.auto_filter.ref = ws.dimensions
    for index, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(index)].width = width
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(color=WHITE, bold=True, size=13)
    header_row = 4 if ws.cell(4, 1).value else 3
    for cell in ws[header_row]:
        cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        cell.font = Font(bold=True)


def color_verdict_rows(ws, col, start=5):
    for row_num in range(start, ws.max_row + 1):
        raw = str(ws.cell(row_num, col).value or "")
        first = raw[:1]
        if first == "○":
            fill = LIGHT_GREEN
        elif first == "△":
            fill = LIGHT_YELLOW
        elif first in ("✕", "×"):
            fill = LIGHT_RED
        elif first == "―" or raw.startswith("—"):
            fill = GRAY
        else:
            fill = WHITE
        if str(ws.cell(row_num, 1).value or "").startswith("■"):
            fill = LIGHT_BLUE
        for cell in ws[row_num]:
            cell.fill = PatternFill("solid", fgColor=fill)


def add_intro(ws, title, subtitle, note, columns):
    ws.append([title])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=columns)
    ws.append([subtitle])
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=columns)
    ws.append([note])
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=columns)


SCHEMA = [
    ["テーブル名", "EOB.dbo.EOBTempOrderData_XXXX", "店別物理テーブル", "XXXX＝店舗CD 4桁。例：0072。店舗コード列は持たない"],
    ["TANA_NO", "int NOT NULL", "PK", "棚NO。棚割で初期化。勧告IFでは非更新"],
    ["STEP_NO", "smallint NOT NULL", "PK", "段。棚割で初期化"],
    ["ROW_NO", "smallint NOT NULL", "PK", "列。棚割で初期化"],
    ["PROD_CD", "varchar(16) NOT NULL", "業務KEY／索引", "商品コード。UPDATEマッチングキー"],
    ["ORDER_NUM", "int NULL", "VALUE", "発注数。非日配・日配とも推奨数と同値で更新"],
    ["RCMD_ORDER_NUM", "int NULL", "VALUE", "推奨発注数。非日配・日配とも更新"],
    ["SALES_SUM", "int NULL", "参照", "売数合計。本IFでは非更新"],
    ["USER_CD", "int NOT NULL", "監査", "ユーザーCD。既存ETL例：99990025"],
    ["SCAN_FLG", "tinyint DEFAULT 0 NOT NULL", "制御", "PACERスキャンFLG。非更新"],
    ["IMP_FLG", "tinyint DEFAULT 0 NOT NULL", "制御", "自動確定フラグ。非更新"],
    ["CONF_FLG", "tinyint DEFAULT 0 NOT NULL", "制御", "取り込みフラグ。非更新"],
    ["ORDER_TYPE", "tinyint DEFAULT 0 NOT NULL", "分岐", "0：非日配発注／1：日配発注"],
    ["SCAN_DATE", "datetime NULL", "監査", "スキャン日時。非更新"],
    ["ORDER_NUM_P0", "int NULL", "日配", "日配納品数 Today+0"],
    ["ORDER_NUM_P1", "int NULL", "日配", "日配納品数 Today+1"],
    ["ORDER_NUM_P2", "int NULL", "日配", "日配納品数 Today+2"],
    ["ORDER_NUM_P3", "int NULL", "日配", "日配納品数 Today+3"],
    ["ORDER_NUM_P4", "int NULL", "日配", "日配納品数 Today+4"],
    ["ORDER_NUM_P5", "int NULL", "日配", "日配納品数 Today+5"],
    ["ORDER_NUM_P6", "int NULL", "日配", "日配納品数 Today+6"],
    ["DELIV_DAY_P0", "datetime NULL", "日配", "納品予定日 Today+0"],
    ["DELIV_DAY_P1", "datetime NULL", "日配", "納品予定日 Today+1"],
    ["DELIV_DAY_P2", "datetime NULL", "日配", "納品予定日 Today+2"],
    ["DELIV_DAY_P3", "datetime NULL", "日配", "納品予定日 Today+3"],
    ["DELIV_DAY_P4", "datetime NULL", "日配", "納品予定日 Today+4"],
    ["DELIV_DAY_P5", "datetime NULL", "日配", "納品予定日 Today+5"],
    ["DELIV_DAY_P6", "datetime NULL", "日配", "納品予定日 Today+6"],
]


STORE_MAP_ROWS = [
    ["■ Key項目（sinops R6：店舗＋発注日＋商品＋納品日＋便）"],
    ["1", "○（PK）", "店舗コード", "文字／実態6桁", "店舗CD。例 000072",
     "テーブル名 EOBTempOrderData_XXXX", "XXXX 4桁", "△",
     "店舗コード列は無い。6桁→テーブル名4桁へ変換して対象表を選ぶ。例 000072→0072。切捨て禁止（G02）"],
    ["2", "", "発注日", "yyyymmdd 8桁", "発注指示日",
     "日配Pn算出の入力（候補）", "—", "△",
     "非日配では非更新。日配ではLeadtime算出に使う候補。基準日が発注日かGETDATE()かはG06"],
    ["3", "○（PK）", "商品コード", "文字／実態13桁", "JAN 13桁",
     "PROD_CD", "varchar(16) NOT NULL", "○",
     "文字列のまま設定し先頭ゼロを保持。UPDATEキー。16桁超は不可（G08）"],
    ["4", "○（PK）", "納品日", "yyyymmdd 8桁", "納品予定日",
     "DELIV_DAY_Pn", "datetime NULL", "△",
     "非日配：非更新。日配：n＝納品日−基準日（0〜6）の DELIV_DAY_Pn へ datetime 変換（G06）"],
    ["5", "○（PK）", "便区分", "文字2桁", "便番号",
     "—", "—", "―",
     "sinops側余剰。OrderSVに便区分列は無い"],
    ["■ 非Key項目"],
    ["6", "○（PK）", "仕入先コード", "文字／実態9桁", "仕入先CD",
     "—", "—", "―",
     "OrderSVに仕入先列は無い。非更新"],
    ["7", "", "大分類コード", "文字／実態2桁", "大分類",
     "—", "—", "―", "sinops側余剰"],
    ["8", "", "中分類コード", "文字／実態4桁", "中分類",
     "—", "—", "―", "sinops側余剰"],
    ["9", "", "小分類コード", "文字／実態8桁", "小分類",
     "—", "—", "―", "sinops側余剰"],
    ["10", "", "細目コード", "文字", "固定0",
     "—", "—", "―", "未出力項目。対応不要"],
    ["11", "", "発注バラ数", "整数8桁", "発注単位調整後のバラ総数",
     "RCMD_ORDER_NUM および ORDER_NUM", "int NULL", "○",
     "非日配・日配とも RCMD_ORDER_NUM＝ORDER_NUM＝No.11。No.11＝No.12×No.15。×1000しない。日配は加えて該当ORDER_NUM_Pnにも同値"],
    ["12", "", "発注単位数", "整数8桁", "箱数",
     "—", "—", "―",
     "箱数。RCMD_ORDER_NUMには使わない。検算：No.11＝No.12×No.15"],
    ["13", "", "標準仕入単価", "整数／実態", "仕入単価",
     "—", "—", "―", "OrderSVに単価列は無い"],
    ["14", "", "標準売価", "整数／実態", "売価",
     "—", "—", "―", "OrderSVに売価列は無い"],
    ["15", "", "発注単位", "整数8桁", "1箱あたり個数",
     "—", "—", "―",
     "検算用。RCMD_ORDER_NUMには使わない"],
    ["■ OrderSV側にあってsinops側にない項目"],
    ["—", "PK", "TANA_NO / STEP_NO / ROW_NO", "int/smallint NOT NULL", "棚／段／列",
     "（sinopsに無し）", "PK", "―",
     "棚割でデータ初期化済み。勧告IFはINSERTせず、PROD_CDで既存行をUPDATE（G03確認済）"],
    ["—", "", "ORDER_NUM", "int NULL", "発注数",
     "No.11 発注バラ数", "int", "○",
     "非日配・日配とも推奨数と同値で更新。SCAN_FLG条件は使わない"],
    ["—", "", "ORDER_TYPE", "tinyint NOT NULL", "0非日配／1日配",
     "日配判定", "—", "△",
     "日配=1、非日配=0。判定元マスタはG01"],
    ["—", "", "USER_CD", "int NOT NULL", "ユーザーCD",
     "（採番待ち）", "—", "△",
     "更新時に設定。既存ETL例99990025の流用は未決（G05）"],
    ["—", "", "SALES_SUM / SCAN_FLG / IMP_FLG / CONF_FLG / SCAN_DATE", "—", "売数・制御・スキャン",
     "非更新", "—", "―",
     "既存値を維持"],
    ["—", "", "ORDER_NUM_P0〜P6", "int NULL", "日配納品数 Today+n",
     "No.11（日配時のみ該当n）", "int", "○",
     "非日配は非更新。日配は推奨数・発注数に加え、該当nの納品数を更新（G06はnの決め方）"],
]

WAREHOUSE_MAP_ROWS = [
    ["■ sinops W版 使用項目"],
    ["1", "", "発行日", "整数8桁 yyyymmdd", "発注日相当",
     "日配Pn算出の入力（候補）", "—", "△",
     "非日配では非更新。日配Leadtime算出に使う候補（G06）"],
    ["2", "", "注文№", "文字", "固定0",
     "—", "—", "―", "未使用"],
    ["3", "○（PK）", "仕入先コード", "文字", "仕入先CD",
     "—", "—", "―", "OrderSVに仕入先列は無い"],
    ["4", "", "デポ", "文字", "固定0",
     "—", "—", "―", "未使用"],
    ["5", "", "分類", "整数8桁", "分類コード",
     "—", "—", "―", "sinops側余剰"],
    ["6", "", "メーカー名", "文字", "メーカー名",
     "—", "—", "―", "sinops側余剰"],
    ["7", "○（PK）", "品番", "文字／実態13桁", "JAN",
     "PROD_CD", "varchar(16) NOT NULL", "○",
     "文字列のまま設定し先頭ゼロを保持。UPDATEキー"],
    ["8", "", "品名", "文字", "商品名",
     "—", "—", "―", "sinops側余剰"],
    ["9", "", "注文数量", "整数8桁", "箱数",
     "—", "—", "―",
     "箱数。RCMD_ORDER_NUMには使わない。検算：No.11＝No.9×No.12"],
    ["10", "", "仕入単価", "整数8桁", "仕入単価",
     "—", "—", "―", "OrderSVに単価列は無い"],
    ["11", "", "バラ換算数量", "整数8桁", "発注単位調整後のバラ総数",
     "RCMD_ORDER_NUM および ORDER_NUM", "int NULL", "○",
     "非日配・日配とも RCMD_ORDER_NUM＝ORDER_NUM＝No.11。No.11＝No.9×No.12。×1000しない。日配は加えて該当ORDER_NUM_Pnにも同値"],
    ["12", "", "発注ロット", "整数8桁", "1箱あたり個数",
     "—", "—", "―", "検算用"],
    ["13", "", "特売フラグ", "整数8桁", "固定0",
     "—", "—", "―", "未使用"],
    ["14", "○（PK）", "納品日", "yyyymmdd", "サーバー日付＋調達期間＋休日",
     "DELIV_DAY_Pn", "datetime NULL", "△",
     "非日配：非更新。日配：該当Pnへ datetime 変換（G06）"],
    ["■ OrderSV側にあってsinops側にない項目"],
    ["—", "", "対象テーブル", "EOBTempOrderData_XXXX", "店別テーブル",
     "ファイル名の倉庫コード", "XXXX 4桁", "✕",
     "提示DDLは店舗0072。倉庫XXXXの同名テーブル有無はG09。6桁→4桁変換はG02"],
    ["—", "PK", "TANA_NO / STEP_NO / ROW_NO", "NOT NULL", "棚／段／列",
     "（sinopsに無し）", "PK", "―",
     "棚割でデータ初期化済み。勧告IFはINSERTせずPROD_CDでUPDATE（G03確認済）"],
    ["—", "", "ORDER_NUM", "int NULL", "発注数",
     "No.11 バラ換算数量", "int", "○",
     "非日配・日配とも推奨数と同値で更新。SCAN_FLG条件は使わない"],
    ["—", "", "ORDER_TYPE", "tinyint", "0非日配／1日配",
     "日配判定", "—", "△", "G01"],
    ["—", "", "USER_CD", "int NOT NULL", "ユーザーCD",
     "（採番待ち）", "—", "△", "G05"],
    ["—", "", "ORDER_NUM_P0〜P6 / DELIV_DAY_P0〜P6", "—", "日配納品数／納品予定日",
     "No.11 / No.14（日配時のみ）", "—", "○",
     "非日配は非更新。日配は推奨数・発注数に加え、該当nの納品数と納品予定日を更新"]
]


GAPS_STORE = [
    ["G01", "日配／非日配判定元", "★最高", "kankoku.txt / subkankoku.txt",
     "（ファイル外）", "sinops勧告ファイルにORDER_TYPE無し",
     "ORDER_TYPE tinyint：0非日配／1日配", "判定マスタと設定値を確定", "未確認"],
    ["G02", "店別テーブル名の4桁変換", "★最高", "kankoku.txt / subkankoku.txt",
     "店舗コード(No.1)", "実態6桁文字。例 000072",
     "テーブル名 EOBTempOrderData_XXXX（4桁）", "6桁→4桁の正式変換を確認。切捨て禁止", "未確認"],
    ["G03", "棚割初期化と未存在JAN", "★高", "kankoku.txt / subkankoku.txt",
     "（棚位置なし）", "sinopsにTANA_NO/STEP_NO/ROW_NO無し",
     "EOB行は棚割で初期化済み。勧告IFはINSERTしない",
     "PROD_CDで既存行UPDATEは確定。棚割に無いJANをスキップするかエラーかは未決", "一部確認済"],
    ["G04", "更新対象列", "—", "kankoku.txt / subkankoku.txt",
     "発注バラ数(No.11)／納品日(No.4)", "勧告ファイル",
     "非日配：RCMD_ORDER_NUMとORDER_NUMのみ。日配：加えてORDER_NUM_PnとDELIV_DAY_Pn",
     "SCAN_FLG条件は使わない。推奨数＝発注数＝No.11", "確認済"],
    ["G05", "USER_CD設定値", "★高", "kankoku.txt / subkankoku.txt",
     "（対応なし）", "sinopsにユーザーCD無し",
     "USER_CD int NOT NULL。既存ETL例99990025", "本IF専用コードを確定。流用可否を確認", "未確認"],
    ["G06", "日配スロットPnの決め方", "★最高", "kankoku.txt / subkankoku.txt",
     "発注日(No.2)／納品日(No.4)", "納品日はyyyymmdd。当日・翌日以降でファイルが分かれる",
     "P0=Today+0 … P6=Today+6。既存ETLはGETDATE()基準のLeadtime",
     "基準日、範囲外納品日、非該当スロットの維持／クリアを確定", "未確認"],
    ["G07", "推奨発注数量", "—", "kankoku.txt / subkankoku.txt",
     "発注バラ数(No.11)", "発注単位調整後のバラ総数。No.11＝No.12×No.15",
     "RCMD_ORDER_NUM int。1000倍格納ではない",
     "No.11を直接設定。×1000しない", "確認済"],
    ["G08", "PROD_CD桁数", "★中", "kankoku.txt / subkankoku.txt",
     "商品コード(No.3)", "13桁JAN文字",
     "varchar(16)", "文字列保持。仕入JAN変換の要否を確認", "未確認"],
    ["G10", "同一PROD_CDの複数行", "★高", "kankoku.txt / subkankoku.txt",
     "商品コード(No.3)", "1商品1行",
     "PKが棚位置のため同一PROD_CDが複数棚に存在し得る", "全行更新か代表1行かを確定", "未確認"],
    ["G11", "kankoku/subkankokuの最終値", "★最高", "kankoku.txt / subkankoku.txt",
     "複合Key全体", "同一店舗・JANで発注日／納品日が複数あり得る",
     "非日配のRCMD_ORDER_NUMは1値。日配はPnで複数納品日を保持可能",
     "ファイル処理順と後勝ち規則を確定", "未確認"],
    ["G12", "再送・冪等性", "★高", "kankoku.txt / subkankoku.txt",
     "納品日(No.4)", "再送でPnが残り得る",
     "日配スロットは列として残る", "非該当Pnをクリアするか差分更新かを確定", "未確認"],
]

GAPS_W = [
    ["G01", "日配／非日配判定元", "★最高", "ka.txt / subka.txt",
     "（ファイル外）", "sinopsにORDER_TYPE無し",
     "0非日配／1日配", "判定マスタを確定", "未確認"],
    ["G02", "倉庫コード4桁変換", "★最高", "ka.txt / subka.txt",
     "ファイル名の倉庫コード", "実態6桁",
     "EOBTempOrderData_XXXX（4桁）", "6桁→4桁変換を確認", "未確認"],
    ["G03", "棚割初期化と未存在JAN", "★高", "ka.txt / subka.txt",
     "（棚位置なし）", "sinopsに棚位置無し",
     "EOB行は棚割で初期化済み。勧告IFはINSERTしない",
     "PROD_CDでUPDATEは確定。未存在JANの扱いは未決", "一部確認済"],
    ["G04", "更新対象列", "—", "ka.txt / subka.txt",
     "バラ換算数量(No.11)／納品日(No.14)", "勧告ファイル",
     "非日配：RCMD_ORDER_NUMとORDER_NUMのみ。日配：加えてORDER_NUM_PnとDELIV_DAY_Pn",
     "SCAN_FLG条件は使わない。推奨数＝発注数＝No.11", "確認済"],
    ["G05", "USER_CD設定値", "★高", "ka.txt / subka.txt",
     "（対応なし）", "sinopsに無し",
     "USER_CD NOT NULL", "専用コードを確定", "未確認"],
    ["G06", "日配スロットPnの決め方", "★最高", "ka.txt / subka.txt",
     "発行日(No.1)／納品日(No.14)", "納品日は計算済yyyymmdd",
     "P0〜P6", "基準日と範囲外の扱いを確定", "未確認"],
    ["G07", "推奨発注数量", "—", "ka.txt / subka.txt",
     "バラ換算数量(No.11)", "No.11＝No.9×No.12",
     "RCMD_ORDER_NUM int", "No.11を直接設定。×1000しない", "確認済"],
    ["G08", "PROD_CD桁数", "★中", "ka.txt / subka.txt",
     "品番(No.7)", "13桁JAN",
     "varchar(16)", "文字列保持", "未確認"],
    ["G09", "倉庫系テーブルの有無", "★最高", "ka.txt / subka.txt",
     "ファイル名の倉庫コード", "倉庫系IF",
     "提示DDLは店舗0072の店別ハンディテーブル",
     "倉庫XXXXの同名テーブルが存在するか、倉庫系は対象外かを確認。対象外なら本資料は破棄", "未確認"],
    ["G10", "同一PROD_CDの複数行", "★高", "ka.txt / subka.txt",
     "品番(No.7)", "1商品1行",
     "複数棚に同一JANがあり得る", "全行更新か代表1行か", "未確認"],
    ["G11", "ka/subkaの最終値", "★最高", "ka.txt / subka.txt",
     "複合Key", "同一品番で複数納品日",
     "非日配は1値", "処理順を確定", "未確認"],
    ["G12", "再送・冪等性", "★高", "ka.txt / subka.txt",
     "納品日(No.14)", "再送でPnが残り得る",
     "日配スロットは列として残る", "非該当Pnのクリア要否", "未確認"],
]


TYPE_RULES_STORE = [
    ["R01", "kankoku.txt / subkankoku.txt", "店舗コード", "文字6桁",
     "EOBTempOrderData_XXXX", "テーブル名", "varchar 4桁",
     "XXXX = 店舗CDの4桁変換（規則未決）", '"000072" → 0072 → EOBTempOrderData_0072', "G02。切捨て禁止"],
    ["R02", "kankoku.txt / subkankoku.txt", "商品コード", "文字13桁",
     "EOBTempOrderData_XXXX", "PROD_CD", "varchar(16)",
     "文字列のまま設定。先頭ゼロ保持", '"4901234567890" → 4901234567890', "UPDATEキー。16桁超はエラー"],
    ["R03", "kankoku.txt / subkankoku.txt", "発注バラ数", "整数8桁",
     "EOBTempOrderData_XXXX", "RCMD_ORDER_NUM", "int",
     "RCMD_ORDER_NUM = ORDER_NUM = int(No.11)。×1000しない", "No.11=24 → 両方24",
     "検算：No.11＝No.12×No.15。非日配・日配とも必須"],
    ["R04", "kankoku.txt / subkankoku.txt", "発注バラ数", "整数8桁",
     "EOBTempOrderData_XXXX", "ORDER_NUM", "int",
     "ORDER_NUM = RCMD_ORDER_NUM。SCAN_FLG条件は使わない", "24 → ORDER_NUM=24", "確認済"],
    ["R05", "kankoku.txt / subkankoku.txt", "納品日", "yyyymmdd",
     "EOBTempOrderData_XXXX", "DELIV_DAY_Pn", "datetime",
     "日配時のみ。n算出後に datetime 変換", '"20260916" → 2026-09-16 00:00:00 を DELIV_DAY_P2 等へ', "非日配は非更新。G06"],
    ["R06", "kankoku.txt / subkankoku.txt", "発注バラ数", "整数8桁",
     "EOBTempOrderData_XXXX", "ORDER_NUM_Pn", "int",
     "日配時のみ。該当nへ No.11 を設定", "Leadtime=2 → ORDER_NUM_P2=24", "他スロット維持。G06"],
    ["R07", "kankoku.txt / subkankoku.txt", "（判定）", "—",
     "EOBTempOrderData_XXXX", "ORDER_TYPE", "tinyint",
     "日配=1／非日配=0", "日配商品 → 1", "判定元はG01"],
    ["R08", "kankoku.txt / subkankoku.txt", "大/中/小/細目/便/仕入先/単価/売価/単位数", "—",
     "—", "—", "—",
     "出力なし", "無視", "sinops余剰またはOrderSVに列なし"],
]

TYPE_RULES_W = [
    ["R01", "ka.txt / subka.txt", "ファイル名の倉庫コード", "実態6桁",
     "EOBTempOrderData_XXXX", "テーブル名", "varchar 4桁",
     "XXXX = 倉庫CD 4桁変換（規則未決）", "007452 → 7452 は未確定", "G02 G09"],
    ["R02", "ka.txt / subka.txt", "品番", "文字13桁",
     "EOBTempOrderData_XXXX", "PROD_CD", "varchar(16)",
     "文字列のまま設定", "JANを保持", "UPDATEキー"],
    ["R03", "ka.txt / subka.txt", "バラ換算数量", "整数8桁",
     "EOBTempOrderData_XXXX", "RCMD_ORDER_NUM", "int",
     "RCMD_ORDER_NUM = ORDER_NUM = int(No.11)。×1000しない", "No.11=6 → 両方6",
     "検算：No.11＝No.9×No.12。非日配・日配とも必須"],
    ["R04", "ka.txt / subka.txt", "バラ換算数量", "整数8桁",
     "EOBTempOrderData_XXXX", "ORDER_NUM", "int",
     "ORDER_NUM = RCMD_ORDER_NUM。SCAN_FLG条件は使わない", "6 → ORDER_NUM=6", "確認済"],
    ["R05", "ka.txt / subka.txt", "納品日", "yyyymmdd",
     "EOBTempOrderData_XXXX", "DELIV_DAY_Pn", "datetime",
     "日配時のみ datetime 変換", "該当Pnへ設定", "G06"],
    ["R06", "ka.txt / subka.txt", "バラ換算数量", "整数8桁",
     "EOBTempOrderData_XXXX", "ORDER_NUM_Pn", "int",
     "日配時のみ該当nへ No.11", "Leadtimeに応じたPn", "G06"],
    ["R07", "ka.txt / subka.txt", "（判定）", "—",
     "EOBTempOrderData_XXXX", "ORDER_TYPE", "tinyint",
     "日配=1／非日配=0", "—", "G01"],
    ["R08", "ka.txt / subka.txt", "注文№/デポ/分類/メーカー/品名/箱数/単価/ロット/特売/仕入先", "—",
     "—", "—", "—",
     "出力なし", "無視", "余剰または列なし"],
]

PN_RULES = [
    ["P00", "非日配", "ORDER_TYPE=0", "RCMD_ORDER_NUM と ORDER_NUM を更新",
     "ORDER_NUM_P0〜P6 / DELIV_DAY_P0〜P6 は更新しない", "確定"],
    ["P01", "日配", "ORDER_TYPE=1 かつ n=納品日−基準日 が 0〜6",
     "RCMD_ORDER_NUM と ORDER_NUM を更新し、加えて ORDER_NUM_Pn と DELIV_DAY_Pn を更新",
     "納品数＝推奨数。納品予定日＝sinops納品日。他スロットは維持（クリア要否はG12）", "G06"],
    ["P02", "日配範囲外", "n < 0 または n > 6",
     "更新しない／エラー／切り捨て は未決",
     "G06で確定するまで実装しない", "G06"],
    ["P03", "基準日", "既存ETLは GETDATE()（システム日付）",
     "発注日／発行日を使う案もある",
     "kankoku＝当日、subkankoku＝翌日以降との整合を確認", "G06"],
    ["P04", "複数納品日", "同一PROD_CDで複数行",
     "日配はPn列に同居可能",
     "非日配は1値のため後勝ち。処理順はG11", "G11"],
]

NULL_RULES = [
    ["N01", "TANA_NO / STEP_NO / ROW_NO", "棚／段／列 PK", "非更新", "棚割で初期化済み。勧告IFは触らない"],
    ["N02", "SALES_SUM", "売数合計", "非更新", "NULL上書きもしない"],
    ["N03", "SCAN_FLG / IMP_FLG / CONF_FLG", "制御FLG", "非更新", "勧告IFでは触らない"],
    ["N04", "SCAN_DATE", "スキャン日時", "非更新", "既存値維持"],
    ["N05", "USER_CD", "NOT NULL", "更新時に設定", "値はG05。未決のままNULLは不可"],
    ["N06", "未存在PROD_CD", "棚割に無いJAN", "スキップまたはエラー", "G03。新規棚行のINSERTはしない"],
]


def write_schema_sheet(wb):
    ws = wb.active
    ws.title = "OrderSV物理構造"
    add_intro(
        ws,
        "OrderSV 物理構造 — EOB.dbo.EOBTempOrderData_XXXX",
        "店別テーブル。例：EOB.dbo.EOBTempOrderData_0072",
        "出典：ユーザー提供DDL（2026-09-14）。行は棚割で初期化。勧告IFはPROD_CDでUPDATEする。",
        4,
    )
    ws.append(["列名", "型", "区分", "説明"])
    for row in SCHEMA:
        ws.append(row)
    style_header(ws, 4, [22, 32, 18, 72])
    for row_num in range(5, ws.max_row + 1):
        for cell in ws[row_num]:
            cell.fill = PatternFill("solid", fgColor=WHITE)


def write_map_sheet(wb, title, source, rows):
    ws = wb.create_sheet(title)
    headers = ["sinops / No.", "必須", "sinops 項目名", "sinops 型/桁", "FMT内容",
               "OrderSV 項目名", "OrderSV 型/桁", "判定", "変換ルール・留意事項"]
    add_intro(
        ws,
        f"項目マッピング表 — 発注勧告 × OrderSV（{title}）",
        f"対象：{source}  →  EOB.dbo.EOBTempOrderData_XXXX",
        LEGEND + "　※本資料は第三候補。Shinise／CoreSaver資料は変更しない。",
        len(headers),
    )
    ws.append(headers)
    for row in rows:
        if len(row) == 1:
            padded = [row[0]] + [""] * (len(headers) - 1)
            ws.append(padded)
        else:
            ws.append(row)
    style_header(ws, len(headers), [16, 12, 22, 20, 28, 32, 24, 8, 62])
    color_verdict_rows(ws, 8)


def write_gap_book(path, gaps, files_note):
    wb = Workbook()
    ws = wb.active
    ws.title = "GAP分析一覧"
    headers = ["No.", "GAPカテゴリ", "優先度", "影響ファイル", "対象sinops項目",
               "sinops側の状況", "OrderSV側の要件", "対応方針", "ステータス"]
    add_intro(
        ws,
        "GAP分析書 — 発注勧告IF（OrderSV EOBTempOrderData_XXXX）",
        files_note,
        "第三候補。行は棚割で初期化。非日配は推奨数・発注数のみ。日配は加えて納品数・納品予定日を更新。",
        len(headers),
    )
    ws.append(headers)
    for row in gaps:
        ws.append(row)
    style_header(ws, len(headers), [8, 26, 10, 28, 24, 40, 40, 40, 12])
    for row_num in range(5, ws.max_row + 1):
        priority = str(ws.cell(row_num, 3).value or "")
        status = str(ws.cell(row_num, 9).value or "")
        fill = LIGHT_GREEN if status in ("確認済", "一部確認済") else LIGHT_RED if priority == "★最高" else LIGHT_YELLOW if priority == "★高" else GRAY
        for cell in ws[row_num]:
            cell.fill = PatternFill("solid", fgColor=fill)
    wb.save(path)


def write_rule_book(path, type_rules, files_note):
    wb = Workbook()

    ws = wb.active
    ws.title = "型変換ルール"
    headers = ["No.", "sinops適用データ", "sinops適用項目", "sinops型/桁",
               "OrderSVデータ", "OrderSV項目", "OrderSV型", "変換ロジック", "具体例", "注意事項"]
    add_intro(ws, "変換ルール定義書 — 型変換ルール（OrderSV）", files_note,
              "棚割で初期化した既存行をUPDATE。非日配は推奨数・発注数。日配は加えて納品数・納品予定日。×1000しない。", len(headers))
    ws.append(headers)
    for row in type_rules:
        ws.append(row)
    style_header(ws, len(headers), [8, 26, 22, 16, 22, 22, 16, 40, 36, 28])
    for row_num in range(5, ws.max_row + 1):
        for cell in ws[row_num]:
            cell.fill = PatternFill("solid", fgColor=WHITE)

    ws = wb.create_sheet("日配Pn設定ルール")
    headers = ["No.", "区分", "条件", "設定内容", "備考", "状態"]
    add_intro(ws, "変換ルール定義書 — 日配Pn設定ルール", files_note,
              "P0=Today+0 … P6=Today+6。非日配はスロット非更新。", len(headers))
    ws.append(headers)
    for row in PN_RULES:
        ws.append(row)
    style_header(ws, len(headers), [8, 14, 42, 42, 48, 12])
    for row_num in range(5, ws.max_row + 1):
        status = str(ws.cell(row_num, 6).value or "")
        fill = LIGHT_GREEN if status.startswith("確定") else LIGHT_YELLOW
        for cell in ws[row_num]:
            cell.fill = PatternFill("solid", fgColor=fill)

    ws = wb.create_sheet("NULL・非更新ルール")
    headers = ["No.", "OrderSV項目", "意味", "設定", "留意事項"]
    add_intro(ws, "変換ルール定義書 — NULL・非更新ルール", files_note,
              "制御フラグと棚PKは触らない。", len(headers))
    ws.append(headers)
    for row in NULL_RULES:
        ws.append(row)
    style_header(ws, len(headers), [8, 36, 22, 22, 48])
    for row_num in range(5, ws.max_row + 1):
        for cell in ws[row_num]:
            cell.fill = PatternFill("solid", fgColor=GRAY)

    wb.save(path)


def write_memo(path, kind):
    if kind == "store":
        text = """# 発注勧告IF OrderSV版（店舗系）

## 位置づけ

第三候補。Shinise `auto_orders`、CoreSaver／`SIREJAN_RCMDORDER_LAST` とは別資料。

参照：`EOB.dbo.EOBTempOrderData_XXXX`（店別。例 0072）

## 成果物

- `発注勧告_①_項目マッピング表(kankoku.txt  subkankoku.txt).xlsx`
- `発注勧告_②_GAP分析書(kankoku.txt  subkankoku.txt).xlsx`
- `発注勧告_③_変換ルール定義書(kankoku.txt  subkankoku.txt).xlsx`

## 確定している変換

- EOB行は **棚割でデータ初期化**済み。勧告IFは INSERT せず、`PROD_CD` で UPDATE
- `RCMD_ORDER_NUM`（推奨数）と `ORDER_NUM`（発注数）は、非日配・日配とも No.11 発注バラ数で更新（×1000しない）
- **非日配**：上記2列のみ。`ORDER_NUM_P*` / `DELIV_DAY_*` は非更新
- **日配**：上記2列に加え、該当 `ORDER_NUM_Pn`（納品数）と `DELIV_DAY_Pn`（納品予定日）を更新
- 分類・便・仕入先・単価・売価は非出力

## 未決（GAP）

G01 日配判定、G02 6桁→4桁、G03 棚割に無いJAN、G05 USER_CD、
G06 Pn基準日、G10 複数棚、G11 最終値、G12 再送。
"""
    else:
        text = """# 発注勧告IF OrderSV版（倉庫系）

## 位置づけ

第三候補。提示DDLは店舗0072。倉庫XXXXの同名テーブル有無は G09。

参照（候補）：`EOB.dbo.EOBTempOrderData_XXXX`

## 成果物

- `発注勧告_①_項目マッピング表(【倉庫ｺｰﾄﾞ】ka.txt 【倉庫ｺｰﾄﾞ】subka.txt).xlsx`
- `発注勧告_②_GAP分析書(【倉庫ｺｰﾄﾞ】ka.txt 【倉庫ｺｰﾄﾞ】subka.txt).xlsx`
- `発注勧告_③_変換ルール定義書(【倉庫ｺｰﾄﾞ】ka.txt 【倉庫ｺｰﾄﾞ】subka.txt).xlsx`

## 確定している変換（倉庫テーブルが存在する場合）

- 行は棚割で初期化。INSERTせず `PROD_CD` で UPDATE
- `PROD_CD` ← No.7 品番
- 推奨数・発注数 ← No.11 バラ換算数量（×1000しない）
- 非日配：推奨数・発注数のみ
- 日配：加えて納品数 `ORDER_NUM_Pn` と納品予定日 `DELIV_DAY_Pn`
- 箱数（No.9）は直接使わない
"""
    path.write_text(text, encoding="utf-8")


def build_store():
    wb = Workbook()
    write_schema_sheet(wb)
    write_map_sheet(wb, "kankoku.txt (当日分)", "kankoku.txt", STORE_MAP_ROWS)
    write_map_sheet(wb, "subkankoku.txt (翌日以降分)", "subkankoku.txt", STORE_MAP_ROWS)
    wb.save(OUT_R6 / "発注勧告_①_項目マッピング表(kankoku.txt  subkankoku.txt).xlsx")
    write_gap_book(
        OUT_R6 / "発注勧告_②_GAP分析書(kankoku.txt  subkankoku.txt).xlsx",
        GAPS_STORE,
        "対象：kankoku.txt / subkankoku.txt  →  EOB.dbo.EOBTempOrderData_XXXX",
    )
    write_rule_book(
        OUT_R6 / "発注勧告_③_変換ルール定義書(kankoku.txt  subkankoku.txt).xlsx",
        TYPE_RULES_STORE,
        "対象：kankoku.txt / subkankoku.txt",
    )
    write_memo(OUT_R6 / "発注勧告_OrderSV_整理メモ.md", "store")


def build_warehouse():
    wb = Workbook()
    write_schema_sheet(wb)
    write_map_sheet(wb, "【倉庫】ka.txt（当日分）", "【倉庫CD】ka.txt", WAREHOUSE_MAP_ROWS)
    write_map_sheet(wb, "【倉庫】subka.txt（翌日以降分）", "【倉庫CD】subka.txt", WAREHOUSE_MAP_ROWS)
    wb.save(OUT_W / "発注勧告_①_項目マッピング表(【倉庫ｺｰﾄﾞ】ka.txt 【倉庫ｺｰﾄﾞ】subka.txt).xlsx")
    write_gap_book(
        OUT_W / "発注勧告_②_GAP分析書(【倉庫ｺｰﾄﾞ】ka.txt 【倉庫ｺｰﾄﾞ】subka.txt).xlsx",
        GAPS_W,
        "対象：【倉庫CD】ka.txt / subka.txt  →  EOB.dbo.EOBTempOrderData_XXXX（存在はG09）",
    )
    write_rule_book(
        OUT_W / "発注勧告_③_変換ルール定義書(【倉庫ｺｰﾄﾞ】ka.txt 【倉庫ｺｰﾄﾞ】subka.txt).xlsx",
        TYPE_RULES_W,
        "対象：【倉庫CD】ka.txt / subka.txt",
    )
    write_memo(OUT_W / "発注勧告_OrderSV_整理メモ.md", "warehouse")


def cleanup_old():
    for folder in (OUT_R6, OUT_W):
        for name in [
            "発注勧告_①_項目マッピング表.xlsx",
            "発注勧告_②_GAP分析書.xlsx",
            "発注勧告_③_変更ルール定義書.xlsx",
        ]:
            path = folder / name
            if path.exists():
                path.unlink()


def verify():
    store = load_workbook(
        OUT_R6 / "発注勧告_①_項目マッピング表(kankoku.txt  subkankoku.txt).xlsx",
        data_only=True, read_only=True,
    )
    assert "kankoku.txt (当日分)" in store.sheetnames
    rows = list(store["kankoku.txt (当日分)"].iter_rows(values_only=True))
    qty = next(r for r in rows if r[0] == "11")
    assert qty[2] == "発注バラ数" and "ORDER_NUM" in qty[5] and qty[7] == "○"
    order_num = next(r for r in rows if r[2] == "ORDER_NUM")
    assert order_num[7] == "○"
    wh = load_workbook(
        OUT_W / "発注勧告_①_項目マッピング表(【倉庫ｺｰﾄﾞ】ka.txt 【倉庫ｺｰﾄﾞ】subka.txt).xlsx",
        data_only=True, read_only=True,
    )
    wrows = list(wh["【倉庫】ka.txt（当日分）"].iter_rows(values_only=True))
    wqty = next(r for r in wrows if r[0] == "11")
    assert wqty[2] == "バラ換算数量" and "ORDER_NUM" in wqty[5]


if __name__ == "__main__":
    build_store()
    build_warehouse()
    cleanup_old()
    verify()
    print(f"created: {OUT_R6}")
    print(f"created: {OUT_W}")
