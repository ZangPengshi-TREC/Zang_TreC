# -*- coding: utf-8 -*-
"""TBL(FROM)/TBL(TO)/TBL(DBGET) 3ページを統合し、データ準備確認LISTを生成する。
原本（開発整理Layer①.xlsx）は変更しない。
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SRC = "/Users/treqd/Downloads/開発整理Layer①.xlsx"
OUT = "/Users/treqd/Desktop/Cursor/西友PMI/PMI/Sinops/phase2-detail-design/sources/20261208-Layer①データ準備確認/データ準備確認LIST_Layer①_20261208.xlsx"

wb_src = openpyxl.load_workbook(SRC, data_only=True)

def v(ws, r, c):
    x = ws.cell(row=r, column=c).value
    return "" if x is None else str(x).strip()

# ---- 12/08 取得NG（9件）＝第1回準備・データ作成（WBS 2.3.x）の対象データ ----
# 12/08時点は作成窓（12/08〜12/11）初日。未配置は日程どおり。納品12/11・受入12/18（WBS 2.2/2.6）。
# src_row: TBL(FROM) 行 / kind: 画面表示 / group: 系統 / cause:  follow内容 / owner: WBS作成担当
# gen: 生成側（仕組み） / wbs_c: 作成WBS / wbs_k: 確認WBS / ev: 根拠
PROD_FAILS = {
    14: ("gs://snd-trc-dwh-prd/SDHSUMSMT_COMMON/HAIKI/TANPIN_HAIKI/*.gz", "DOWNLOAD失敗", "集計SV5",
         "WBS 2.3.4 でテストデータ作成（12/08〜12/11）。12/08未配置は日程どおり。納品12/11・受入12/18をフォロー", "馬",
         "集計SV5（Layer0既存の仕組み）", "2.3.4 馬 12/08-12/11 未着手", "2.4.4 張・呂 12/14-12/15",
         "TC-019（Layer0 TRIAL既存）／WBS 2.3.4"),
    20: ("gs://snd-trc-dwh-prd/SDHSUMSMT_COMMON/URE/DAILY_DAY_CM/DAILY_DAY_CM.*.tgz", "DOWNLOAD失敗", "集計SV3",
         "WBS 2.3.2 でテストデータ作成（12/08〜12/11）。12/08未配置は日程どおり。IF仕様パスにYYYYMMDDサブディレクトリ有り（TC-051）＝作成時の配置パスを確認", "馬",
         "集計SV3（Layer0既存の仕組み）", "2.3.2 馬 12/08-12/11 未着手", "2.4.2 張・呂 12/14-12/15",
         "TC-051/052（DAILY_DAY_CM）／WBS 2.3.2"),
    21: ("gs://snd-trc-dwh-prd/SDHSUMSMT_COMMON/URE/DAILY_DAY_D/DAILY_DAY_D.*.tgz", "DOWNLOAD失敗", "集計SV3",
         "WBS 2.3.2 でテストデータ作成（12/08〜12/11）。12/08未配置は日程どおり。納品12/11・受入12/18をフォロー", "馬",
         "集計SV3（Layer0既存の仕組み）", "2.3.2 馬 12/08-12/11 未着手", "2.4.2 張・呂 12/14-12/15",
         "TC-016／WBS 2.3.2"),
    22: ("gs://snd-trc-dwh-prd/SDHSUMSMT_COMMON/URE/DAILY_TM_PT/DAILY_TM_PT.*.tgz", "DOWNLOAD失敗", "集計SV3",
         "WBS 2.3.2 でテストデータ作成（12/08〜12/11）。12/08未配置は日程どおり。納品12/11・受入12/18をフォロー", "馬",
         "集計SV3（Layer0既存の仕組み）", "2.3.2 馬 12/08-12/11 未着手", "2.4.2 張・呂 12/14-12/15",
         "TC-016と同じUREグループ／WBS 2.3.2"),
    37: ("gs://lv3-trc-jiha-stg/JIHAXM/LV3/SETMASTER/STD_VENDORRESTSET/*.gz", "DOWNLOAD失敗", "自動発注",
         "WBS 2.3.x に明示行なし（2.3.6 の対象はTC-003/005商品マスタ）。行追加か第2回（4.1.7）扱いを李青廷・張艶と確認（Q14）。自動発注グループ担当は2.3.6準拠＝臧。END未定（Q3）", "臧",
         "自動発注SV", "2.3.6 臧 12/08-12/11 進行中90%（対応要確認）", "2.4.6 王・呂 12/14-12/15",
         "TC-023 パス記載／WBS 2.3.6"),
    38: ("gs://ods-seiyu-dev/MS0005_IF0079_009/*/mod_loc_item.zip", "未找到", "Store Manager",
         "WBS 2.3.x に明示行なし（2.3.10 は棚割逆連携TC-057〜068）。SMグループ担当は2.3.10準拠＝岩瀬・田村（12/21〜12/25）。対応行を確認（Q14）", "岩瀬・田村",
         "西友側DSS(L③)・IF0079系列（推定）", "2.3.10 岩瀬・田村 12/21-12/25 未着手（対応要確認）", "2.4.10 張・呂 12/14-12/15",
         "IF0079命名系列／WBS 2.3.10"),
    39: ("gs://lv3-trc-jiha-stg/JIHAXM/LV3/CAOMASTER/CAOCONFIG/*", "DOWNLOAD失敗", "自動発注",
         "WBS 2.3.x に明示行なし（2.3.6 の対象はTC-003/005商品マスタ）。行追加か第2回（4.1.7）扱いを李青廷・張艶と確認（Q14）。自動発注グループ担当は2.3.6準拠＝臧。END未定（Q3）", "臧",
         "自動発注SV", "2.3.6 臧 12/08-12/11 進行中90%（対応要確認）", "2.4.6 王・呂 12/14-12/15",
         "WBS 2.3.6"),
    41: ("gs://ods-seiyu-dev/LM0026_IF0079_001/*/KANKOKU_*.zip", "未找到", "Sinops",
         "WBS 2.3.7 でテストデータ作成（12/08〜12/11）後、DSS(L③)が配置。12/08未配置は日程どおり。納品12/11・受入12/18をフォロー", "波多野・鳥越",
         "西友側DSS(L③)", "2.3.7 波多野・鳥越 12/08-12/11 未着手", "2.4.7 張・呂 12/14-12/15",
         "TC-032/038 区間2.0／WBS 2.3.7"),
    42: ("gs://ods-seiyu-dev/LM0026_IF0079_002/*/SUBKANKOKU_*.zip", "未找到", "Sinops",
         "WBS 2.3.7 でテストデータ作成（12/08〜12/11）後、DSS(L③)が配置。12/08未配置は日程どおり。納品12/11・受入12/18をフォロー", "波多野・鳥越",
         "西友側DSS(L③)", "2.3.7 波多野・鳥越 12/08-12/11 未着手", "2.4.7 張・呂 12/14-12/15",
         "TC-033 区間2.0／WBS 2.3.7"),
}

rows = []  # [方向, キー, 区分/順, データ, 元, 先, END, 元状態, 判定, 備考, 出典, データ名称]

# ---- データ名称（1to1テスト一覧のIF名称・SM/BO番号対応に基づく） ----
NAMES = {
    ("FROM", 3): "仕入先マスタ（全量）", ("FROM", 4): "仕入先マスタ（差分）",
    ("FROM", 5): "カテゴリマスタ（DIVISIONS階層）", ("FROM", 6): "カテゴリマスタ（ORGANIZATIONS階層）",
    ("FROM", 7): "カテゴリマスタ（LINES階層）", ("FROM", 8): "カテゴリマスタ（DEPARTMENTS階層）",
    ("FROM", 9): "カテゴリマスタ（SUBDEPARTMENTS階層）", ("FROM", 10): "カテゴリマスタ（VARIETIES階層）",
    ("FROM", 11): "カテゴリマスタ（ITEMS階層）", ("FROM", 12): "カテゴリマスタ（SUBSEGMENTS階層）",
    ("FROM", 13): "廃棄情報（日別リスト/DAYLIST）", ("FROM", 14): "廃棄情報（単品廃棄本体/LIST）",
    ("FROM", 15): "店舗商品マスタ（仕入情報差分）", ("FROM", 16): "店舗商品マスタ（販売情報差分）",
    ("FROM", 17): "商品マスタ（全量）", ("FROM", 18): "商品マスタ（差分）", ("FROM", 19): "商品マスタ（税タイプ）",
    ("FROM", 20): "来客数実績（日次）", ("FROM", 21): "販売実績（日次）", ("FROM", 22): "時間帯別販売数量（日次）",
    ("FROM", 23): "西友対象店舗マスタ（BRANCHES店舗）", ("FROM", 24): "西友対象店舗マスタ（FOOTHOLDS階層）",
    ("FROM", 25): "西友対象店舗マスタ（BLOCKS階層）", ("FROM", 26): "西友対象店舗マスタ（AREAS階層）",
    ("FROM", 27): "西友対象店舗マスタ（購買グループ店舗）", ("FROM", 28): "西友対象店舗マスタ（購買グループ）",
    ("FROM", 29): "西友対象店舗マスタ（販売グループ店舗）", ("FROM", 30): "西友対象店舗マスタ（販売グループ）",
    ("FROM", 31): "ケースバラ変換マスタ（BUNDLES）", ("FROM", 32): "発注停止フラグ（JAN×店舗）",
    ("FROM", 33): "入荷予定（日別リスト/DAYLIST）", ("FROM", 34): "入荷予定（発注伝票明細本体/LIST）",
    ("FROM", 35): "入荷実績（日別リスト/DAYLIST）", ("FROM", 36): "入荷実績（ALLSIRE明細本体/LIST）",
    ("FROM", 37): "発注スケジュール（仕入先納入休止セット）",
    ("FROM", 38): "在庫修正（棚割修正アイテム/mod_loc_item）", ("FROM", 39): "在庫修正（CAOコンフィグ）",
    ("FROM", 40): "在庫修正（日別単品明細在庫）",
    ("FROM", 41): "発注勧告（当日分）入力", ("FROM", 42): "発注勧告（翌日以降分）入力",
    ("FROM", 44): "西友対象店舗マスタ（発注グループ店舗）", ("FROM", 45): "西友対象店舗マスタ（発注グループ）",
    ("FROM", 46): "ケースバラ変換マスタ（新旧JANマッピング）", ("FROM", 47): "発注スケジュール（ORDER_SCHEDULE）",
    ("FROM", 48): "発注グループ店舗（キー疑義・Q5）", ("FROM", 49): "発注停止フラグ（JAN×店舗）",
    ("TO", 3): "仕入先マスタ（Sinops-04）", ("TO", 4): "仕入先マスタ（Sinops-04/zip）",
    ("TO", 5): "商品属性情報（SM-07）",
    ("TO", 6): "カテゴリマスタ（Sinops-03）", ("TO", 7): "カテゴリマスタ（Sinops-03/zip）",
    ("TO", 8): "標準商品分類情報（SM-06）",
    ("TO", 9): "商品マスタ（Sinops-01）", ("TO", 10): "商品マスタ（基本）（BO-33）",
    ("TO", 11): "商品マスタ（Sinops-01/zip）", ("TO", 12): "標準商品情報（SM-04）",
    ("TO", 13): "チェーン商品情報（SM-05）", ("TO", 14): "商品属性対応情報（SM-08）",
    ("TO", 15): "店舗商品マスタ（Sinops-02）", ("TO", 16): "商品マスタ（店別）（BO-34）",
    ("TO", 17): "店舗商品マスタ（Sinops-02/zip）",
    ("TO", 18): "来客数実績（Sinops-08）", ("TO", 19): "来客数実績（日次/西友連携）",
    ("TO", 20): "販売実績（Sinops-06）", ("TO", 21): "販売実績（日次/西友連携）",
    ("TO", 22): "チェーン月次POS管理情報（ヘッダ）（SM-09）", ("TO", 23): "チェーン月次来店客数情報（SM-10）",
    ("TO", 24): "チェーン週次POS管理情報（ヘッダ）（SM-12）", ("TO", 25): "チェーン週次来店客数情報（SM-13）",
    ("TO", 26): "チェーン月次売上情報（SM-11）", ("TO", 27): "チェーン週次売上情報（SM-14）",
    ("TO", 28): "時間帯別販売数量（Sinops-07）", ("TO", 29): "廃棄情報（Sinops-09）",
    ("TO", 30): "発注スケジュール（Sinops-13）", ("TO", 31): "入荷予定（Sinops-12）",
    ("TO", 32): "入荷実績（Sinops-11）", ("TO", 33): "在庫修正（Sinops-10）",
    ("TO", 34): "発注勧告（当日分）出力（Sinops-24/24S）", ("TO", 35): "発注勧告（翌日以降分）出力（Sinops-25/25S）",
    ("TO", 36): "ケースバラ変換マスタ（Sinops-05/zip）", ("TO", 37): "ケースバラ変換マスタ（Sinops-05/gz）",
    ("TO", 38): "西友対象店舗（倉庫）マスタ（Sinops-26）",
    ("TO", 39): "チェーン情報（SM-01）", ("TO", 40): "チェーン店舗属性（SM-02）",
    ("TO", 41): "チェーン店舗属性対応情報（SM-03）",
    ("DBGET", 3): "テストデータ（MS接続テスト）", ("DBGET", 4): "テストデータ（PG接続テスト）",
    ("DBGET", 5): "入荷予定（生鮮/CK生産計画）", ("DBGET", 6): "新旧JANマッピング（変更→不要）",
    ("DBGET", 7): "発注スケジュール（PC/CK分）", ("DBGET", 8): "発注スケジュール（非PC/CK分）",
    ("DBGET", 9): "西友対象店舗マスタ（発注グループ店舗）", ("DBGET", 10): "西友対象店舗マスタ（発注グループ）",
}

# ---- FROM (rows 3..49) ----
def jp(dir_, fname):
    if not fname or not dir_ or dir_ == "未定" or "DBGET" in dir_ or "変更" in dir_:
        return dir_
    return f"{dir_}/{fname}"

ws = wb_src["TBL(FROM)"]
for r in range(3, 50):
    key = v(ws, r, 2)
    if not key:
        continue
    kubun, src_, file_, end_, dst_, listref = (v(ws, r, c) for c in (3, 4, 5, 6, 7, 8))
    status, note = v(ws, r, 11), v(ws, r, 12)
    remarks = []
    if note:
        remarks.append(note)
    if listref and listref != "_":
        remarks.append("LIST参照:" + listref)
    if "DBGETへ変更" in src_:
        judge = "DBGETへ移管"
        remarks.append("FROM側は削除候補（DBGET側で管理）")
    elif src_ == "未定":
        judge = "要確認"
        remarks.append("キー/元場所が疑義（ORDERGROUPBRANCHESはMST_SEIYUBRANCHESでは？）")
    elif status == "〇":
        judge = "準備OK"
    elif end_ == "未定":
        judge = "設定未定"
        remarks.append("ENDファイル未定")
    else:
        judge = "未検証"
    if key == "ZAIKO_SHUSEI" and file_ == "JAN_TEN_ISSTOPORDER.mat":
        remarks.append("M_CASE_BARAにも同一ファイルあり（両ジョブ必要か要確認）")
    if r in PROD_FAILS:
        gs, kind, group, cause, owner, gen, wbs_c, wbs_k, ev = PROD_FAILS[r]
        judge = "取得NG"
        remarks.insert(0, f"12/08取得NG（{kind}・{group}）: {gs}")
        remarks.append(f"生成側:{gen}／WBS作成:{wbs_c}")
        remarks.append(cause)
    rows.append(["FROM", key, kubun, file_, jp(src_, file_), jp(dst_, file_), end_, status or "（空欄）", judge,
                 " / ".join(remarks), f"TBL(FROM)!{r}", NAMES.get(("FROM", r), ""), ""])

# ---- TO (rows 3..41) ----
ws = wb_src["TBL(TO)"]
for r in range(3, 42):
    key = v(ws, r, 2)
    if not key:
        continue
    order, src_, file_, end_, dst_ = (v(ws, r, c) for c in (3, 4, 5, 6, 7))
    stock = v(ws, r, 10)
    status, checker, note = v(ws, r, 11), v(ws, r, 12), v(ws, r, 13)
    remarks = []
    if note and note != "ー":
        remarks.append(note)
    if checker:
        remarks.append("確認者:" + checker)
    judge = "準備OK" if status == "〇" else ("未検証" if status in ("ー", "") else "疎通NG")
    rows.append(["TO", key, order, file_, jp(src_, file_), jp(dst_, file_), end_, status or "（空欄）", judge,
                 " / ".join(remarks), f"TBL(TO)!{r}", NAMES.get(("TO", r), ""), stock or ""])

# ---- DBGET (rows 3..10) ----
ws = wb_src["TBL(DBGET)"]
for r in range(3, 11):
    key = v(ws, r, 2)
    if not key:
        continue
    sql, dbk, svkey, dbname, port = (v(ws, r, c) for c in (3, 4, 5, 6, 7))
    save, result, endloc, endname = (v(ws, r, c) for c in (10, 11, 12, 13))
    status, ip, dbtype = v(ws, r, 14), v(ws, r, 15), v(ws, r, 16)
    src_ = f"{dbk} {svkey or '（空欄）'} {dbname or '（DB名空欄）'}:{port}"
    remarks = []
    if ip:
        remarks.append(f"{ip} {dbtype}".strip())
    if "不要" in status:
        judge = "対象外"
        remarks.append("変更→不要（FROM側の該当行も削除すること）")
    elif status == "〇":
        judge = "準備OK"
    elif svkey in ("", "？？？"):
        judge = "設定未定"
        remarks.append("SV接続キー未定（STG接続先の確定が必要）")
    else:
        judge = "未検証"
    if key == "TEST_PG":
        remarks.append("DB区分=MSだがポート5432（PG系）。テスト行の要修正/削除")
    rows.append(["DBGET", key, dbk, f"{sql} → {result}", src_, jp(save, result), f"{endloc}/{endname}",
                 status or "（空欄）", judge, " / ".join(remarks), f"TBL(DBGET)!{r}", NAMES.get(("DBGET", r), ""), ""])

# ---- 要確認事項 ----
issues = [
    ["Q1", "DBGET", "SV接続キーが6件とも「？？？」または空欄。STGの接続設定を確定しないと検証開始できない", "開発（接続設定）", "高"],
    ["Q2", "DBGET", "備考の接続先IPが全て「(本番)」。STGで使う接続先（IP/ポート/DB名）の提示が必要", "インフラ/各システム担当", "高"],
    ["Q3", "FROM", "STD_VENDORRESTSET（lv3-trc-jiha-stg）とCAOCONFIGのENDファイルが「未定」。自動発注側のEND生成有無・名称の確定が必要", "自動発注担当", "高"],
    ["Q4", "FROM", "44〜47行目は「未定→DBGETへ変更する」。DBGET側に移行済みのためFROM側の行は削除して二重設定を防止", "開発", "中"],
    ["Q5", "FROM", "48行目 SCHEDULE×ORDERGROUPBRANCHES：キーが疑義（MST_SEIYUBRANCHESでは？）。44行目と重複の可能性", "開発", "中"],
    ["Q6", "FROM", "JAN_TEN_ISSTOPORDER.mat が M_CASE_BARA と ZAIKO_SHUSEI の両キーに存在。両ジョブで必要か、片方に寄せるか確認", "設計/開発", "中"],
    ["Q7", "FROM", "12/08修正（設置ミス）の6行（HAIKI×2/NYUKA_YOTEI×2/NYUKA×2）は修正後の再疎通が未実施", "開発", "高"],
    ["Q8", "TO", "MST_SEIYUBRANCHES の データ順番=1 が2件（MST_SEIYUBRANCHES.gz と 402_CHAINSTORE）。順番の振り直しが必要", "開発", "中"],
    ["Q9", "TO", "101_STDPRODUCT と 405_CHAINPRODUCT が同一GCS先（IF0079_CM0004_005）。意図的か確認", "設計/開発", "低"],
    ["Q10", "DBGET", "TEST_PG行：DB区分=MSなのにポート5432、SV接続キー空欄。テスト行として修正または削除", "開発", "低"],
    ["Q11", "DBGET", "M_CASE_BARA（OLD_NEW_JAN_MAPPING）は「変更→不要」。FROM側46行目と合わせて削除を徹底", "開発", "中"],
    ["Q12", "FROM", "TBLの集計バケットは snd-trc-dwh-dev だが、12/08取得チェックは snd-trc-dwh-prd に対して実施。STG/dev側の配置有無は別途確認が必要（本番NG＝devもNGとは限らない）", "開発/インフラ", "高"],
    ["Q13", "FROM", "12/08取得NG 9件＝第1回テストデータ未作成/未配置（WBS 2.3.x・作成12/08〜12/11・納品12/11・受入12/18）。担当別に日次フォロー（WBS 6.3）", "馬／波多野・鳥越／臧／岩瀬・田村（WBS準拠）", "高"],
    ["Q14", "WBS", "STD_VENDORRESTSET・CAOCONFIG・mod_loc_item は2.3.xに明示作成行なし（2.3.6対象＝TC-003/005、2.3.10対象＝棚割逆連携）。行追加か第2回（4.1.7）扱いを李青廷・張艶と確認。併せて2.4.10確認日程12/14-15が2.3.10作成12/21-25より先行する日程整合も確認", "李青廷・張艶", "高"],
]

# ---- 出力 ----
wb = openpyxl.Workbook()
HDR_FILL = PatternFill("solid", fgColor="1F4E79")
HDR_FONT = Font(name="Yu Gothic", bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name="Yu Gothic", size=10)
THIN = Border(*[Side(style="thin", color="BFBFBF")] * 4)
JUDGE_FILL = {
    "準備OK": "C6EFCE", "未検証": "FFEB9C", "設定未定": "FCE4D6",
    "対象外": "D9D9D9", "DBGETへ移管": "DDEBF7", "要確認": "FFC7CE", "疎通NG": "FFC7CE",
    "取得NG": "FFC7CE",
}
JUDGE_ORDER = ("準備OK", "未検証", "設定未定", "取得NG", "DBGETへ移管", "要確認", "対象外")

def style_header(ws_, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws_.cell(row=row, column=c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.border = THIN

# 01_LIST
ws1 = wb.active
ws1.title = "01_準備確認LIST"
headers = ["No", "方向", "キー", "データ名称", "区分/順", "データ（ファイル/SQL）",
           "元パス（GCS/ローカル/DB）", "先パス（LV3同期/GCS/保存）", "STOCK場所（TO転送後退避）",
           "END", "元状態", "準備判定", "備考・要確認", "出典"]
ws1.append(headers)
style_header(ws1, 1, len(headers))
for i, row in enumerate(rows, 1):
    ws1.append([i, row[0], row[1], row[11], row[2], row[3], row[4], row[5], row[12], row[6], row[7], row[8], row[9], row[10]])
    r = i + 1
    for c in range(1, len(headers) + 1):
        cell = ws1.cell(row=r, column=c)
        cell.font = BODY_FONT
        cell.border = THIN
        cell.alignment = Alignment(vertical="top", wrap_text=(c in (4, 6, 7, 8, 9, 10, 13)))
    j = ws1.cell(row=r, column=12)
    if j.value in JUDGE_FILL:
        j.fill = PatternFill("solid", fgColor=JUDGE_FILL[j.value])
        j.font = Font(name="Yu Gothic", size=10, bold=True)
widths = [5, 8, 22, 34, 8, 40, 56, 56, 40, 46, 10, 12, 50, 16]
for c, w in enumerate(widths, 1):
    ws1.column_dimensions[get_column_letter(c)].width = w
ws1.freeze_panes = "E2"
ws1.auto_filter.ref = f"A1:N{len(rows) + 1}"

# 00_サマリ
ws0 = wb.create_sheet("00_サマリ", 0)
ws0.append(["Layer① データ準備確認LIST（TBL FROM/TO/DBGET 統合）"])
ws0["A1"].font = Font(name="Yu Gothic", bold=True, size=14, color="1F4E79")
ws0.append([f"作成日: 2026-12-08 / 原本: 開発整理Layer①.xlsx（TBL(FROM)・TBL(TO)・TBL(DBGET)）"])
ws0.append([])
ws0.append(["方向", "件数"] + list(JUDGE_ORDER))
style_header(ws0, 4, 2 + len(JUDGE_ORDER))
from collections import Counter
for d in ("FROM", "TO", "DBGET"):
    cnt = Counter(r[8] for r in rows if r[0] == d)
    total = sum(cnt.values())
    ws0.append([d, total] + [cnt.get(k, 0) for k in JUDGE_ORDER])
cnt = Counter(r[8] for r in rows)
ws0.append(["合計", len(rows)] + [cnt.get(k, 0) for k in JUDGE_ORDER])
for r in range(5, 9):
    for c in range(1, 3 + len(JUDGE_ORDER)):
        cell = ws0.cell(row=r, column=c)
        cell.font = BODY_FONT
        cell.border = THIN
ws0.cell(row=8, column=1).font = Font(name="Yu Gothic", bold=True, size=10)
ws0.append([])
notes = [
    "■ 判定の意味",
    "　準備OK＝原本の疎通/検証が〇。未検証＝ーまたは空欄。設定未定＝END未定・SV接続キー未定など設定が埋まっていない。",
    "　取得NG＝12/08取得チェックで未配置（第1回テストデータ未作成/未配置。WBS 2.3.x・03シート参照）。",
    "　DBGETへ移管＝FROM側に残っているがDBGET側で管理する行（FROM側は削除候補）。要確認＝キーや重複に疑義。対象外＝不要と判明。",
    "　※疎通OKは経路確認であり、業務データの内容一致（件数・値）は1→1経路テストで別途確認する。",
    "",
    "■ パスの読み方（ディレクトリ＋ファイル名の完全パス）",
    "　元パス＝FROM:集計GCS等のバケット/ディレクトリ/ファイル名。TO:IFサーバーローカル(/SND/DATA/SEIYU/…)。DBGET:DB接続先。",
    "　先パス＝FROM:IFサーバー置き場LV3同期用(/DEX/LV3/…/${sday}/ファイル名)。TO:西友連携GCS(ods-seiyu-…/IF0079_…/${sday}/ファイル名)。DBGET:ローカル保存先。",
    "　STOCK場所＝TO転送後の退避ディレクトリ(/SND/STOCK/SEIYU/…/${sday})。FROM/DBGETは空欄。",
    "　プレースホルダ: ${sday}=YYYYMMDD／${yday}=前日YYYYMMDD／${smin}=YYYYMMDDhhmmss。",
    "",
    "■ 現状の要点",
    "　・TO（GCSへの転送）39件は全て疎通OK。",
    "　・FROM（GCSからの取得）は46件中10件のみ疎通OK。12/08取得チェックで9件が取得NG。",
    "　・取得NG9件＝第1回準備・データ作成（WBS 2.3.x）の対象テストデータ。作成窓12/08〜12/11・納品12/11・受入12/18。12/08時点の未配置は日程どおり。",
    "　・担当はWBS準拠：集計SV3＝馬（2.3.2）／集計SV5＝馬（2.3.4）／Sinops勧告＝波多野・鳥越（2.3.7）。STD_VENDORRESTSET・CAOCONFIG・mod_loc_item の3件はWBS明示行なし（Q14）。",
    "　・DBGETはテスト1件を除き全件がSV接続キー未定で、検証に着手できない状態。STG接続先の確定が最優先。",
    "　・取得チェックは本番(prd)対象。TBL設定のdev/stg側の配置有無は別途確認（Q12）。",
    "　・詳細な疑義は「02_要確認事項」、取得NGとWBS担当・日程の対応は「03_取得NG_WBS対応_1208」を参照。WBS全行は原本（外部連携テスト_WBS日別計画.xlsx）を参照。",
]
for n in notes:
    ws0.append([n])
    ws0.cell(row=ws0.max_row, column=1).font = BODY_FONT
for c, w in enumerate([16, 8, 9, 9, 9, 9, 13, 9, 9], 1):
    ws0.column_dimensions[get_column_letter(c)].width = w

# 02_要確認事項
ws2 = wb.create_sheet("02_要確認事項")
h2 = ["No", "対象", "内容", "担当（案）", "優先度"]
ws2.append(h2)
style_header(ws2, 1, len(h2))
for row in issues:
    ws2.append(row)
    r = ws2.max_row
    for c in range(1, 6):
        cell = ws2.cell(row=r, column=c)
        cell.font = BODY_FONT
        cell.border = THIN
        cell.alignment = Alignment(vertical="top", wrap_text=(c == 3))
    p = ws2.cell(row=r, column=5)
    p.fill = PatternFill("solid", fgColor={"高": "FFC7CE", "中": "FFEB9C", "低": "D9D9D9"}[p.value])
for c, w in enumerate([6, 10, 90, 24, 8], 1):
    ws2.column_dimensions[get_column_letter(c)].width = w
ws2.freeze_panes = "A2"

# 03_本番取得NG
ws3 = wb.create_sheet("03_取得NG_WBS対応_1208")
h3 = ["No", "gsパス", "失敗表示", "系統グループ", "生成側（仕組み）", "該当キー", "データ名称", "データ（ファイル）", "出典",
      "WBS作成（No/担当/日程/状態）", "WBS確認（No/担当/日程）", "原因・フォロー内容", "根拠"]
ws3.append(h3)
style_header(ws3, 1, len(h3))
for i, (srow, (gs, kind, group, cause, owner, gen, wbs_c, wbs_k, ev)) in enumerate(sorted(PROD_FAILS.items()), 1):
    match = next(r for r in rows if r[10] == f"TBL(FROM)!{srow}")
    ws3.append([i, gs, kind, group, gen, match[1], match[11], match[3], f"TBL(FROM)!{srow}", wbs_c, wbs_k, cause, ev])
    r = ws3.max_row
    for c in range(1, len(h3) + 1):
        cell = ws3.cell(row=r, column=c)
        cell.font = BODY_FONT
        cell.border = THIN
        cell.alignment = Alignment(vertical="top", wrap_text=(c in (2, 5, 7, 10, 11, 12, 13)))
    ws3.cell(row=r, column=3).fill = PatternFill("solid", fgColor="FFC7CE")
    if "要確認" in wbs_c:
        ws3.cell(row=r, column=10).fill = PatternFill("solid", fgColor="FFEB9C")
for c, w in enumerate([5, 66, 12, 16, 28, 20, 34, 26, 16, 40, 30, 62, 34], 1):
    ws3.column_dimensions[get_column_letter(c)].width = w
ws3.freeze_panes = "A2"
ws3.append([])
ws3.append(["注: 取得NG9件は第1回準備・データ作成（WBS 2.3.x）の対象テストデータ。作成12/08〜12/11・納品12/11・受入12/18（2.2/2.6）。12/08時点の未配置は日程どおりであり、本番障害ではない。"])
ws3.cell(row=ws3.max_row, column=1).font = BODY_FONT
ws3.append(["注: 担当・日程はWBS（外部連携テスト_WBS日別計画.xlsx）準拠。黄色の作成欄＝WBS明示行なし・対応要確認（Q14）。生成側（仕組み）は既存Layer0／新规DSS(L③)の区別であり、テストデータはWBSで作成する。"])
ws3.cell(row=ws3.max_row, column=1).font = BODY_FONT
ws3.append(["注: チェックは集計GCS本番(snd-trc-dwh-prd)ほかに対して実施。TBL設定のdev/stgバケットおよびテストデータの配置先バケットは別途確認（Q12）。"])
ws3.cell(row=ws3.max_row, column=1).font = BODY_FONT

wb.save(OUT)
print("saved:", OUT)
print("total rows:", len(rows))
for d in ("FROM", "TO", "DBGET"):
    print(d, dict(Counter(r[8] for r in rows if r[0] == d)))