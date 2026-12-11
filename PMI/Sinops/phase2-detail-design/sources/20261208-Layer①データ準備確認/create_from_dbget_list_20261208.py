# -*- coding: utf-8 -*-
"""FROM・DBGET 専用版のデータ準備確認LISTを生成する（TOは対象外）。
行データ・名称・取得NG対応は create_data_ready_list_20261208.py を再利用する。"""
import importlib.util
import pathlib
from collections import Counter

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = pathlib.Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("base", HERE / "create_data_ready_list_20261208.py")
base = importlib.util.module_from_spec(spec)
spec.loader.exec_module(base)

rows = [r for r in base.rows if r[0] in ("FROM", "DBGET")]
issues = [q for q in base.issues if q[1] in ("FROM", "DBGET", "WBS")]
OUT = HERE / "データ準備確認LIST_FROM_DBGET_20261208.xlsx"

# ---- 元サーバ・正式名称・時間窓等（原本「データ一覧（FROM）」をファイルIDで突合） ----
SRC = "/Users/treqd/Downloads/開発整理Layer①.xlsx"
wb_src = openpyxl.load_workbook(SRC, data_only=True)
ws_dl = wb_src["データ一覧（FROM）"]
SERVER_BY_FID = {}
DL_BY_FID = {}
last_note = ""
for r in range(4, ws_dl.max_row + 1):
    fid = ws_dl.cell(row=r, column=6).value
    if not fid:
        continue
    note = str(ws_dl.cell(row=r, column=23).value or "").strip()
    if note == "同上":
        note = last_note
    elif note:
        last_note = note
    info = {
        "name": str(ws_dl.cell(row=r, column=5).value or "").strip(),
        "if": str(ws_dl.cell(row=r, column=2).value or "").strip(),
        "sv": str(ws_dl.cell(row=r, column=7).value or "").strip(),
        "place": str(ws_dl.cell(row=r, column=10).value or "").strip(),
        "recommend": str(ws_dl.cell(row=r, column=14).value or "").strip(),
        "count": ws_dl.cell(row=r, column=12).value,
        "size": ws_dl.cell(row=r, column=15).value,
        "note": note,
    }
    for part in str(fid).splitlines():
        if part.strip():
            SERVER_BY_FID[part.strip().upper()] = info["sv"]
            names = info["name"].splitlines()
            parts = [p.strip() for p in str(fid).splitlines() if p.strip()]
            one = dict(info)
            if len(names) == len(parts):
                one["name"] = names[parts.index(part.strip())].strip()
            DL_BY_FID[part.strip().upper()] = one
FID_BY_FROM_ROW = {
    3: "MST_TORIHIKI", 4: "MST_TORIHIKI", 5: "DIVISIONS", 6: "ORGANIZATIONS", 7: "LINES",
    8: "DEPARTMENTS", 9: "SUBDEPARTMENTS", 10: "VARIETIES", 11: "ITEMS", 12: "SUBSEGMENTS",
    13: "TANPIN_HAIKI_DAYLIST", 14: "TANPIN_HAIKI", 15: "DIFBRANCHPURCHASEINFO", 16: "DIFBRANCHSALESINFO",
    17: "PRODUCTS", 18: "PRODUCTS", 19: "PRODUCTSTAXTYPE", 20: "DAILY_DAY_CM", 21: "DAILY_DAY_D",
    22: "DAILY_TM_PT", 23: "BRANCHES", 24: "FOOTHOLDS", 25: "BLOCKS", 26: "AREAS",
    27: "PURCHASEGROUPBRANCHES", 28: "PURCHASEGROUPS", 29: "SALEGROUPBRANCHES", 30: "SALEGROUPS",
    31: "BUNDLES", 32: "JAN_TEN_ISSTOPORDER", 33: "TANPIN_HACHU_MEISAI_DAYLIST", 34: "TANPIN_HACHU_MEISAI",
    35: "ALLSIRE_DAYLIST", 36: "ALLSIRE_MEISAI", 37: "STD_VENDORRESTSET", 38: "MOD_LOC_ITEM",
    39: "CAOCONFIG", 40: "HIBETU_TANPIN_MEISAI_ZAIKO", 41: "kankoku", 42: "subkankoku",
    44: "ORDERGROUPBRANCHES", 45: "ORDERGROUPS", 46: "OLD_NEW_JAN_MAPPING", 47: "ORDER_SCHEDULE",
    48: "ORDERGROUPBRANCHES", 49: "JAN_TEN_ISSTOPORDER",
}
# DBGET: SQL取得元のサーバ（SV接続キー未定のため接続先は備考参照）
SERVER_BY_DBGET_ROW = {
    5: "CK（centralkitchen DB）", 6: "商談SV", 7: "生鮮発注SV", 8: "発注SV", 9: "発注SV", 10: "発注SV",
}
FID_BY_DBGET_ROW = {6: "OLD_NEW_JAN_MAPPING", 7: "SCHEDULE_PC", 8: "ORDER_SCHEDULE",
                    9: "ORDERGROUPBRANCHES", 10: "ORDERGROUPS"}
SABUN_ROWS = (4, 15, 16, 18)
def srow_of(row):
    return int(row[10].split("!")[1])
def fid_of(row):
    srow = srow_of(row)
    if row[0] == "FROM":
        return FID_BY_FROM_ROW.get(srow, "")
    return FID_BY_DBGET_ROW.get(srow, "")
def dl_of(row):
    return DL_BY_FID.get(fid_of(row).upper(), {})
def server_of(row):
    srow = srow_of(row)
    if row[0] == "FROM":
        return SERVER_BY_FID.get(fid_of(row).upper(), "")
    if srow in SERVER_BY_DBGET_ROW:
        return SERVER_BY_DBGET_ROW[srow]
    val = row[4].split()[1] if len(row[4].split()) > 1 else ""  # TEST行はSV接続キー値
    return "未定（SVキー空欄）" if val == "（空欄）" else val
def name_of(row):
    if row[0] == "FROM":
        info = dl_of(row)
        if info.get("name"):
            return info["name"] + ("（差分）" if srow_of(row) in SABUN_ROWS else "")
    return row[11]

wb = openpyxl.Workbook()
style_header = base.style_header
BODY_FONT, THIN = base.BODY_FONT, base.THIN
JUDGE_FILL, JUDGE_ORDER = base.JUDGE_FILL, base.JUDGE_ORDER

# 01_LIST
ws1 = wb.active
ws1.title = "01_準備確認LIST"
headers = ["No", "方向", "キー", "データ名称", "関連IF", "区分/順", "データ（ファイル/SQL）", "元サーバ",
           "元パス（GCS/DB接続）", "先パス（LV3同期/ローカル保存）",
           "元GCS置き時間", "おすすめ時間", "件数", "サイズ(MB)",
           "END", "元状態", "準備判定", "備考・要確認", "出典"]
ws1.append(headers)
style_header(ws1, 1, len(headers))
for i, row in enumerate(rows, 1):
    dl = dl_of(row)
    is_from = row[0] == "FROM"
    remarks = row[9]
    if is_from and dl.get("note"):
        remarks = (remarks + " / " if remarks else "") + "一覧備考:" + dl["note"]
    ws1.append([i, row[0], row[1], name_of(row), dl.get("if", ""), row[2], row[3], server_of(row),
                row[4], row[5], dl.get("place", "") if is_from else "", dl.get("recommend", "") if is_from else "",
                dl.get("count"), dl.get("size"),
                row[6], row[7], row[8], remarks, row[10]])
    r = i + 1
    for c in range(1, len(headers) + 1):
        cell = ws1.cell(row=r, column=c)
        cell.font = BODY_FONT
        cell.border = THIN
        cell.alignment = Alignment(vertical="top", wrap_text=(c in (4, 5, 7, 9, 10, 15, 18)))
    j = ws1.cell(row=r, column=17)
    if j.value in JUDGE_FILL:
        j.fill = PatternFill("solid", fgColor=JUDGE_FILL[j.value])
        j.font = Font(name="Yu Gothic", size=10, bold=True)
for c, w in enumerate([5, 8, 22, 30, 26, 8, 40, 18, 56, 56, 14, 14, 8, 9, 46, 10, 12, 60, 16], 1):
    ws1.column_dimensions[get_column_letter(c)].width = w
ws1.freeze_panes = "E2"
ws1.auto_filter.ref = f"A1:S{len(rows) + 1}"

# 00_サマリ
ws0 = wb.create_sheet("00_サマリ", 0)
ws0.append(["Layer① データ準備確認LIST（FROM・DBGET 専用）"])
ws0["A1"].font = Font(name="Yu Gothic", bold=True, size=14, color="1F4E79")
ws0.append(["作成日: 2026-12-08 / 原本: 開発整理Layer①.xlsx（TBL(FROM)・TBL(DBGET)） / TOは本LISTの対象外"])
ws0.append([])
ws0.append(["方向", "件数"] + list(JUDGE_ORDER))
style_header(ws0, 4, 2 + len(JUDGE_ORDER))
for d in ("FROM", "DBGET"):
    cnt = Counter(r[8] for r in rows if r[0] == d)
    ws0.append([d, sum(cnt.values())] + [cnt.get(k, 0) for k in JUDGE_ORDER])
cnt = Counter(r[8] for r in rows)
ws0.append(["合計", len(rows)] + [cnt.get(k, 0) for k in JUDGE_ORDER])
for r in range(5, 8):
    for c in range(1, 3 + len(JUDGE_ORDER)):
        cell = ws0.cell(row=r, column=c)
        cell.font = BODY_FONT
        cell.border = THIN
ws0.cell(row=7, column=1).font = Font(name="Yu Gothic", bold=True, size=10)
ws0.append([])
notes = [
    "■ 判定の意味",
    "　準備OK＝原本の疎通/検証が〇。未検証＝ーまたは空欄。設定未定＝END未定・SV接続キー未定など設定が埋まっていない。",
    "　取得NG＝12/08取得チェックで未配置（第1回テストデータ未作成/未配置。WBS 2.3.x・03シート参照）。",
    "　DBGETへ移管＝FROM側に残っているがDBGET側で管理する行（FROM側は削除候補）。要確認＝キーや重複に疑義。対象外＝不要と判明。",
    "　※疎通OKは経路確認であり、業務データの内容一致（件数・値）は1→1経路テストで別途確認する。",
    "",
    "■ パスの読み方（ディレクトリ＋ファイル名の完全パス）",
    "　元サーバ＝原本「データ一覧（FROM）」の元サーバ列（集計2/3/5/6・発注SV・自動発注SV・商談SV・Sinops・西友DWH等）。DBGETはSQL取得元のサーバ（接続キー未定分は備考参照）。",
    "　FROM: 元パス＝集計GCS等のバケット/ディレクトリ/ファイル名 → 先パス＝IFサーバー置き場LV3同期用(/DEX/LV3/…/${sday}/ファイル名)。",
    "　DBGET: 元パス＝DB接続先(DB区分/SV接続キー/DB名:ポート) → 先パス＝ローカル保存先(/DEX/LV3/…/${sday}/ファイル名)。",
    "　プレースホルダ: ${sday}=YYYYMMDD／${yday}=前日YYYYMMDD／${smin}=YYYYMMDDhhmmss。",
    "",
    "■ 名称・時間窓等の出典",
    "　データ名称＝原本「データ一覧（FROM）」のファイル名称（正式和名）。差分ファイルは（差分）を付記。DBGETの名称はSQL取得目的ベース。",
    "　関連IF・元GCS置き時間・おすすめ時間・件数・サイズ(MB)・一覧備考＝同ページより。置き時間＝元サーバがGCSへ配置する時間帯、おすすめ時間＝同期取得の推奨窓。",
    "　「同上」備考は前行の備考を継承して展開済み。件数・サイズは1→1経路テストの内容一致確認の参考値。",
    "",
    "■ 現状の要点",
    "　・FROM（GCSからの取得）46件中10件のみ疎通OK。12/08取得チェックで9件が取得NG。",
    "　・取得NG9件＝第1回準備・データ作成（WBS 2.3.x）の対象テストデータ。作成窓12/08〜12/11・納品12/11・受入12/18。12/08時点の未配置は日程どおり。",
    "　・担当はWBS準拠：集計SV3＝馬（2.3.2）／集計SV5＝馬（2.3.4）／Sinops勧告＝波多野・鳥越（2.3.7）。STD_VENDORRESTSET・CAOCONFIG・mod_loc_item の3件はWBS明示行なし（Q14）。",
    "　・DBGETはテスト1件を除き全件がSV接続キー未定で、検証に着手できない状態。STG接続先の確定が最優先。",
    "　・取得チェックは本番(prd)対象。TBL設定のdev/stg側の配置有無は別途確認（Q12）。",
    "　・TO（GCSへの転送）は本LISTの対象外。TOの元パス口径（原本TBL(TO)＝/SND/DATA/SEIYU/… vs LV3=/DEX/LV3/…）は開発と別途確認する。",
    "　・詳細な疑義は「02_要確認事項」、取得NGとWBS担当・日程の対応は「03_取得NG_WBS対応_1208」を参照。",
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

# 03_取得NG_WBS対応
ws3 = wb.create_sheet("03_取得NG_WBS対応_1208")
h3 = ["No", "gsパス", "失敗表示", "系統グループ", "生成側（仕組み）", "該当キー", "データ名称", "データ（ファイル）", "出典",
      "WBS作成（No/担当/日程/状態）", "WBS確認（No/担当/日程）", "原因・フォロー内容", "根拠"]
ws3.append(h3)
style_header(ws3, 1, len(h3))
for i, (srow, (gs, kind, group, cause, owner, gen, wbs_c, wbs_k, ev)) in enumerate(sorted(base.PROD_FAILS.items()), 1):
    match = next(r for r in rows if r[10] == f"TBL(FROM)!{srow}")
    ws3.append([i, gs, kind, group, gen, match[1], name_of(match), match[3], f"TBL(FROM)!{srow}", wbs_c, wbs_k, cause, ev])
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
for d in ("FROM", "DBGET"):
    print(d, dict(Counter(r[8] for r in rows if r[0] == d)))
print("issues:", [q[0] for q in issues])