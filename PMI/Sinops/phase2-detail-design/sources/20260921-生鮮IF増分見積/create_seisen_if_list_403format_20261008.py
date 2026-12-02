#!/usr/bin/env python3
"""生鮮IF整理（見積403のIF明細と同じ列構成）。

列構成は 403 見積のIF明細（No／系統／IF No.／IF名称／区分／データ元／連携先／L①②③／
レイヤー数／難易度／本数／テスト仕様書／テストデータ準備／テスト実施／不具合対応／小計／備考）。
テスト工数のルールは 403 の既存行から読み取った推定（シート「ルール」）。
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).resolve().parent / "生鮮IF整理_403形式_20261008.xlsx"

NAVY = "1F4E78"
YELLOW = "FFF2CC"
GRAY = "F2F2F2"
GREEN = "E2EFDA"
ORANGE = "FCE4D6"
FONT = "Yu Gothic"
thin = Side(style="thin", color="A6A6A6")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

SYS_A = "自動補充（生鮮）"
SYS_B = "自動補充（生鮮・流用）"
SYS_C = "Sinops W（倉庫・対象外）"
O, X = "○", "－"

# (系統, IF No., IF名称, 区分, データ元, 連携先, L1, L2, L3, 難易度, 本数, 備考, 対応)
A_ROWS = [
    (SYS_A, "S24（仮採番）", "生鮮発注勧告（当日分）kankoku.txt", "トラン（受信）", "Sinops-R", "生鮮統合発注",
     O, X, O, "大", 1.0,
     "新規IF（1.5本換算の1本）。非生鮮の発注勧告とは項目・ファイルが違うため流用しない。Sinops→生鮮発注統合", "新規"),
    (SYS_A, "S25（仮採番）", "生鮮発注勧告（翌日以降分）subkankoku.txt", "トラン（受信）", "Sinops-R", "生鮮統合発注",
     O, X, O, "大", 0.5,
     "新規IF（1.5本換算の0.5本）。当日分とレイアウト類似", "新規"),
    (SYS_A, "S26（仮採番）", "生鮮勧告→発注統合変換", "トラン", "生鮮勧告ファイル（S24/S25）", "生鮮発注統合",
     O, X, O, "大", 1.0,
     "新規IF。当日・翌日を1ジョブで発注統合向けに変換。現行の生鮮→発注統合IFは流用不可（非生鮮の発注IFを参照して新規）", "新規"),
    (SYS_A, "S11（仮採番）", "生鮮入荷実績 nyuka.txt", "トラン", "入荷サーバ（基幹）", "Sinops-R",
     O, X, O, "中", 1.0,
     "差分IF。ベンダー分は非生鮮と同じ／伝票区分が違う／PC・CKは振替。連休明けに仕入明細＋振替伝票を確認", "差分"),
    (SYS_A, "S12（仮採番）", "生鮮入荷予定 nyuka_yotei.txt", "トラン", "入荷サーバ（基幹）＋PC/CK別SQL", "Sinops-R",
     O, X, O, "大", 1.0,
     "差分IF。ベンダー分は非生鮮と同じ。PC/CKは別SQLサーバをDBGET（2系統＋作成時刻の待ち合わせ）", "差分"),
    (SYS_A, "S13（仮採番）", "生鮮発注スケジュール sii.txt", "マスタ", "マスタサーバ（基幹）＋PC/CK別SQL", "Sinops-R",
     O, O, O, "大", 1.0,
     "差分IF。ベンダー分は非生鮮と同じ。PC/CKは別SQLサーバをDBGET。L②は既存Intake流用（設計開発は0）", "差分"),
]

B_NOTE = "非生鮮と同じ（先方協議の結果）。当社未同席・実データ未確認。B1の突合で確認。本数は既存行に含むため増分0"
B_ROWS = [
    (SYS_B, "Sinops-01", "商品マスタ item_mst.txt", "マスタ", "マスタサーバ", "Sinops-R", O, O, O, "－", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-02", "店舗商品マスタ store_item_mst.txt", "マスタ", "マスタサーバ", "Sinops-R", O, O, O, "－", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-03", "カテゴリマスタ category_mst.txt", "マスタ", "マスタサーバ", "Sinops-R", O, O, O, "－", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-04", "仕入先マスタ supplier_mst.txt", "マスタ", "マスタサーバ", "Sinops-R", O, O, O, "－", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-05", "ケースバラ変換マスタ case_bara.txt", "マスタ", "マスタサーバ", "Sinops-R", O, O, O, "－", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-06", "販売実績 pos.txt", "トラン", "POSサーバ", "Sinops-R", O, X, O, "－", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-07", "時間帯別販売数量 hour_pos.txt", "トラン", "POSサーバ", "Sinops-R", O, X, O, "－", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-08", "来客数実績 kyaku_su.txt", "トラン", "POSサーバ", "Sinops-R", O, X, O, "－", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-09", "廃棄情報 haiki.txt", "トラン", "要確認", "Sinops-R", O, X, O, "小", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-10", "在庫修正 zaiko_shusei.txt", "トラン", "在庫サーバ", "Sinops-R", O, X, O, "中", 0, B_NOTE, "流用"),
    (SYS_B, "Sinops-14", "棚割明細 location_details.txt", "マスタ", "棚割サーバ", "Sinops-R", O, O, O, "大", 0, B_NOTE + "。双方向", "流用"),
    (SYS_B, "Sinops-15", "新商品用在庫データ連携", "トラン", "棚割サーバ＋マスタサーバ", "Sinops-R", O, X, O, "大", 0, B_NOTE, "流用"),
]

C_NOTE = "DC在庫なし（生鮮は倉庫を使わない）→ 対象外"
C_ROWS = [
    (SYS_C, "Sinops-16", "商品マスタ【倉庫】mst.txt", "マスタ", "マスタサーバ", "Sinops-R（倉庫）", O, O, O, "－", 0,
     C_NOTE + "。TRIAL青果水煮相当は無し（確認済）", "対象外"),
    (SYS_C, "Sinops-17", "仕入先マスタ【倉庫】supmst.txt", "マスタ", "マスタサーバ", "Sinops-R（倉庫）", O, O, O, "－", 0, C_NOTE, "対象外"),
    (SYS_C, "Sinops-18", "仕入先休日設定【倉庫】sof.txt", "マスタ", "マスタサーバ", "Sinops-R（倉庫）", O, O, O, "－", 0, C_NOTE, "対象外"),
    (SYS_C, "Sinops-19", "仕入先発注曜日設定【倉庫】sii.txt", "マスタ", "マスタサーバ", "Sinops-R（倉庫）", O, O, O, "－", 0, C_NOTE, "対象外"),
    (SYS_C, "Sinops-20", "発注実績【倉庫】tkh.txt", "トラン", "要確認", "Sinops-R（倉庫）", O, X, O, "－", 0, C_NOTE, "対象外"),
    (SYS_C, "Sinops-21", "受払明細【倉庫】uke.txt", "トラン", "在庫サーバ", "Sinops-R（倉庫）", O, X, O, "－", 0, C_NOTE, "対象外"),
    (SYS_C, "Sinops-22", "発注勧告（当日分）【倉庫】", "トラン（受信）", "Sinops-R（倉庫）", "TRIAL MD基幹", O, X, O, "－", 0, C_NOTE, "対象外"),
    (SYS_C, "Sinops-23", "発注勧告（翌日以降分）【倉庫】", "トラン（受信）", "Sinops-R（倉庫）", "TRIAL MD基幹", O, X, O, "－", 0, C_NOTE, "対象外"),
]

HEAD = ["No", "系統", "IF No.", "IF名称", "区分", "データ元\n(Layer①抽出元)", "連携先", "L①", "L②", "L③",
        "レイヤー\n数", "難易度", "本数", "テスト\n仕様書", "テスト\nデータ\n準備", "テスト\n実施\n(含ST)", "不具合\n対応", "小計",
        "備考・根拠", "対応"]
WIDTH = [5, 22, 14, 38, 12, 26, 18, 5, 5, 5, 8, 7, 7, 9, 9, 9, 9, 8, 70, 8]


def style_header(c):
    c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER


def main() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "生鮮IF整理"

    ws["B1"] = "生鮮IF整理（見積403 IF明細と同じ列構成）"
    ws["B1"].font = Font(name=FONT, size=14, bold=True, color=NAVY)
    ws["B2"] = ("今回の生鮮増分で対応が要るIFを上段に、流用（増分0）・対象外（倉庫）を下段に置く。"
                "黄色セル（L①②③・難易度・本数）を入力すると、レイヤー数・テスト工数・小計が再計算される。")
    ws["B2"].font = Font(name=FONT, size=9, color="595959")

    hr = 4
    for i, h in enumerate(HEAD, 1):
        style_header(ws.cell(hr, i, h))
        ws.column_dimensions[ws.cell(hr, i).column_letter].width = WIDTH[i - 1]
    ws.row_dimensions[hr].height = 44

    dv_layer = DataValidation(type="list", formula1='"○,－"', allow_blank=False)
    dv_diff = DataValidation(type="list", formula1='"小,中,大,－"', allow_blank=False)
    ws.add_data_validation(dv_layer)
    ws.add_data_validation(dv_diff)

    def section(row, text, color):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(HEAD))
        c = ws.cell(row, 1, text)
        c.font = Font(name=FONT, size=10, bold=True, color=NAVY)
        c.fill = PatternFill("solid", fgColor=color)
        c.alignment = Alignment(horizontal="left", vertical="center")

    r = hr + 1
    n = 0
    ranges = {}
    for title, color, rows, key in [
        ("A. 今回の生鮮で対応が要るIF（新規3本・差分3本）", GREEN, A_ROWS, "A"),
        ("B. 流用（非生鮮と同じ・増分0）※先方協議の結果。当社未確認のためB1で突合", GRAY, B_ROWS, "B"),
        ("C. 対象外（DC在庫なし・倉庫系）", ORANGE, C_ROWS, "C"),
    ]:
        section(r, title, color)
        r += 1
        start = r
        for row in rows:
            n += 1
            (sysn, ifno, name, kind, src, dst, l1, l2, l3, diff, cnt, note, resp) = row
            vals = {1: n, 2: sysn, 3: ifno, 4: name, 5: kind, 6: src, 7: dst, 8: l1, 9: l2, 10: l3,
                    12: diff, 13: cnt, 19: note, 20: resp}
            for col, v in vals.items():
                ws.cell(r, col, v)
            ws.cell(r, 11, f'=COUNTIF(H{r}:J{r},"○")')
            ws.cell(r, 14, f'=ROUND(IF(L{r}="大",1.5,IF(L{r}="中",1,IF(L{r}="小",0.5,0)))*M{r},1)')
            ws.cell(r, 15, f'=ROUND(IF(L{r}="大",2,IF(L{r}="中",1,IF(L{r}="小",0.5,0)))*M{r},1)')
            ws.cell(r, 16, f'=ROUND(IF(L{r}="大",1.5,IF(L{r}="中",1,IF(L{r}="小",0.5,0)))*K{r}*M{r},1)')
            ws.cell(r, 17, f"=ROUND(0.3*P{r},1)")
            ws.cell(r, 18, f"=SUM(N{r}:Q{r})")
            for col in range(1, len(HEAD) + 1):
                c = ws.cell(r, col)
                c.font = Font(name=FONT, size=10)
                c.border = BORDER
                c.alignment = Alignment(
                    horizontal="center" if col in (1, 8, 9, 10, 11, 12, 20) else ("right" if 13 <= col <= 18 else "left"),
                    vertical="center", wrap_text=col in (4, 6, 19))
                if col in (8, 9, 10, 12, 13):
                    c.fill = PatternFill("solid", fgColor=YELLOW)
                if 13 <= col <= 18 and col != 13:
                    c.number_format = "0.0"
                if col == 13:
                    c.number_format = "0.0" if key == "A" else "0"
            dv_layer.add(ws.cell(r, 8))
            dv_layer.add(ws.cell(r, 9))
            dv_layer.add(ws.cell(r, 10))
            dv_diff.add(ws.cell(r, 12))
            ws.row_dimensions[r].height = 30
            r += 1
        ranges[key] = (start, r - 1)

    # 合計
    a0, a1 = ranges["A"]
    last = r - 1
    ws.cell(r, 4, "合計（A＝今回の増分）")
    ws.cell(r, 13, f"=SUM(M{a0}:M{a1})")
    for col in range(14, 19):
        L = ws.cell(r, col).column_letter
        ws.cell(r, col, f"=SUM({L}{a0}:{L}{a1})")
    for col in range(1, len(HEAD) + 1):
        c = ws.cell(r, col)
        c.font = Font(name=FONT, size=10, bold=True)
        c.fill = PatternFill("solid", fgColor="D9E1F2")
        c.border = BORDER
        c.alignment = Alignment(horizontal="right" if 13 <= col <= 18 else "left", vertical="center")
        if 13 <= col <= 18:
            c.number_format = "0.0"
    ws.cell(r, 19, "テスト工数は403の既存行から読み取ったルールでの参考値。標準案157.5人日（調査・Mapping〜詳細設計・開発・単体）には含まない")
    ws.cell(r, 19).alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[r].height = 30
    ws.freeze_panes = "E5"
    ws.sheet_view.showGridLines = False

    # ルール
    w2 = wb.create_sheet("ルール")
    w2.column_dimensions["A"].width = 24
    w2.column_dimensions["B"].width = 14
    w2.column_dimensions["C"].width = 14
    w2.column_dimensions["D"].width = 14
    w2.column_dimensions["E"].width = 60
    w2["A1"] = "テスト工数ルール（403の既存行から読み取った推定）"
    w2["A1"].font = Font(name=FONT, size=12, bold=True, color=NAVY)
    for i, h in enumerate(["列", "小", "中", "大", "備考"], 1):
        style_header(w2.cell(3, i, h))
    rules = [
        ("テスト仕様書（1本）", 0.5, 1.0, 1.5, "本数を掛ける"),
        ("テストデータ準備（1本）", 0.5, 1.0, 2.0, "本数を掛ける"),
        ("テスト実施・含ST（1本・1層）", 0.5, 1.0, 1.5, "×レイヤー数×本数"),
        ("不具合対応", "実施×0.3", "実施×0.3", "実施×0.3", "0.1人日単位で四捨五入"),
        ("小計", "合計", "合計", "合計", "上記4列の和"),
    ]
    for i, row in enumerate(rules, 4):
        for j, v in enumerate(row, 1):
            c = w2.cell(i, j, v)
            c.font = Font(name=FONT, size=10)
            c.border = BORDER
    w2["A10"] = "検証: 403の例（中・2層・1本＝4.6、大・2層＝7.4、大・3層＝9.4、小・2層＝2.3、棚割14本＝64.4）と一致する。"
    w2["A10"].font = Font(name=FONT, size=9, color="595959")
    w2["A11"] = "注意: 画像が小さく読み取りに誤差の可能性あり。403の原本と突合してから確定すること。"
    w2["A11"].font = Font(name=FONT, size=9, color="C00000")
    w2["A13"] = "難易度の置き方（A）"
    w2["A13"].font = Font(name=FONT, size=10, bold=True, color=NAVY)
    for i, t in enumerate([
        "発注勧告・勧告→発注統合変換・入荷予定・発注スケジュール＝大（Mapping難易度 高5に対応）",
        "入荷実績＝中（Mapping難易度 中4に対応。非生鮮の入荷実績と同じ）",
        "発注勧告 当日1本＋翌日以降0.5本＝1.5本換算",
    ], 14):
        w2.cell(i, 1, t).font = Font(name=FONT, size=10)
    w2.sheet_view.showGridLines = False

    wb.save(OUT)
    print("OK", OUT.name, "rows", n)


if __name__ == "__main__":
    main()
