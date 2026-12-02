# 発注勧告IF OrderSV版（店舗系）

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
