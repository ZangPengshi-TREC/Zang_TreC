# 発注勧告IF OrderSV版（倉庫系）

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
