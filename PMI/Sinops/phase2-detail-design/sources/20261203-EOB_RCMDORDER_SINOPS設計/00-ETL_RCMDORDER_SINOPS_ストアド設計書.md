# ETL_RCMDORDER_SINOPS ストアド設計書

| 項目 | 内容 |
|------|------|
| 対象課題 | 390011_自動発注基盤再構築_ロジックSV |
| 対象DB | EOB |
| 対象オブジェクト | `ETL_RCMDORDER_MAIN_SINOPS` / `ETL_RCMDORDER_COPY_SINOPS` / `ETL_RCMDORDER_INSERT_SINOPS` |
| 元作成 | 2019-03-22　10135649 Yangzhuang |
| 本稿整理日 | 2026-12-03 |
| 目的 | Sinops発注勧告データをEOBへ反映する処理の設計整理 |

---

## 1. 概要

SMART／ETL側で作成した勧告一時表（`ETLTMP_RCMDORDER_*`）を入力とし、店舗単位で転送件数を記録したうえで、`EOBTempOrderData_xxxx` の推奨発注数・発注数等を更新する。

| ストアド | 役割 |
|----------|------|
| `ETL_RCMDORDER_MAIN_SINOPS` | 入口。COPY → INSERT を順呼びし、開始／終了ログを残す |
| `ETL_RCMDORDER_COPY_SINOPS` | 転送店舗数・件数チェックと件数履歴登録（本SINOPS版は正式表へのデータCOPY処理なし） |
| `ETL_RCMDORDER_INSERT_SINOPS` | CAOConfig参照のうえ EOBTempOrderData を更新（通常／日配） |

呼び出し例：

```sql
EXEC ETL_RCMDORDER_MAIN_SINOPS
  'ETLTMP_RCMDORDER_0036_JIHAXM',  -- 一時表名
  0036,                            -- 店舗CD（現状未使用）
  'JIHAXM';                         -- JobName
```

---

## 2. 全体構成図

```mermaid
flowchart TB
  subgraph SMART["SMART / ETL 前段"]
    TMP["一時表<br/>EOB.dbo.@tmptable_true<br/>例: ETLTMP_RCMDORDER_0036_JIHAXM"]
  end

  subgraph MAIN["ETL_RCMDORDER_MAIN_SINOPS"]
    M1["開始ログ<br/>SP_CAOTranoutLog(Status=0)"]
    M2["ETL_RCMDORDER_COPY_SINOPS"]
    M3["ETL_RCMDORDER_INSERT_SINOPS"]
    M4{"子結果<br/>OutputFLG=0?"}
    M5["異常ログ Status=1<br/>SELECT 1/0 で強制失敗"]
    M6["正常終了ログ Status=2"]
    M1 --> M2 --> M3 --> M4
    M4 -->|No| M5
    M4 -->|Yes| M6
  end

  subgraph EOB["EOB 側オブジェクト"]
    CNT["SP_CAOTranoutCounts<br/>転送件数履歴"]
    CFG["CAOConfig_xxxx"]
    ETOD["EOBTempOrderData_xxxx"]
    LOG["SP_CAOTranoutLog"]
  end

  TMP --> MAIN
  M2 --> CNT
  M2 --> LOG
  M3 --> CFG
  M3 --> ETOD
  M3 --> LOG
  M1 --> LOG
  M5 --> LOG
  M6 --> LOG
```

---

## 3. 共通仕様

### 3.1 引数（3ストアド共通）

| 引数 | 型 | 説明 |
|------|-----|------|
| `@tmptable_true` | varchar(100) | 参照元一時表名（`EOB.dbo.` 配下） |
| `@tencd` | int | 店舗CD（コメント上「現状:使用なし」。処理内は一時表の BranchCD を使用） |
| `@JobName` | varchar(100) | SMART元サーバのジョブグループ名 |

子ストアドは `@OutputFLG`（戻り値／OUTPUT）を持つ。**0=正常、1=異常**。

### 3.2 一時表から取得するキー

処理冒頭で動的SQLにより一時表から取得：

```sql
SELECT TOP 1 @BranchCD = BranchCD, @JAN = JAN
FROM EOB.dbo.{@tmptable_true}
```

店舗CD文字列化：`@strBranchCD = RIGHT('0000' + CAST(@BranchCD AS VARCHAR), 4)`  
→ 店別テーブル名 `CAOConfig_xxxx` / `EOBTempOrderData_xxxx` に使用。

### 3.3 店舗件数チェック（COPY / INSERT 共通）

```sql
SELECT @Count = COUNT(BranchCD)
FROM EOB.dbo.{一時表}
GROUP BY BranchCD
-- @@ROWCOUNT → @BranchCount（店舗数）
```

| 条件 | 結果 |
|------|------|
| `@BranchCount > 1` | 異常：`複数対象店舗がある` |
| `@BranchCount = 0` | 異常：`データなし` |
| `@BranchCount = 1` | 継続 |

転送件数 `@TransCount`：

| 条件 | `@TransCount` |
|------|---------------|
| `CAST(JAN AS BIGINT)=0` かつ `@Count=1` | **0**（空データ扱い） |
| 上記以外 | `@Count` |

### 3.4 ログ

| 呼出 | SystemCD | Status | 意味 |
|------|----------|--------|------|
| 開始 | MAIN/COPY=**99**、INSERT=**33** | 0 | 開始 |
| 異常 | 同上 | 1 | 失敗 |
| 正常終了 | 同上 | 2 | 成功 |

共通：`EXEC EOB.dbo.SP_CAOTranoutLog @SystemCD, @JobName, @ProcName, @BranchCD, @Status, @ErrCode, @ErrPosition`

---

## 4. ETL_RCMDORDER_MAIN_SINOPS

### 4.1 処理概要

入口ストアド。COPY → INSERT を順次実行し、いずれか失敗時は異常ログのうえ `SELECT 1/0` で呼び出し元に例外を返す。

### 4.2 処理フロー

```mermaid
flowchart TD
  A([開始]) --> B[変数初期化<br/>SystemCD=99 / ProcName設定]
  B --> C[一時表から BranchCD, JAN 取得]
  C --> D[開始ログ Status=0]
  D --> E[EXEC ETL_RCMDORDER_COPY_SINOPS]
  E --> F{OutputFLG=0?}
  F -->|No| G[ErrPosition=<br/>ETL_RCMDORDER_COPYの実行が失敗]
  G --> Z
  F -->|Yes| H[EXEC ETL_RCMDORDER_INSERT_SINOPS]
  H --> I{OutputFLG=0?}
  I -->|No| J[ErrPosition=<br/>ETL_RCMDORDER_INSERTの実行が失敗]
  J --> Z
  I -->|Yes| K[正常ログ Status=2]
  K --> L([正常終了])
  Z[異常ログ Status=1<br/>SELECT 1/0] --> M([異常終了])
```

### 4.3 備考

- 旧コードにあった `ETL_STOCKALL_INSERT` 呼び出しはコメントアウト済み。現行は `ETL_RCMDORDER_INSERT_SINOPS` のみ。
- MAIN 側は子の戻り値（`EXEC @OutputFLG = ...`）で成否判定。

---

## 5. ETL_RCMDORDER_COPY_SINOPS

### 5.1 処理概要

ヘッダコメント上は「正式テーブルへ投入＋件数記録」だが、**本SINOPS版ソースでは件数チェックと `SP_CAOTranoutCounts` 登録まで**で、正式表への INSERT/COPY 本体は存在しない（「以上部分が共通」の直後に LOG へ遷移）。

### 5.2 処理フロー

```mermaid
flowchart TD
  A([開始]) --> B[変数初期化 SystemCD=99]
  B --> C[一時表から BranchCD, JAN]
  C --> D[開始ログ Status=0]
  D --> E[店舗数・件数集計<br/>BranchCount / Count]
  E --> F{BranchCount?}
  F -->|大于1| G[Err: 複数対象店舗がある]
  F -->|0| H[Err: データなし]
  F -->|1| I[strBranchCD 生成]
  I --> J{JAN=0 かつ Count=1?}
  J -->|Yes| K[TransCount=0]
  J -->|No| L[TransCount=Count]
  K --> N
  L --> N[SP_CAOTranoutCounts<br/>DataType=RCMDORDER<br/>Mode=1]
  N --> O[正常ログ Status=2<br/>OutputFLG=0]
  G --> P
  H --> P[異常ログ Status=1<br/>OutputFLG=1]
  O --> Q([RETURN OutputFLG])
  P --> Q
```

### 5.3 件数履歴

```text
DataType   = 'RCMDORDER'
UpdateDate = 当日（yyyy/mm/dd）
呼出       = SP_CAOTranoutCounts @JobName, @DataType, @UpdateDate, @BranchCD, 1, @TransCount, @TransDataSum
```

### 5.4 設計上の注意

- コメント「ETLからのデータを正式テーブルに入れる」に対し、SINOPS版 COPY 本体にデータ書込がない点は、実装／設計の差分として明記する。
- データ実体のEOB反映は **INSERT_SINOPS** が担当。

---

## 6. ETL_RCMDORDER_INSERT_SINOPS

### 6.1 処理概要

一時表の勧告数を、店別 `CAOConfig_xxxx`（CAOMethod=`04`、当該曜日のLT≥1）と突合し、`EOBTempOrderData_xxxx` を更新する。

### 6.2 処理フロー（全体）

```mermaid
flowchart TD
  A([開始]) --> B[初期化 SystemCD=33]
  B --> C[BranchCD / JAN 取得・開始ログ]
  C --> D[店舗数チェック]
  D --> E{BranchCount OK?}
  E -->|No| Z
  E -->|Yes| F[曜日 WeekDay 取得<br/>Sun..Sat]
  F --> G[#CAODataGet 作成]
  G --> H{TransCount > 0?}
  H -->|Yes| I[一時表 × CAOConfig_xxxx<br/>対象商品リスト投入]
  H -->|No| J
  I --> J[SCAN_FLG 初期化 UPDATE]
  J --> K[通常商品 UPDATE<br/>OrderType=0]
  K --> L[日配商品 UPDATE<br/>OrderType=1 / LT1〜6]
  L --> M[DROP #CAODataGet]
  M --> N[正常ログ OutputFLG=0]
  N --> O([RETURN 0])
  Z[異常ログ OutputFLG=1] --> P([RETURN 1])
```

### 6.3 曜日取得

`DATEPART(dw, GETDATE())` → `Sun` / `Mon` / `Tue` / `Wed` / `Thu` / `Fri` / `Sat`  
→ `CAOConfig_xxxx` の曜日列名として動的参照（リードタイム値）。

※SQL Server の `DATEFIRST` 設定に依存する点に留意。

### 6.4 一時表 #CAODataGet

| 列 | 型 | 内容 |
|----|-----|------|
| BranchCD | smallint | 店舗 |
| JAN | varchar(13) | JAN |
| CAOMethod | varchar(4) | 設定メソッド |
| Leadtime | int | 当該曜日のLT（CAOConfig 曜日列） |
| Rcmd_Order_Num | int | 推奨発注数 |
| Ordertype | int | 0=通常 / 1=日配 |

投入条件（`TransCount > 0` 時）：

- 元：`EOB.dbo.{一時表} CR`
- LEFT JOIN：`CAOConfig_{店4桁}` のうち  
  - 当該曜日列 `>= 1`  
  - `CAOMethod = '04'`
- 結合キー：BranchCD + JAN

### 6.5 SCAN_FLG 初期化

対象：`EOBTempOrderData_{店}`  

| 条件 | 内容 |
|------|------|
| 更新内容 | `SCAN_FLG=0`, `USER_CD=0`, `SCAN_DATE=NULL` |
| WHERE | `DATEPART(HOUR, SCAN_DATE) <= 0` かつ `SCAN_FLG=1` かつ `IMP_FLG=0` |
| 対象JAN | `#CAODataGet` かつ `Rcmd_Order_num > 0` |

※コメント上は「≦7時」だったが、現行は `<=0`（実質 SCAN_DATE の時が0の行）。

### 6.6 通常商品更新（OrderType = 0）

対象：`EOBTempOrderData` × `#CAODataGet`（`OrderType=0`）

| 列 | 更新内容 |
|----|----------|
| USER_CD | `SCAN_FLG=0` のとき **99990038**、スキャン済は既存維持（OSM-33720） |
| RCMD_ORDER_NUM | 勧告数 |
| ORDER_NUM | 未スキャン時のみ勧告数へ更新。スキャン済は既存 ORDER_NUM 維持 |

### 6.7 日配商品更新（OrderType = 1）

条件：`OrderType=1` かつ `SCAN_FLG=0`

| 列 | 更新内容 |
|----|----------|
| ORDER_NUM / RCMD_ORDER_NUM | 勧告数 |
| USER_CD | 99990038 |
| ORDER_TYPE | 1 |
| ORDER_NUM_P{n} | Leadtime=n のとき勧告数（n=1〜6）※OSM-33453 で P5/P6 対応 |
| DELIV_DAY_P{n} | Leadtime=n のとき `GETDATE()+n` 日（日付型） |

---

## 7. テーブル／オブジェクト一覧

| オブジェクト | 用途 |
|--------------|------|
| `EOB.dbo.{@tmptable_true}` | ETL投入一時表（店・JAN・勧告数・OrderType 等） |
| `EOB.dbo.CAOConfig_xxxx` | 店別CAO設定（Method・曜日別LT） |
| `EOB.dbo.EOBTempOrderData_xxxx` | 店別EOB一時発注データ（更新先） |
| `SP_CAOTranoutLog` | 処理ログ |
| `SP_CAOTranoutCounts` | 転送件数履歴 |

一時表で参照される主な列（INSERTロジックより推定）：

- `BranchCD`, `JAN`, `Rcmd_Order_Num`, `Ordertype`

---

## 8. エラー一覧

| 発生箇所 | ErrPosition（例） | 備考 |
|----------|-------------------|------|
| COPY | 複数対象店舗がある | BranchCount>1 |
| COPY | データなし | BranchCount=0 |
| INSERT | 同上 | 同左 |
| INSERT | 曜日取得失敗 | DATEPART 後 |
| INSERT | 日配ロジック展開状況を取得する | #CAODataGet CREATE 失敗時メッセージ（文言が処理と不一致の可能性） |
| INSERT | 対象商品リストを取得する | 動的INSERT失敗 |
| INSERT | EOBTEMPORDERDATA_xxxxのSCAN_FLGを初期化にする | |
| INSERT | 通常商品のEOB更新 | |
| INSERT | 日配商品のEOB更新 | |
| MAIN | ETL_RCMDORDER_COPYの実行が失敗 | 子異常 |
| MAIN | ETL_RCMDORDER_INSERTの実行が失敗 | 子異常 |

MAIN 異常時はログ後に `SELECT 1/0` で例外送出。

---

## 9. シーケンス（時系列）

```mermaid
sequenceDiagram
  participant Caller as 呼び出し元(SMART/ETL)
  participant MAIN as MAIN_SINOPS
  participant COPY as COPY_SINOPS
  participant INS as INSERT_SINOPS
  participant EOB as EOBTempOrderData_xxxx
  participant CFG as CAOConfig_xxxx
  participant Log as SP_CAOTranoutLog/Counts

  Caller->>MAIN: EXEC(一時表, 店, JobName)
  MAIN->>Log: 開始 Status=0
  MAIN->>COPY: EXEC
  COPY->>Log: 開始
  COPY->>COPY: 店舗数・件数チェック
  COPY->>Log: SP_CAOTranoutCounts
  COPY-->>MAIN: OutputFLG
  MAIN->>INS: EXEC
  INS->>Log: 開始
  INS->>CFG: Method=04・曜日LT参照
  INS->>EOB: SCAN_FLG初期化
  INS->>EOB: 通常更新 OrderType=0
  INS->>EOB: 日配更新 OrderType=1
  INS-->>MAIN: OutputFLG
  alt 正常
    MAIN->>Log: Status=2
  else 異常
    MAIN->>Log: Status=1
    MAIN-->>Caller: SELECT 1/0
  end
```

---

## 10. 変更履歴（ソース上確認できたもの）

| 日付／識別 | 内容 |
|------------|------|
| 2019-03-22 | 初版（Yangzhuang） |
| 2026-10-31 OSM-33720 | 通常更新：スキャン済行の USER_CD を上書きしない |
| 2026-10-31 OSM-33453 | 日配：LT5・LT6（ORDER_NUM_P5/P6, DELIV_DAY_P5/P6）対応 |

---

## 11. 設計確認メモ

1. **COPY_SINOPS に正式表コピーが無い**  
   件数ログ専用に近い。旧非SINOPS版との差分確認が必要。
2. **SystemCD の不統一**  
   MAIN/COPY=99、INSERT=33。意図確認。
3. **`@tencd` 未使用**  
   実店舗は一時表の BranchCD 依存。
4. **SCAN_FLG 初期化の時刻条件**  
   コメント「≦7」と実装 `<=0` の差。
5. **曜日はサーバ DATEFIRST 依存**  
   環境差異に注意。

---

## 付録：呼出関係の簡易図

```mermaid
flowchart LR
  MAIN["MAIN_SINOPS"] --> COPY["COPY_SINOPS<br/>件数・履歴"]
  MAIN --> INS["INSERT_SINOPS<br/>EOB更新"]
  COPY --> Counts["TranoutCounts"]
  INS --> ETOD["EOBTempOrderData_xxxx"]
  INS --> CFG["CAOConfig_xxxx"]
```
