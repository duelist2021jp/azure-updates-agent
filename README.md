# Azure アップデート レポート作成エージェント（試作版）

Azure Updates の公式情報を指定した期間で取得し、用途別（AI／Compute／Network／Storage など）に分類・要約して、PowerPoint 資料にまとめます。

## 仕組み

| 処理 | 担当 | 内容 |
|---|---|---|
| 1. 取得 | プログラム | Azure Updates 公式 API（`microsoft.com/releasecommunications/api/v2/azure`）から、期間内の記事をすべて取得 |
| 2. 状態の判定 | プログラム | タイトルの先頭とタグから「GA／プレビュー／提供終了／お知らせ」を判定 |
| 3. 分類・要約 | Microsoft Foundry のモデル | 決められたカテゴリから 1 つ選び、日本語の見出しと要約、カテゴリごとの動向を作成 |
| 4. 資料の作成 | プログラム | python-pptx で PowerPoint を作成。同じ内容を JSON でも保存 |

**日付と出典リンクは、API の値をプログラムがそのまま転記します**（AI は関与しません）。AI の回答から漏れた記事は、自動でもう一度問い合わせます（最大 2 回）。それでも処理できなかった記事は、Azure 側の製品カテゴリによる分類と本文冒頭の抜粋で補います。

## 準備

1. Python 3.11 以上と Azure CLI を用意します。
2. 依存パッケージをインストールします。Microsoft Agent Framework にプレリリース版が含まれるため、**`--pre` が必要です**。
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\pip install --pre -r requirements.txt
   ```
3. Microsoft Foundry にプロジェクトを作り、モデルをデプロイします。
4. `.env.example` を `.env` という名前でコピーし、プロジェクトのエンドポイントとモデルのデプロイ名を設定します。
5. Azure にログインします（`az login`）。実行するアカウントには、Foundry リソースの **Foundry User** ロール（旧名 Azure AI User）が必要です。サブスクリプションの所有者でも、このロールは別途付与が必要です。

## 使い方

```powershell
.\.venv\Scripts\python -m azure_updates_agent                        # 先週（月〜日）
.\.venv\Scripts\python -m azure_updates_agent --period last-month    # 先月
.\.venv\Scripts\python -m azure_updates_agent --days 14              # 今日を含む直近 14 日
.\.venv\Scripts\python -m azure_updates_agent --from 2026-11-01 --to 2026-11-15
.\.venv\Scripts\python -m azure_updates_agent --period last-week --no-llm   # AI を使わずに作成
```

資料は `output/Azure_Updates_<開始日>-<終了日>.pptx` に、同じ内容の JSON はその隣に保存されます。

| オプション | 説明 |
|---|---|
| `--period` | `last-week`（既定）、`this-week`、`last-month`、`this-month` |
| `--days N` | 今日を含む直近 N 日間 |
| `--from` / `--to` | 開始日と終了日（両日を含む、YYYY-MM-DD） |
| `--date-field` | `created`＝公開日で判定（既定）、`modified`＝公開日または更新日で判定（Preview→GA などの更新も拾う） |
| `--tz` | 期間を解釈するタイムゾーン（既定 `Asia/Tokyo`） |
| `--no-llm` | AI を使わず、製品カテゴリで分類し本文冒頭を掲載 |
| `--categories` | カテゴリ定義ファイルを差し替える |
| `-o` | 出力ファイルのパス |
| `-v` | 詳細ログ（AI の失敗理由の確認に使う） |

## 資料の構成

1. 表紙（期間・件数・作成日）
2. サマリー（合計、GA・プレビュー・提供終了の件数、カテゴリ別件数のグラフ）
3. カテゴリ別の詳細（今期の動向と、公開日・状態・内容・出典リンクの表。1 ページに 4 件）
4. この資料について（出典、判定方法、注意事項）

## カスタマイズ

- **カテゴリ**: `config/categories.json` を編集します。`description` は AI が分類するときの判断基準に、`azure_categories` は AI を使わないときの対応表になります。上にあるカテゴリほど優先度が高くなります。
- **要約の書き方**: `azure_updates_agent/classify.py` の `_instructions()` を編集します。
- **デザイン・1 ページの件数**: `azure_updates_agent/report.py` の先頭の定数を編集します。

## 既知の制約

- 対象は Azure Updates のみです。Azure Blog や Tech Community の記事は含みません（取得元は `fetch.py` に追加できます）。
- Ignite などがある月は 200 件を超えるため、月次の資料は 60 ページ前後になります。

## Azure Functions での定期実行

PC の電源が入っていなくても、Azure 上で資料が自動作成され、Blob Storage に保存されます。

| 関数 | きっかけ | 対象期間 | 保存先（コンテナー reports） |
|---|---|---|---|
| weekly_report | 毎週月曜 9:00（日本時間） | 先週（月〜日） | `weekly/<年>/Azure_Updates_<開始日>-<終了日>.pptx` |
| monthly_report | 毎月 1 日 9:00（日本時間） | 先月 | `monthly/<年>/...` |
| run_report | HTTP（手動） | 指定した期間 | `manual/<年>/...` |

同じ名前の JSON（分類・要約の結果データ）も同じ場所に保存されます。

### 構成

| リソース（例: rg-azure-updates-agent、東日本） | 役割 |
|---|---|
| `<function-app>` | Function App（Flex Consumption、Linux、Python 3.13） |
| `<storage-account>` | 資料の保存先、Functions の動作用ストレージ（キー認証は無効） |
| `<foundry-account>` | Microsoft Foundry（gpt-5.4-mini） |
| `<function-app>`（Application Insights） | 実行ログ |

認証はすべてマネージド ID です（Foundry User、Storage Blob Data Owner）。キーや接続文字列は保存していません。

### デプロイ

事前に Foundry リソース・プロジェクト・モデルのデプロイ、ストレージアカウント（コンテナー `reports`）を作成しておきます。

```powershell
Copy-Item deploy.config.example.psd1 deploy.config.psd1   # 初回のみ。リソース名などを自分の環境に合わせて編集
.\deploy.ps1             # 初回: リソース作成・権限付与・設定・コードのデプロイ
.\deploy.ps1 -CodeOnly   # 2 回目以降: コードだけ更新
```

### 資料の取り出し方

- Azure ポータル → ストレージアカウント `<storage-account>` → ストレージ ブラウザー → BLOB コンテナー → reports
- または Azure CLI:
  ```powershell
  az storage blob download --account-name <storage-account> -c reports --auth-mode login `
    -n weekly/2026/Azure_Updates_20261207-20261213.pptx -f .\report.pptx
  ```

### 今すぐ作成する（手動実行）

```powershell
$key = az functionapp function keys list -g rg-azure-updates-agent -n <function-app> --function-name run_report --query default -o tsv
Invoke-RestMethod -Method Post "https://<function-app>.azurewebsites.net/api/run?period=last-month&code=$key"
# 期間指定: ...api/run?from=2026-11-01&to=2026-11-15&code=$key
```

### スケジュールの変更

アプリ設定 `WEEKLY_SCHEDULE` / `MONTHLY_SCHEDULE` を変更します（再デプロイ不要）。書式は `秒 分 時 日 月 曜日` で、**UTC** で指定します（日本時間 − 9 時間）。

```powershell
# 例: 週次を毎週月曜 8:00（日本時間）＝ 日曜 23:00 UTC に変更
az functionapp config appsettings set -g rg-azure-updates-agent -n <function-app> --settings "WEEKLY_SCHEDULE=0 0 23 * * 0"
```

### 実行結果の確認

Azure ポータル → Application Insights（<function-app>）→ ログ で次を実行します。

```kusto
traces
| where operation_Name in ("weekly_report", "monthly_report", "run_report")
| project timestamp, operation_Name, message
| order by timestamp desc
```

### 後片付け

使わなくなったときは、リソースグループごと削除すると、すべてのリソースがまとめて削除されます（`az group delete -n rg-azure-updates-agent`）。
