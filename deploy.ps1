<#
.SYNOPSIS
  Azure アップデート レポート作成エージェントを Azure Functions にデプロイする。

.DESCRIPTION
  次の順で処理します（2 回目以降の実行では、作成済みのリソースはそのまま使い、設定とコードだけを更新します）。
    1. Function App を作成（Flex Consumption プラン、Linux、Python）
       ※ Application Insights も自動で作成されます
    2. Function App のマネージド ID に権限を付与
         - Foundry User                 … Foundry のモデルを呼び出すため
         - Storage Blob Data Owner      … 資料の保存と、Functions 自身の動作（タイマーの記録など）のため
    3. アプリ設定（接続先・スケジュール）を登録し、ストレージへの接続をキーなし（マネージド ID）に切り替える
    4. コードを zip にまとめてアップロード（依存パッケージは Azure 上でインストール ＝ リモートビルド）
    5. ストレージアカウントのキーによるアクセスを無効化（キーが漏れても使えない状態にする）

  前提: az login 済みであること。リソースグループ、Foundry、ストレージアカウントは作成済みであること。

.EXAMPLE
  Copy-Item deploy.config.example.psd1 deploy.config.psd1   # 初回のみ。値を自分の環境に合わせて編集
  .\deploy.ps1                 # 作成とデプロイ
  .\deploy.ps1 -CodeOnly       # コードだけ更新（2 回目以降）
#>

param(
    [string]$ConfigFile = (Join-Path $PSScriptRoot "deploy.config.psd1"),   # 環境ごとの設定ファイル
    [switch]$CodeOnly                                                         # 指定すると手順 4（コードの更新）だけを行う
)

# ------------------------------------------------------------------ 設定の読み込み
# リソース名などの環境固有の値は、リポジトリに含めない設定ファイル（deploy.config.psd1）に書きます。
# 初回は deploy.config.example.psd1 をコピーして、値を書き換えてください。
#   Copy-Item deploy.config.example.psd1 deploy.config.psd1
if (-not (Test-Path $ConfigFile)) {
    throw "設定ファイルがありません: $ConfigFile （deploy.config.example.psd1 をコピーして作成してください）"
}
# Import-PowerShellDataFile: 「@{ キー = 値 }」形式のファイルを、安全に辞書（ハッシュテーブル）として読み込む
$config = Import-PowerShellDataFile $ConfigFile
$ResourceGroup   = $config.ResourceGroup
$Location        = $config.Location
$FunctionApp     = $config.FunctionApp
$StorageAccount  = $config.StorageAccount
$FoundryAccount  = $config.FoundryAccount
$FoundryEndpoint = "https://$($config.FoundryAccount).services.ai.azure.com/api/projects/$($config.FoundryProject)"
$FoundryModel    = $config.FoundryModel
$WeeklySchedule  = $config.WeeklySchedule
$MonthlySchedule = $config.MonthlySchedule

# PowerShell 5.1 では、az のような外部コマンドが失敗しても処理が止まらないため、
# 終了コード（$LASTEXITCODE）を確認して、失敗したら止めるための小さな関数を用意します。
function Invoke-Az {
    # 「$args」は、この関数に渡された引数をすべて受け取る自動変数です
    $output = & az @args
    if ($LASTEXITCODE -ne 0) { throw "az コマンドが失敗しました: az $($args -join ' ')" }
    return $output
}

$ErrorActionPreference = "Stop"
# スクリプトが置かれているフォルダ（プロジェクトのルート）
$ProjectRoot = $PSScriptRoot

if (-not $CodeOnly) {
    # ------------------------------------------------------------------ 0. リソースプロバイダーの登録
    # サブスクリプションで初めて使う種類のサービスは、「リソースプロバイダー」の登録が必要です（一度だけ）。
    #   Microsoft.Web                   … Function App
    #   Microsoft.Insights / OperationalInsights … Application Insights とログの保存先
    foreach ($ns in "Microsoft.Web", "Microsoft.Insights", "Microsoft.OperationalInsights") {
        $state = Invoke-Az provider show -n $ns --query registrationState -o tsv
        if ($state -ne "Registered") {
            Write-Host "0. リソースプロバイダー $ns を登録しています…" -ForegroundColor Cyan
            Invoke-Az provider register --namespace $ns --wait -o none
        }
    }

    # ------------------------------------------------------------------ 1. Function App の作成
    # 既にあるかどうかを確認（無ければ作成）。
    # 「show」は見つからないとエラーを出すため、一覧から名前で探す方法にしている（見つからなくても空が返るだけ）。
    $exists = Invoke-Az functionapp list -g $ResourceGroup --query "[?name=='$FunctionApp'].name" -o tsv
    if (-not $exists) {
        Write-Host "1. Function App を作成しています…" -ForegroundColor Cyan
        Invoke-Az functionapp create `
            -g $ResourceGroup -n $FunctionApp `
            --storage-account $StorageAccount `
            --flexconsumption-location $Location `
            --runtime python --runtime-version 3.13 `
            --instance-memory 2048 `
            --maximum-instance-count 10 `
            --assign-identity "[system]" `
            --deployment-storage-auth-type SystemAssignedIdentity `
            --https-only true `
            --query "{name:name,state:state}" -o json | Out-Host
    } else {
        Write-Host "1. Function App は作成済みです: $FunctionApp" -ForegroundColor Cyan
    }

    # ------------------------------------------------------------------ 2. 権限の付与
    Write-Host "2. マネージド ID に権限を付与しています…" -ForegroundColor Cyan
    # マネージド ID の「プリンシパル ID」（Entra ID 上でこのアプリを表す ID）
    $principalId = Invoke-Az functionapp identity show -g $ResourceGroup -n $FunctionApp --query principalId -o tsv
    $storageId   = Invoke-Az storage account show -g $ResourceGroup -n $StorageAccount --query id -o tsv
    $foundryId   = Invoke-Az cognitiveservices account show -g $ResourceGroup -n $FoundryAccount --query id -o tsv

    # 付与するロールと範囲（スコープ）の組み合わせ
    $assignments = @(
        @{ Role = "Storage Blob Data Owner"; Scope = $storageId },
        @{ Role = "Foundry User";            Scope = $foundryId }
    )
    foreach ($a in $assignments) {
        # 既に付与済みなら何もしない（同じロールを 2 回付与しようとするとエラーになるため）
        $already = az role assignment list --assignee $principalId --role $a.Role --scope $a.Scope --query "[].id" -o tsv
        if ($already) {
            Write-Host "   付与済み: $($a.Role)"
        } else {
            Invoke-Az role assignment create --assignee-object-id $principalId --assignee-principal-type ServicePrincipal `
                --role $a.Role --scope $a.Scope -o none
            Write-Host "   付与しました: $($a.Role)"
        }
    }

    # ------------------------------------------------------------------ 3. アプリ設定
    Write-Host "3. アプリ設定を登録しています…" -ForegroundColor Cyan
    # AzureWebJobsStorage__accountName を設定すると、Functions はキーではなくマネージド ID でストレージに接続する。
    # 作成時に自動で入るキー付きの接続文字列（AzureWebJobsStorage）は、この後で削除する。
    Invoke-Az functionapp config appsettings set -g $ResourceGroup -n $FunctionApp -o none --settings `
        "AzureWebJobsStorage__accountName=$StorageAccount" `
        "FOUNDRY_PROJECT_ENDPOINT=$FoundryEndpoint" `
        "FOUNDRY_MODEL=$FoundryModel" `
        "REPORT_STORAGE_ACCOUNT_URL=https://$StorageAccount.blob.core.windows.net" `
        "REPORT_CONTAINER=reports" `
        "WEEKLY_SCHEDULE=$WeeklySchedule" `
        "MONTHLY_SCHEDULE=$MonthlySchedule"
    Invoke-Az functionapp config appsettings delete -g $ResourceGroup -n $FunctionApp --setting-names AzureWebJobsStorage -o none
}

# ------------------------------------------------------------------ 4. コードのデプロイ
Write-Host "4. コードをデプロイしています（Azure 上で依存パッケージをインストールするため数分かかります）…" -ForegroundColor Cyan
$zip = Join-Path $env:TEMP "azure-updates-agent.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
# zip の作成には Windows 標準の tar.exe を使う。
# （PowerShell 5.1 の Compress-Archive は、zip 内の区切り文字が「\」になり、Linux 上で正しく展開されないため）
Push-Location $ProjectRoot
try {
    tar.exe -a -c -f $zip --exclude "__pycache__" function_app.py host.json requirements.txt azure_updates_agent config
    if ($LASTEXITCODE -ne 0) { throw "zip の作成に失敗しました" }
} finally {
    Pop-Location
}
Invoke-Az functionapp deployment source config-zip -g $ResourceGroup -n $FunctionApp --src $zip --build-remote true -o none

if (-not $CodeOnly) {
    # ------------------------------------------------------------------ 5. ストレージのキー認証を無効化
    Write-Host "5. ストレージアカウントのキーによるアクセスを無効化しています…" -ForegroundColor Cyan
    Invoke-Az storage account update -g $ResourceGroup -n $StorageAccount --allow-shared-key-access false -o none
}

# ------------------------------------------------------------------ 確認
Write-Host "デプロイが完了しました。登録された関数:" -ForegroundColor Green
Invoke-Az functionapp function list -g $ResourceGroup -n $FunctionApp --query "[].name" -o tsv | Out-Host
