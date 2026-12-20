# deploy.ps1 の設定ファイル（ひな形）
# このファイルを deploy.config.psd1 という名前でコピーし、自分の環境に合わせて値を書き換えてください。
# deploy.config.psd1 は .gitignore の対象です（リソース名などを公開しないため）。
@{
    ResourceGroup   = "rg-azure-updates-agent"
    Location        = "japaneast"
    FunctionApp     = "func-azupdates-<任意の文字列>"      # Function App 名（全世界で一意）
    StorageAccount  = "stazupdates<任意の文字列>"          # ストレージアカウント名（英小文字と数字、3〜24 文字、全世界で一意）
    FoundryAccount  = "aif-azupdates-<任意の文字列>"       # Foundry リソース名
    FoundryProject  = "azure-updates-agent"                # Foundry プロジェクト名
    FoundryModel    = "gpt-5.4-mini"                       # モデルのデプロイ名
    WeeklySchedule  = "0 0 0 * * 1"                        # 毎週月曜 0:00 UTC ＝ 日本時間 月曜 9:00
    MonthlySchedule = "0 0 0 1 * *"                        # 毎月 1 日 0:00 UTC ＝ 日本時間 1 日 9:00
}
