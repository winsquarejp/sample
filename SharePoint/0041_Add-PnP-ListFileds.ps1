<# ------------------------------------------------------------
    .NAME
        .\Add-PnP-ListFiled.ps1

    .DESCRIPTION
        SharePointリストに、列を作成する
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する

        APIのアクセス許可 ： Sites.FullControl.All

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $appId       : クライアントID
        $Tenant      : テナントID
        $Thumbprint  : 証明書の拇印
        $listName    : リスト名
        $columnDatas : 列作成用データ

    .LINK
      Add-PnPField
      https://pnp.github.io/powershell/cmdlets/Add-PnPField.html
      FieldType Enum
      https://learn.microsoft.com/ja-jp/dotnet/api/microsoft.sharepoint.client.fieldtype?view=sharepoint-csom

    .OUTPUTS
        該当のリストに列を追加
        配下にlogフォルダを作成し、Transcriptログを出力

    .LASTUPDATE
        2026/11/02
------------------------------------------------------------ #>

param(
  # 対象サイト
  [string]$siteUrl = "https://tenant.sharepoint.com/sites/siteName",
  # # クライアントID
  # [string]$appId = "",
  # # テナントID
  # [string]$Tenant = "",
  # # 証明書の拇印
  # [string]$Thumbprint = "",
  # リスト名
  [string]$listName = "対象のリストの表示名",
  # 列を作成するためのサンプルデータ
  ## 以下は作成しない
  ## 参照 (このサイトにある既存の情報)
  ## 集計値 (他の列を基にした計算結果)
  ## タスクの結果
  ## 外部データ
  ## 管理されたメタデータ
  $columnDatas = @(
    [PSCustomObject]@{
      Type         = "Text"              # 列の種類 
      DisplayName  = "1行サンプル"         # 表示名
      InternalName = "singleLineSample"  # 内部名 Max 32 文字
      Required     = $false              # $true：必須列
    },
    [PSCustomObject]@{
      Type         = "Note"
      DisplayName  = "複数行サンプル"
      InternalName = "MultiLineSample"
      Required     = $false
    },
    [PSCustomObject]@{
      Type         = "Choice"
      DisplayName  = "選択肢サンプル"
      InternalName = "ChoiceSample"
      Values       = "Choice-A;Choice-B"
      Required     = $false
    },
    [PSCustomObject]@{
      Type         = "Number"
      DisplayName  = "数値サンプル"
      InternalName = "NumberSample"
      Required     = $false
    },
    [PSCustomObject]@{
      Type         = "Currency"
      DisplayName  = "通貨サンプル"
      InternalName = "CurrencySample"
      Required     = $false
    },
    [PSCustomObject]@{
      Type         = "DateTime"
      DisplayName  = "日付サンプル"
      InternalName = "DateTimeSample"
      Required     = $false
    },
    [PSCustomObject]@{
      Type         = "Boolean"
      DisplayName  = "はい・いいえサンプル"
      InternalName = "BooleanSample"
      Required     = $false
    },
    [PSCustomObject]@{
      Type         = "User"
      DisplayName  = "ユーザー・グループサンプル"
      InternalName = "UserSample"
      Required     = $false
    },
    [PSCustomObject]@{
      Type         = "URL"
      DisplayName  = "ハイパーリンクまたは画像サンプル"
      InternalName = "UrlSample"
      Required     = $false
    },
    [PSCustomObject]@{
      Type         = "Thumbnail"
      DisplayName  = "イメージサンプル"
      InternalName = "ThumbnailSample"
      Required     = $false
    }
  ),
  # スクリプトファイルフォルダ、ファイル名
  [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
  [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
  # 日付
  [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
  # transcript 保存用フォルダ、ファイル名
  [string]$logFolderPath = [string](Join-Path $scriptParentPath "Log"),
  [string]$ScriptLogFile = [string](Join-Path $logFolderPath ($ScriptFileName + "-Log-" + $dateString + ".log"))
)

#region 出力関数
function Write-Green {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Green
}

function Write-Magenta {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Magenta
}

function Write-Yellow {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Yellow
}
function Write-Cyan {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Cyan
}

function Write-Blue {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Blue
}

function Write-Red {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Error]" $Message -ForegroundColor Red
}

function Write-White {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message
}
#endRegion

#Region 関数
function New-ColumnField {

  foreach ($line in $columnDatas) {

    Write-Green $line.DisplayName "を作成します。"

    switch ($line.Type) {
      "Choice" {
        # 選択肢列
        Write-White $line.Type " として作成します。"
        $objChoices = ($line.Values).Split(";")
        if ($line.Required) {
          Write-White "必須列として作成します。" # -Required オプション付与
          Add-PnPField -List $listName -DisplayName $line.DisplayName -InternalName $line.InternalName -Type $line.Type -Choices $objChoices -AddToDefaultView -Required -Connection $pnpConnection
        }
        else {
          Write-White "必須列ではありません。"
          Add-PnPField -List $listName -DisplayName $line.DisplayName -InternalName $line.InternalName -Type $line.Type -Choices $objChoices -AddToDefaultView -Connection $pnpConnection
        }
      }
      Default {
        # 選択肢列以外
        Write-White $line.Type " として作成します。"
        if ($line.Required) {
          Write-White "必須列として作成します。" # -Required オプション付与
          Add-PnPField -List $listName -DisplayName $line.DisplayName -InternalName $line.InternalName -Type $line.Type -AddToDefaultView -Required -Connection $pnpConnection
        }
        else {
          Write-White "必須列ではありません。"
          Add-PnPField -List $listName -DisplayName $line.DisplayName -InternalName $line.InternalName -Type $line.Type -AddToDefaultView -Connection $pnpConnection
        }
      }
    }
  }
}
#endregion 関数

# Transcript 開始
Start-Transcript $ScriptLogFile

# エラー処理
$ErrorActionPreference = "Stop"
$DebugPreference = "SilentlyContinue"

# Path 変更
Write-White "実行フォルダ変更"
Set-Location -LiteralPath $scriptParentPath

# ログファイルフォルダの確認
if (-not (Test-Path($logFolderPath))) {
  Write-White "ログフォルダを作成します。"
  New-Item $logFolderPath -ItemType Directory
}

try {

  Write-Green "SharePoint への認証（ブラウザログイン使用）"
  $pnpConnection = Connect-PnPOnline -Url $siteUrl -Interactive -ReturnConnection

  # Write-Green "SharePoint への認証（証明書使用）"
  # $pnpConnection = Connect-PnPOnline -Url $siteUrl -Tenant $Tenant -ClientId $appId -Thumbprint $Thumbprint -ReturnConnection

  # 列の作成
  New-ColumnField
}
catch [System.Exception] {
  Write-Red $_.Exception.message.ToString()
}
finally {
  # Transcript 終了
  Stop-Transcript
}

