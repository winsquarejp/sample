<# ------------------------------------------------------------
    .NAME
        .\0043_Create-PnP-ListFieldsFromSchemaXml.ps1

    .DESCRIPTION
        0042_Get-PnP-ListFields.ps1 で取得したSchemaXmlを用いて、SharePointリストに、列を作成する
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する

    .PARAMETERS
      $siteUrl     : 対象SPOサイトのURL
      $appId       : クライアントID
      $Tenant      : テナントID
      $Thumbprint  : 証明書の拇印
      $listName    : リスト名
      $columnDatas : 列作成用データ

    .LINK
      Add-PnPFieldFromXml
      https://pnp.github.io/powershell/cmdlets/Add-PnPFieldFromXml.html

    .OUTPUTS
        該当のリストに列を追加
        配下にlogフォルダを作成し、Transcriptログを出力

    .LASTUPDATE
        2024/10/02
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
  # スクリプトファイルフォルダ、ファイル名
  [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
  [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
  # データCSV
  [string]$dataCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + ".csv")),
  # 日付
  [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
  # transcript 保存用フォルダ、ファイル名
  [string]$logFolderPath = [string](Join-Path $scriptParentPath "Log"),
  [string]$ScriptLogFile = [string](Join-Path $logFolderPath ($ScriptFileName + "-Log-" + $dateString + ".log"))
)

#region 出力関数
function Write-White {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message
}

function Write-BackWhite {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Black -BackgroundColor White
}

function Write-Green {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Green
}

function Write-BackGreen {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Black -BackgroundColor Green
}

function Write-Cyan {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Cyan
}

function Write-BackCyan {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Black -BackgroundColor Cyan
}

function Write-Blue {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Blue
}

function Write-BackBlue {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Black -BackgroundColor Blue
}


function Write-Magenta {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [NOTICE]" $Message -ForegroundColor Magenta
}

function Write-BackMagenta {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [NOTICE]" $Message -ForegroundColor Black -BackgroundColor Magenta
}

function Write-Yellow {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Alert]" $Message -ForegroundColor Yellow
}

function Write-BackYellow {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Alert]" $Message -ForegroundColor Black -BackgroundColor Yellow
}

function Write-Red {
  $Message = ""
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Error]" $Message -ForegroundColor Red
}

#endregion

#Region 関数
function Create-ColumnField {

  $columnDatas = Import-Csv -LiteralPath $dataCsvFile -Encoding $Encoding

  foreach ($line in $columnDatas) {

    Write-Green $line.DisplayName "を作成します。"

    Add-PnPFieldFromXml -List $listName -FieldXml $line.SchemaXml -Connection $pnpConnection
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

  Write-Green "SharePoint への認証（Webログイン使用）"
  $pnpConnection = Connect-PnPOnline -Url $siteUrl -UseWebLogin -ReturnConnection

  # Write-Green "SharePoint への認証（証明書使用）"
  # $pnpConnection = Connect-PnPOnline -Url $siteUrl -Tenant $Tenant -ClientId $appId -Thumbprint $Thumbprint -ReturnConnection

  # 列の作成
  Create-ColumnField

}
catch [System.Exception] {
  Write-Red $_.Exception.message.ToString()
}
finally {
  # Transcript 終了
  Stop-Transcript
  Write-BackGreen "処理終了"
}

