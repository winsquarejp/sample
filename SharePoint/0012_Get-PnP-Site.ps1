<# ------------------------------------------------------------
    .NAME
        .\Get-PnP-Site.ps1

    .DESCRIPTION
        SharePoint サイトの情報を取得する
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する

        APIのアクセス許可 ： Sites.FullControl.All

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $appId       : クライアントID
        $Tenant      : テナントID
        $Thumbprint  : 証明書の拇印

    .LINK

    .OUTPUTS
        スクリプトと同一フォルダ内に、Get-PnP-Site-result-yyyymmdd-hhmmss.csv を出力
        配下にlogフォルダを作成し、Transcriptログを出力

    .LASTUPDATE
        2024/07/02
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
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # 出力ファイルのエンコード
    $Encoding = "default",
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 出力ファイル名
    [string]$outputCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-result-" + $dateString + ".csv")),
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
function Get-AllWebs {

    # サイトの情報
    $allWebs = @()

    # 出力用情報
    $Output = @()

    Write-White "ルートサイト情報取得"
    $allWebs += Get-PnPWeb -Connection $pnpConnection
    Write-White "サブサイト情報取得"
    $allWebs += Get-PnPSubWeb -Recurse -Connection $pnpConnection

    foreach ($web in $allWebs) {
        Write-White $web.Title " 情報出力"

        $data = [PSCustomObject]@{
            Id                  = $web.Id
            Title               = $web.Title
            WebTemplate         = $web.WebTemplate
            Description         = $web.Description
            Url                 = $web.Url
            ServerRelativeUrl   = $web.ServerRelativeUrl
            Created             = $web.Created
            Language            = $web.Language
            LastItemModifiedDat = $web.LastItemModifiedDate
            LastItemUserModifie = $web.LastItemUserModifiedDate
        }
        $output += $data
    }

    Write-White "CSV出力"
    $output | export-csv -Path $outputCsvFile -NoTypeInformation -Encoding $Encoding
}
#endRegion

# エラー処理
$ErrorActionPreference = "Stop"
$DebugPreference = "SilentlyContinue"       # デバッグ処理
# $DebugPreference = "Continue"             # デバッグ処理
# Write-Debug "Debug Start"

# # #ブレークポイントの設定
# # $host.EnterNestedPrompt()

# Path 変更
Set-Location -LiteralPath $scriptParentPath

# Transcript 用フォルダの確認
if (-not (Test-Path($logFolderPath))) {
    New-Item $logFolderPath -ItemType Directory
}

Start-Transcript $ScriptLogFile

try {

    Write-Green "SharePoint への認証（ブラウザログイン使用）"
    $pnpConnection = Connect-PnPOnline -Url $siteUrl -Interactive -ReturnConnection

    # Write-Green "SharePoint への認証（証明書使用）"
    # $pnpConnection = Connect-PnPOnline -Url $siteUrl -Tenant $Tenant -ClientId $appId -Thumbprint $Thumbprint -ReturnConnection

    Get-AllWebs
}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Stop-Transcript
}
