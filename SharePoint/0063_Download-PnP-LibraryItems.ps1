<# ------------------------------------------------------------
    .NAME
        .\0063_Download-PnP-LibraryItems.ps1

    .DESCRIPTION
        SharePointライブラリのアイテムを、スクリプトと同一フォルダ配下にフォルダを作成しダウンロードする
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $appId       : クライアントID
        $Tenant      : テナントID
        $Thumbprint  : 証明書の拇印
        $libraryName : ダウンロード元ライブラリ

    .LINK
        Get-PnPFile
        https://pnp.github.io/powershell/cmdlets/Get-PnPFile.html

    .OUTPUTS
        該当のライブラリのアイテムをダウンロード
        配下にlogフォルダを作成し、Transcriptログを出力

    .LASTUPDATE
        2023/09/11
------------------------------------------------------------ #>
param(
    # 対象サイト
    [string]$siteUrl = "https://tenant.sharepoint.com/sites/siteName",
    # # クライアントID
    # [string]$appId = "",
    # # テナントID
    # [string]$Tenant = "",
    # # 証明書の拇印
    # [string]$Thumbprint = ""
    # 対象ライブラリ名
    [string]$libraryName = "対象のライブラリの表示名",
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # アイテム作成用CSVファイル
    [string]$dataCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + ".csv")),
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 文字コード
    $Encoding = "default",
    # transcript 保存用フォルダ、ファイル名
    [string]$logFolderPath = [string](Join-Path $scriptParentPath "Log"),
    [string]$ScriptLogFile = [string](Join-Path $logFolderPath ($ScriptFileName + "-Log-" + $dateString + ".log")),
    # ダウンロード先フォルダ
    [string]$downloadFolderPath = [string](Join-Path $scriptParentPath "download")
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

#region 関数
function Download-Files {

    Write-Magenta "大量のアイテムがあるライブラリ・リストの場合、時間がかかります。"

    $number = 1

    # ダウンロード用フォルダの確認
    if (-not (Test-Path($downloadFolderPath))) {
        New-Item $downloadFolderPath -ItemType Directory
    }

    # ライブラリのアイテムを取得
    $libraryItems = Get-PnPListItem -List $libraryName -Connection $pnpConnection -PageSize 5000 |
    Where-Object { $_.FileSystemObjectType -eq "File" }

    foreach ($item in $libraryItems) {

        Write-Cyan "ダウンロード : [" $number "  / " $libraryItems.Count "] ファイル名 : " $item.FieldValues.FileLeafRef
        $number++

        Write-White "ダウンロードパス作成"
        # ライブラリ名までのインデックス
        $index = ($item.FieldValues.FileRef).IndexOf($libraryName)
        # ライブラリ以降のパスを抜き出し
        $fileFullPath = $($item.FieldValues.FileRef).Substring($index + $libraryName.Length)
        # ダウンロード先のパス
        $filePath = [string](Split-Path -Parent $fileFullPath)
        # ダウンロード先のパス
        $downloadPath = [string](Join-Path $downloadFolderPath $filePath)
        # 存在確認
        if (-not (Test-Path($downloadPath))) {
            New-Item $downloadPath -ItemType Directory
        }

        Write-Magenta "ファイルのダウンロード中..."
        Get-PnPFile -Url $item.FieldValues.FileRef -Path $downloadPath -FileName $item.FieldValues.FileLeafRef -AsFile -Force -Connection $pnpConnection
        Write-BackMagenta "ファイルのダウンロード完了"
    }
}
#endregion

# エラー処理
$ErrorActionPreference = "Stop"
$DebugPreference = "SilentlyContinue"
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
    # Write-Green "SharePoint への認証（ブラウザログイン使用）"
    # $pnpConnection = Connect-PnPOnline -Url $siteUrl -Interactive -ReturnConnection

    Write-Green "SharePoint への認証（証明書使用）"
    $pnpConnection = Connect-PnPOnline -Url $siteUrl -Tenant $Tenant -ClientId $appId -Thumbprint $Thumbprint -ReturnConnection

    Write-white "ファイルのダウンロード処理"
    Download-Files

}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Write-BackGreen "処理終了"
    Stop-Transcript
}
