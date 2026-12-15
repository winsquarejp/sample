<# ------------------------------------------------------------
    .NAME
        .\0062_Get-PnP-LibraryItems.ps1

    .DESCRIPTION
        SharePointライブラリからアイテムを取得する
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する


    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $appId       : クライアントID
        $Tenant      : テナントID
        $Thumbprint  : 証明書の拇印
        $libraryName : 対象ライブラリ

    .LINK
        Get-PnPListItem
        https://pnp.github.io/powershell/cmdlets/Get-PnPListItem.html

    .OUTPUTS
        該当のライブラリからアイテムを取得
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
    [string]$libraryName = "対象のライブラリの表示名",
    # バッチ処理の待機件数
    [int] $batchCount = 100,
    # バッチ処理後のスロットリング対策の待機時間 (sec)
    [int] $sleepTimeSecond = 10,
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # アイテム作成用CSVファイル
    [string]$dataCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + ".csv")),
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 文字コード
    [string]$Encoding = "default",
    # 出力ファイル名
    [string]$outputCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-result-" + $dateString + ".csv")),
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
function Get-LibraryItems {

    Write-Green "データの取得"

    $outputData = @()

    # リストの取得と、アイテムの取得
    $libraryItems = Get-PnPListItem -List $libraryName -PageSize 5000 -Connection $pnpConnection

    $number = 1

    foreach ($item in $libraryItems) {

        # ハッシュ文字列
        $HashString = ""

        Write-White "[" $number " / " $libraryItems.Count "] ID : " $item.ID " `t Title : " $item.FieldValues.FileLeafRef
        $number++

        #region ファイルハッシュ値の取得
        if ($item.FieldValues.FSObjType -eq 0) {
            Write-Cyan "ファイルハッシュ値計算開始"
            $stream = Get-PnPFile -Url $item.FieldValues.FileRef -AsMemoryStream -Connection $pnpConnection

            $sha256 = [System.Security.Cryptography.SHA256Managed]::Create()
            $hash = $sha256.ComputeHash($stream)
            $stream.Close()
            $sha256.Dispose()

            foreach ($HashByte in $hash) {
                $HashString += $HashByte.ToString("x2")
            }
            Write-Cyan "ファイルハッシュ値計算完了"
        }
        else {
            Write-Cyan "フォルダのためファイルハッシュ計算をしない"
        }
        #endregion

        # カスタムオブジェクトの作成
        # $item.FieldValues.内部名 にアイテムの列情報が格納されている
        $data = [PSCustomObject]@{
            ID                = $item.ID
            folder            = $item.FileSystemObjectType
            FSObjType         = $item.FieldValues.FSObjType
            FileLeafRef       = $item.FieldValues.FileLeafRef
            FileRef           = $item.FieldValues.FileRef
            FileDirRef        = $item.FieldValues.FileDirRef
            FileHash          = $HashString
            FileSize          = $item.FieldValues.SMTotalFileStreamSize
            Extension         = $item.FieldValues.File_x0020_Type
            Created_UTC       = [DateTime]($item.FieldValues.Created)
            Modified_UTC      = [DateTime]($item.FieldValues.Modified)
            Created_JST       = ([DateTime]($item.FieldValues.Created)).TolocalTime()
            Modified_JST      = ([DateTime]($item.FieldValues.Modified)).TolocalTime()
            authorLookupId    = $item.FieldValues.Author.LookupId
            authorLookupValue = $item.FieldValues.Author.LookupValue
            authorEmail       = $item.FieldValues.Author.Email
            editorLookupId    = $item.FieldValues.Editor.LookupId
            editorLookupValue = $item.FieldValues.Editor.LookupValue
            editorEmail       = $item.FieldValues.Editor.Email
        }
        $outputData += $data
    }
    # 配列を、CSV ファイルに出力
    $outputData | Export-Csv -Path $outputCsvFile -NoTypeInformation -Encoding $Encoding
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

    # ライブラリアイテムの追加
    Get-LibraryItems

}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Write-BackGreen "処理終了"
    Stop-Transcript
}
