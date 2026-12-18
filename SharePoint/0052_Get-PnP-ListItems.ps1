<# ------------------------------------------------------------
    .NAME
        .\0052_Get-PnP-ListItems.ps1

    .DESCRIPTION
        SharePointライブラリのアイテムを取得する
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $appId       : クライアントID
        $Tenant      : テナントID
        $Thumbprint  : 証明書の拇印
        $listName    : 取得対象リスト名

    .LINK
        Get-PnPListItem
        https://pnp.github.io/powershell/cmdlets/Get-PnPListItem.html

    .OUTPUTS
        該当のライブラリのアイテムを取得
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
    # [string]$Thumbprint = "",
    # リスト名
    [string]$listName = "対象のリストの表示名",
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 文字コード
    [string]$Encoding = "default",
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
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

#region 関数

function Get-ListItems {

    Write-Green "データの取得"

    # 出力用配列
    $outputData = @()

    # リストの取得と、アイテムの取得
    $listItems = Get-PnPListItem -List $listName -PageSize 5000 -Connection $pnpConnection

    $number = 1

    foreach ($item in $listItems) {

        Write-White "[" $number " / " $listItems.Count "] ID : " $item.ID " `t Title : " $item.FieldValues.Title
        $number++

        Write-White "アイテムの添付ファイル処理"

        Get-PnPProperty -ClientObject $item -Property AttachmentFiles -Connection $pnpConnection | Out-Null

        $AttachmentFileName = ""
        $AttachmentFileUrl = ""

        foreach ($AttachmentFile in $item.AttachmentFiles) {
            $AttachmentFileName += $AttachmentFile.FileName + ";"
            $AttachmentFileUrl += $AttachmentFile.ServerRelativeUrl + ";"
        }

        $AttachmentFileName = $AttachmentFileName.TrimEnd(";")
        $AttachmentFileUrl = $AttachmentFileUrl.TrimEnd(";")

        Write-White "アイテムの列情報作成"
        # $item.FieldValues.内部名 にアイテムの列情報が格納されている
        $data = [PSCustomObject]@{
            Id                 = $item.ID
            folder             = $item.FileSystemObjectType
            FSObjType          = $item.FieldValues.FSObjType
            FileDirRef         = $item.FieldValues.FileDirRef
            Title              = $item.FieldValues.Title
            Attachments        = $item.FieldValues.Attachments
            AttachmentFileName = $AttachmentFileName
            AttachmentFileUrl  = $AttachmentFileUrl
            Created_UTC        = [DateTime]($item.FieldValues.Created)
            Modified_UTC       = [DateTime]($item.FieldValues.Modified)
            Created_JST        = ([DateTime]($item.FieldValues.Created)).TolocalTime()
            Modified_JST       = ([DateTime]($item.FieldValues.Modified)).TolocalTime()
            authorLookupId     = $item.FieldValues.Author.LookupId
            authorLookupValue  = $item.FieldValues.Author.LookupValue
            authorEmail        = $item.FieldValues.Author.Email
            editorLookupId     = $item.FieldValues.Editor.LookupId
            editorLookupValue  = $item.FieldValues.Editor.LookupValue
            editorEmail        = $item.FieldValues.Editor.Email
        }
        $outputData += $data
    }
    # 配列を、CSV ファイルに出力
    $outputData | Export-Csv -Path $outputCsvFile -NoTypeInformation -Encoding $Encoding
}

#endregion

#region メインルーチン

# エラー処理
$ErrorActionPreference = "Stop"
$DebugPreference = "SilentlyContinue"

# # デバッグ処理
# $DebugPreference = "Continue"
# Write-Debug "Debug Start"
# #ブレークポイントの設定
# $host.EnterNestedPrompt()

# Transcript 用フォルダの確認
if (-not (Test-Path($logFolderPath))) {
    New-Item $logFolderPath -ItemType Directory
}

# 作業フォルダを変更する
Set-Location -LiteralPath $scriptParentPath

# Transcript 開始
Start-Transcript $ScriptLogFile

try {

    # Write-Green "SharePoint への認証（ブラウザログイン使用）"
    # $pnpConnection = Connect-PnPOnline -Url $siteUrl -Interactive -ReturnConnection

    Write-Green "SharePoint への認証（証明書使用）"
    $pnpConnection = Connect-PnPOnline -Url $siteUrl -Tenant $Tenant -ClientId $appId -Thumbprint $Thumbprint -ReturnConnection

    Write-White "リストアイテムの取得"
    Get-ListItems

}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    # Transcript 終了
    Write-BackGreen "処理終了"
    Stop-Transcript
}

#endregion