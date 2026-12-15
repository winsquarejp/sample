<# ------------------------------------------------------------
    .NAME
        .\0051_Add-PnP-ListItems.ps1

    .DESCRIPTION
        SharePointライブラリのアイテムを追加する
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $appId       : クライアントID
        $Tenant      : テナントID
        $Thumbprint  : 証明書の拇印
        $listName    : 追加対象リスト名

    .INPUTS
        CSVファイルから読み込んだアイテム情報
        CSVには、設定したい列の設定値を指定する
        列のタイトルは、列の内部名と合わせると、スクリプトが書きやすい

    .LINK
        Add-PnPListItem
        https://pnp.github.io/powershell/cmdlets/Add-PnPListItem.html

    .OUTPUTS
        該当のライブラリのアイテムを追加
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
    # バッチ処理の待機件数
    [int]$batchCount = 100,
    # バッチ処理後のスロットリング対策の待機時間 (sec)
    [int]$sleepTimeSecond = 5,
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # アイテム作成用CSVファイル
    [string]$dataCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + ".csv")),
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 文字コード
    [string]$Encoding = "default",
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
function Add-ListItems {

    # CSVからデータの取得
    $csvDatas = import-csv -LiteralPath $dataCsvFile -Encoding $Encoding

    $batch = New-PnPBatch -Connection $pnpConnection
    $number = 1

    # CSVから取得する場合
    foreach ($csvLine in $csvDatas) {

        #region データ処理のサンプル
        # # 個人 or グループ    メールアドレスを指定
        # # ルックアップ        参照先のアイテムID
        # # 選択肢             配列
        # # 管理されたメタデータ メタデータのGUIDを指定する

        # # 日付と時刻
        # # UTCでの指定
        # $utcTime =$ null
        # if($null -ne 元データ){
        #     $utcTime = (Get-Date $元データ -Format "yyyy-MM-dd HH:mm:ss").ToUniversalTime()
        # }

        # # ハイパーリンク
        # $link = New-Object Microsoft.SharePoint.Client.FieldUrlValue
        # $link.Url = "https://www.example.com"
        # $link.Description = "タイトル"
        #endregion

        Write-White "[" $number " / " $csvDatas.Count "] Title : " $csvLine.Title "のアイテムを追加"
        $number++

        $Values = @{
            Title = $csvLine.Title
        }

        # アイテムを追加する
        Add-PnPListItem -list $ListName -Values $values -Batch $batch -Connection $pnpConnection

        if ($batch.Executed -eq $false -and $batch.RequestCount -gt $batchCount) {
            Write-Cyan "バッチ処理開始"
            Invoke-PnPBatch -Batch $batch -Connection $pnpConnection
            Write-Cyan "Sleep " $sleepTimeSecond " Sec"
            Start-Sleep -Seconds $sleepTimeSecond
            $batch = New-PnPBatch -Connection $pnpConnection
        }

    }

    if ($batch.Executed -eq $false -and $batch.RequestCount -gt 0) {
        Write-Cyan "最終バッチ処理開始"
        Invoke-PnPBatch -Batch $batch -Connection $pnpConnection
        Write-Cyan "batch.Executed : " $batch.Executed
    }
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

    # Write-Green "SharePoint への認証（ブラウザログイン使用）"
    # $pnpConnection = Connect-PnPOnline -Url $siteUrl -Interactive -ReturnConnection

    Write-Green "SharePoint への認証（証明書使用）"
    $pnpConnection = Connect-PnPOnline -Url $siteUrl -Tenant $Tenant -ClientId $appId -Thumbprint $Thumbprint -ReturnConnection

    # リストアイテムの追加
    Add-ListItems

}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Write-BackGreen "処理終了"
    Stop-Transcript
}
