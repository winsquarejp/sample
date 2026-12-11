<# ------------------------------------------------------------
    .NAME
        .\0211_Get-Classic-View-WebParts.ps1

    .DESCRIPTION
        SharePoint のクラッシックサイトのリストのビューに存在するWebパーツの一覧を取得

        サイトコレクション管理者権限以上

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $listName    : リスト名

    .OUTPUTS
        スクリプトと同一フォルダ内にCSV出力：0211_Get-Classic-View-WebParts-result-yyyymmdd-hhmmss.csv
        配下にlogフォルダを作成し、Transcriptログを出力

    .LASTUPDATE
        2024/07/02
------------------------------------------------------------ #>
param(
    # 対象サイト
    [string]$siteUrl = "https://tenantName.sharepoint.com/sites/siteName/",
    # リスト名
    [string]$listName = "対象のリストの表示名",
    # 文字コード
    [string]$Encoding = "default",
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 出力ファイル名(ビュー)
    [string]$resultViewCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-result-" + $dateString + ".csv")),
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

#region 関数
function Get-ListView {

    # 一時保管用の配列
    $Datas = @()

    Write-Green "Getting list views for list: " $ListName

    $list = $Context.Web.Lists.GetByTitle($ListName)
    $Views = $list.Views
    $Context.Load($list)
    $Context.Load($Views)
    $Context.ExecuteQuery()

    foreach ($View in $Views) {

        Write-Cyan "View Title: " $View.Title

        $file = $Context.Web.GetFileByServerRelativeUrl($View.ServerRelativeUrl)
        $Context.Load($file)
        $Context.ExecuteQuery()

        $WebPartManager = $file.GetLimitedWebPartManager([System.Web.UI.WebControls.WebParts.PersonalizationScope]::Shared)

        $webParts = $WebPartManager.WebParts
        $Context.Load($webParts)
        $Context.ExecuteQuery()

        foreach ($WebPartParent in $webParts) {
            $WebPart = $WebPartParent.WebPart
            $Properties = $WebPartParent.WebPart.Properties
            $Context.Load($WebPart)
            $Context.Load($Properties)
            $Context.ExecuteQuery()

            foreach ($FieldValue in $Properties.FieldValues) {

                Write-White "Title: " $FieldValue.Title

                # カスタムオブジェクトの作成
                $outputData = [PSCustomObject]@{
                    ViewID                = $View.id
                    ViewTitle             = $View.Title
                    ViewServerRelativeUrl = $View.ServerRelativeUrl
                    FieldTitle            = $FieldValue.Title
                    FieldDescription      = $FieldValue.Description
                    FieldChromeType       = $FieldValue.ChromeType
                }

                $Datas += $outputData

            }
        }
    }
    # 配列を、CSV ファイルに出力
    $Datas | Export-Csv -Path $resultViewCsvFile -NoTypeInformation -Encoding $Encoding
}

#endRegion

# エラー処理
$ErrorActionPreference = "Stop"

# # デバッグ処理
# $DebugPreference = "Continue"
# Write-Debug "Debug"

# #ブレークポイントの設定
# $host.EnterNestedPrompt()

$DebugPreference = "SilentlyContinue"

# Path 変更
Set-Location -LiteralPath $scriptParentPath

# Transcript 用フォルダの確認
if (-not (Test-Path($logFolderPath))) {
    New-Item $logFolderPath -ItemType Directory
}

Start-Transcript $ScriptLogFile

try {
    $pnpConnection = Connect-PnPOnline -Url $siteUrl -Interactive -ReturnConnection

    $Context = Get-PnPContext -Connection $pnpConnection

    # Viewのページに配置されているWebパーツ一覧
    Get-ListView

}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Stop-Transcript
}
