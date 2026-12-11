<# ------------------------------------------------------------
    .NAME
        .\0211_Get-Classic-Form-WebParts.ps1

    .DESCRIPTION
        SharePoint のクラッシックサイトのリストのフォームに存在するWebパーツの一覧を取得

        サイトコレクション管理者権限以上

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $listName    : リスト名

    .OUTPUTS
        スクリプトと同一フォルダ内にCSV出力：0211_Get-Classic-From-WebParts-result-yyyymmdd-hhmmss.csv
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
    # 出力ファイル名(フォーム)
    [string]$resultFormCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-result-" + $dateString + ".csv")),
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

function Get-ListForm {
    # 一時保管用の配列
    $Datas = @()

    Write-Green "list: " $ListName

    $list = $Context.Web.Lists.GetByTitle($ListName)
    $Forms = $list.Forms
    $Context.Load($list)
    $Context.Load($Forms)
    $Context.ExecuteQuery()

    foreach ($Form in $Forms) {

        Write-Cyan "Form ServerRelativeUrl: " $Form.ServerRelativeUrl

        $file = $Context.Web.GetFileByServerRelativeUrl($Form.ServerRelativeUrl)
        $Context.Load($file)
        $Context.ExecuteQuery()

        $WebPartManager = $file.GetLimitedWebPartManager([System.Web.UI.WebControls.WebParts.PersonalizationScope]::Shared)

        $webParts = $WebPartManager.WebParts
        $Context.Load($webParts)
        $Context.ExecuteQuery()

        # Web Parts
        foreach ($WebPartParent in $webParts) {
            $WebPart = $WebPartParent.WebPart
            $Properties = $WebPartParent.WebPart.Properties
            $Context.Load($WebPart)
            $Context.Load($Properties)
            $Context.ExecuteQuery()

            # Web Part のプロパティを取得
            foreach ($FieldValue in $Properties.FieldValues) {

                Write-White "WebPart Title: " $FieldValue.Title

                # カスタムオブジェクトの作成
                $outputData = [PSCustomObject]@{
                    FormID                = $Form.id
                    FormServerRelativeUrl = $Form.ServerRelativeUrl
                    FieldTitle            = $FieldValue.Title
                    FieldHidden           = $FieldValue.Hidden
                    FieldDescription      = $FieldValue.Description
                    # FieldChromeType       = $FieldValue.ChromeType
                    FieldContent          = $FieldValue.Content
                }
                $Datas += $outputData
            }
        }
    }
    # 配列を、CSV ファイルに出力
    $Datas | Export-Csv -Path $resultFormCsvFile -NoTypeInformation -Encoding $Encoding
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

    # # Formのページに配置されているWebパーツ一覧
    Get-ListForm

}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Stop-Transcript
}
