<# ------------------------------------------------------------
    .NAME
        .\Get-PnP-ListFields.ps1

    .DESCRIPTION
        SharePointリストの列情報を取得する
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する

        APIのアクセス許可 ： Sites.FullControl.All

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $appId       : クライアントID
        $Tenant      : テナントID
        $Thumbprint  : 証明書の拇印
        $listName    : リスト名

    .LINK
        Get-PnPField
        https://pnp.github.io/powershell/cmdlets/Get-PnPField.html
        FieldType Enum
        https://learn.microsoft.com/ja-jp/dotnet/api/microsoft.sharepoint.client.fieldtype?view=sharepoint-csom

    .OUTPUTS
        対象のリストの列情報を取得し、CSVファイルに出力
            CSVファイルの"Hidden","ReadOnlyField"をFalseにすると、作成した列が残る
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
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 文字コード
    [string]$Encoding = "default",
    # 出力ファイル名
    [string]$resultFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-result-" + $dateString + ".csv")),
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

function Get-listField {

    $outputDatas = @()

    # $list = Get-PnPList -Identity $listName -Connection $pnpConnection

    $Fields = Get-PnPField  -List $listName -Connection $pnpConnection

    foreach ($Field in $Fields) {

        Write-Cyan  "list.Title            : " $listName
        Write-Cyan  "Field.Title           : " $Field.Title
        Write-White "Field.InternalName    : " $Field.InternalName
        Write-White "Field.FieldTypeKind   : " $Field.FieldTypeKind
        Write-White "Field.TypeDisplayName : " $Field.TypeDisplayName
        Write-White "------------------------------------------"

        $Choices = ""

        if ($null -ne $field.Choices -and $Field.FieldTypeKind -eq "Choice") {
            foreach ($tmpChoice in $Field.Choices) {
                $Choices += $tmpChoice + ";"
            }
            $Choices = $Choices.Trim(";")
        }

        $values = [PSCustomObject]@{
            ListTitle           = $listName
            Hidden              = $field.Hidden
            ReadOnlyField       = $Field.ReadOnlyField
            fieldId             = $Field.Id
            FieldTitle          = $Field.Title
            InternalName        = $Field.InternalName
            StaticName          = $Field.StaticName
            Description         = $Field.Description
            FieldTypeKind       = $Field.FieldTypeKind
            TypeDisplayName     = $Field.TypeDisplayName
            Choices             = $Choices
            DefaultValue        = $Field.DefaultValue
            Required            = $Field.Required
            Indexed             = $Field.Indexed
            EnforceUniqueValues = $Field.EnforceUniqueValues
            AutoIndexed         = $Field.AutoIndexed
            SchemaXml           = $Field.SchemaXml
        }
        $outputDatas += $values
    }

    # 出力ファイル名
    $outputDatas | Export-Csv -Path $resultFile -Encoding $Encoding -NoTypeInformation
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

    # リストタイトルの表示
    Get-listField
}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Stop-Transcript
}


