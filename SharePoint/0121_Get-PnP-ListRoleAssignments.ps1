<# ------------------------------------------------------------
    .NAME
        .\0121_Get-PnP-ListRoleAssignments.ps1

    .DESCRIPTION
        SharePointライブラリ・リストから権限を取得する
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $appId       : クライアントID
        $Tenant      : テナントID
        $Thumbprint  : 証明書の拇印
        $listName    : 対象ライブラリ・リスト名

    .LINK
        Get-PnPList
        https://pnp.github.io/powershell/cmdlets/Get-PnPList.html
        Get-PnPProperty
        https://pnp.github.io/powershell/cmdlets/Get-PnPProperty.html

    .OUTPUTS
        該当のライブラリからアイテムを取得
        配下にlogフォルダを作成し、Transcriptログを出力

    .LASTUPDATE
        2023/11/02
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
    # 文字コード
    [string]$Encoding = "default",
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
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

function Write-Magenta {
    $Message = ""
    foreach ($arg in $args) { $Message += $arg + " " }
    Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Magenta
}

function Write-BackMagenta {
    $Message = ""
    foreach ($arg in $args) { $Message += $arg + " " }
    Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Black -BackgroundColor Magenta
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
function Get-ListRoleAssignments {
    # 出力用配列
    $outputRoleData = @()

    # リストの取得
    $list = Get-PnPList -Identity $listname -Connection $pnpConnection

    Write-White $list.Title "の権限取得"
    Get-PnPProperty -ClientObject $list -Property HasUniqueRoleAssignments, RoleAssignments -Connection $pnpConnection

    if ($list.HasUniqueRoleAssignments) {

        Write-White "独自権限あり"

        foreach ($roleAssignments in $list.RoleAssignments ) {

            Get-PnPProperty -ClientObject $roleAssignments -Property RoleDefinitionBindings, Member -Connection $pnpConnection

            Write-Blue $roleAssignments.Member.Title "の権限取得"

            $tmpRoleDefinitionBindingName = ""
            foreach ($RoleDefinitionBinding in $RoleAssignments.RoleDefinitionBindings) {
                $tmpRoleDefinitionBindingName += $RoleDefinitionBinding.Name + ";"
            }
            $tmpRoleDefinitionBindingName = $tmpRoleDefinitionBindingName.Trim(";")

            # カスタムオブジェクトの作成
            $roleData = [PSCustomObject]@{
                ListName                  = $list.Title
                HasUniqueRoleAssignments  = $list.HasUniqueRoleAssignments
                PrincipalId               = $roleAssignments.PrincipalId
                groupKind                 = $roleAssignments.Member.PrincipalType
                userTitle                 = $roleAssignments.Member.Title
                LoginName                 = $roleAssignments.Member.LoginName
                RoleDefinitionBindingName = $tmpRoleDefinitionBindingName
            }

            # 配列に追加
            $outputRoleData += $roleData
        }
    }
    else {
        Write-Cyan "独自権限無"
    }
    # CSV ファイルに出力
    $outputRoleData | Export-Csv -Path $outputCsvFile -NoTypeInformation -Encoding $Encoding
}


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

    # リストの権限取得
    Get-ListRoleAssignments

}
catch [Exception] {
    Write-Red "エラー内容：" + $_.Exception
}
finally {
    Stop-Transcript
    Write-BackGreen "スクリプト終了"
}