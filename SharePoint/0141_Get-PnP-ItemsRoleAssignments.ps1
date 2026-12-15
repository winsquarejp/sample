<# ------------------------------------------------------------
    .NAME
        .\0141_Get-PnP-ItemsRoleAssignments.ps1

    .DESCRIPTION
        SharePointライブラリ・リストのアイテムから権限を取得する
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
        該当のライブラリ・リストのアイテムから権限を取得
        配下にlogフォルダを作成し、Transcriptログを出力

    .LASTUPDATE
        2023/11/02
------------------------------------------------------------ #>
param(
    # サイトURL
    [string]$siteUrl = "https://tenant.sharepoint.com/sites/SiteName/",
    # # テナントID
    # [string]$Tenant = "",
    # # クライアントID
    # [string]$appId = "",
    # # 証明書の拇印
    # [string]$Thumbprint = "",
    # リスト/ライブラリ名
    [string]$listName = "対象のリスト・ライブラリの表示名",
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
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

#region 関数
function Get-ItemRoleAssignments {

    # 出力用配列
    $outputData = @()

    $number = 1

    Write-White "対象リスト : " $listName
    $list = Get-PnPList -Identity $listName -Connection $pnpConnection

    # アイテムの取得
    Write-Yellow "アイテムの取得：時間がかかる場合があります"
    $items = Get-PnPListItem -List $listName -PageSize 5000 -Connection $pnpConnection | Where-Object { $_.FileSystemObjectType -ne "Folder" }

    foreach ($item in $items) {

        Write-Cyan "[" $number " / " $items.Count "] ID : " $item.ID "を処理します"
        $number++

        # 継承の有無と権限の属性追加
        Get-PnPProperty -ClientObject $item -Property HasUniqueRoleAssignments, RoleAssignments -Connection $pnpConnection

        # アイテム名の生成(ライブラリとリストで分ける)
        $tmpTitle = ""
        if ($list.BaseType -eq "DocumentLibrary") {
            $tmpTitle = $item.FieldValues.FileLeafRef
        }
        else {
            $tmpTitle = $item.FieldValues.Title
        }

        # 独自権限がある場合
        if ($item.HasUniqueRoleAssignments) {

            Write-Magenta $tmpTitle `t "アイテムの権限の取得"

            foreach ($roleAssignment in $item.RoleAssignments ) {

                # 属性追加
                Get-PnPProperty -ClientObject $roleAssignment -Property RoleDefinitionBindings, Member -Connection $pnpConnection

                # 取得した権限をまとめる
                $tmpRoleDefinitionBindingName = ""

                foreach ($RoleDefinitionBinding in $roleAssignment.RoleDefinitionBindings) {
                    $tmpRoleDefinitionBindingName += $RoleDefinitionBinding.Name + ";"
                }

                $tmpRoleDefinitionBindingName = $tmpRoleDefinitionBindingName.Trim(";")

                # カスタムオブジェクトの作成
                $Data = [PSCustomObject]@{
                    ItemId                   = $item.Id
                    HasUniqueRoleAssignments = $item.HasUniqueRoleAssignments
                    ItemTitle                = $tmpTitle
                    FileRef                  = $item.FieldValues.FileRef
                    FileDirRef               = $item.FieldValues.FileDirRef
                    PrincipalId              = $RoleAssignment.PrincipalId
                    LoginName                = $RoleAssignment.Member.LoginName
                    UserTitle                = $RoleAssignment.Member.Title
                    Email                    = $RoleAssignment.Member.Email
                    PrincipalType            = $RoleAssignment.Member.PrincipalType
                    role                     = $tmpRoleDefinitionBindingName
                }
                # 配列に追加
                $outputData += $Data
            }
        }
        else {
            Write-White $tmpTitle `t "固有権限無し"

            # カスタムオブジェクトの作成
            $Data = [PSCustomObject]@{
                ItemId                   = $item.Id
                HasUniqueRoleAssignments = $item.HasUniqueRoleAssignments
                ItemTitle                = $tmpTitle
                FileRef                  = $item.FieldValues.FileRef
                FileDirRef               = $item.FieldValues.FileDirRef
                PrincipalId              = ""
                LoginName                = ""
                UserTitle                = ""
                Email                    = ""
                PrincipalType            = ""
                role                     = "継承"
            }
            # 配列に追加
            $outputData += $Data
        }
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

Start-Transcript $ScriptLogFile

# 作業フォルダを変更する
Set-Location -LiteralPath $scriptParentPath

try {

    Write-Green "SharePoint への認証（ブラウザログイン使用）"
    $pnpConnection = Connect-PnPOnline -Url $siteUrl -Interactive -ReturnConnection

    # Write-Green "SharePoint への認証（証明書使用）"
    # $pnpConnection = Connect-PnPOnline -Url $siteUrl -Tenant $Tenant -ClientId $appId -Thumbprint $Thumbprint -ReturnConnection

    # リストの権限取得

    # リストアイテムの権限取得
    Get-ItemRoleAssignments
}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Write-BackGreen "スクリプト終了"
    # Transcript 終了
    Stop-Transcript
}

#endregion
