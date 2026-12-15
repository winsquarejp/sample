<# ------------------------------------------------------------
    .NAME
        .\0131_Get-PnP-FolderRoleAssignments.ps1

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
    # サイトURL
    [string]$siteUrl = "https://tenant.sharepoint.com/sites/SiteName/",
    # # テナントID
    # [string]$Tenant = "",
    # # クライアントID
    # [string]$appId = "",
    # # 証明書の拇印
    # [string]$Thumbprint = "",
    # # リスト名
    # [string]$listName = "",
    # リスト/ライブラリ名
    [string]$listName = "対象のリスト・ライブラリの表示名",
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 文字コード
    $Encoding = "default",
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
function Get-FolderRoleAssignments {
    # 出力用配列
    $outputData = @()

    $number = 1

    # リストの取得
    $list = Get-PnPList -Identity $listName -Connection $pnpConnection
    # フォルダの取得
    $folders = Get-PnPListItem -List $listName -PageSize 5000 -Connection $pnpConnection | Where-Object { $_.FileSystemObjectType -eq "Folder" }

    foreach ($folder in $folders) {

        Write-White "[" $number " / " $folders.Count "] ID : " $folder.ID
        $number++

        # 継承と権限の属性追加
        Get-PnPProperty -ClientObject $folder -Property HasUniqueRoleAssignments, RoleAssignments -Connection $pnpConnection

        # アイテム名の生成(ライブラリとリストで分ける)
        $tmpTitle = ""
        if ($list.BaseType -eq "DocumentLibrary") {
            $tmpTitle = $folder.FieldValues.FileLeafRef
        }
        else {
            $tmpTitle = $folder.FieldValues.Title
        }

        Write-Magenta "リスト名 :" $listName "`tID :" $folder.Id "`tTitle :" $tmpTitle " アイテムの権限の取得"

        # 独自権限がある場合
        if ($folder.HasUniqueRoleAssignments) {

            $roleNumber = 1
            foreach ($roleAssignments in $folder.RoleAssignments ) {

                # 属性追加
                Get-PnPProperty -ClientObject $roleAssignments -Property RoleDefinitionBindings, Member -Connection $pnpConnection

                Write-Cyan "[ " $roleNumber " / " $folder.RoleAssignments.Count " ] アカウント : " $roleAssignments.Member.Title
                $roleNumber++

                # 取得した権限をまとめる
                $tmpRoleDefinitionBindingName = ""

                foreach ($RoleDefinitionBinding in $RoleAssignments.RoleDefinitionBindings) {
                    $tmpRoleDefinitionBindingName += $RoleDefinitionBinding.Name + ";"
                }
                $tmpRoleDefinitionBindingName = $tmpRoleDefinitionBindingName.Trim(";")

                # カスタムオブジェクトの作成
                $Data = [pscustomobject]@{
                    id                        = $folder.Id.ToString()
                    HasUniqueRoleAssignments  = $folder.HasUniqueRoleAssignments
                    FolderName                = $tmpTitle
                    FileRef                   = $folder.FieldValues.FileRef
                    FileDirRef                = $folder.FieldValues.FileDirRef
                    userPrincipalType         = $roleAssignments.Member.PrincipalType
                    userTitle                 = $roleAssignments.Member.Title
                    RoleDefinitionBindingName = $tmpRoleDefinitionBindingName
                }
                # 配列に追加
                $outputData += $Data
            }
        }
        else {

            Write-Cyan "権限継承している"

            $Data = [pscustomobject]@{
                id                        = $folder.Id.ToString()
                HasUniqueRoleAssignments  = $folder.HasUniqueRoleAssignments
                FolderName                = $tmpTitle
                FileRef                   = $folder.FieldValues.FileRef
                FileDirRef                = $folder.FieldValues.FileDirRef
                userPrincipalType         = ""
                userTitle                 = ""
                RoleDefinitionBindingName = "継承"
            }

            # 配列に追加
            $outputData += $Data

        }
    }

    # CSV ファイルに出力
    $outputData | Export-Csv -Path $outputCsvFile -NoTypeInformation -Encoding $Encoding

}
#endregion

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

    # フォルダの権限取得
    Get-FolderRoleAssignments

}
catch [Exception] {
    Write-Red "エラー内容：" + $_.Exception
}
finally {
    Write-BackGreen "処理終了"

    # Transcript 終了
    Stop-Transcript
}
