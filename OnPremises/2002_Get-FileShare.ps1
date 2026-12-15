<# ------------------------------------------------------------
    .NAME
        .\2002_Get-FileShare.ps1

    .DESCRIPTION
        管理共有以外のファイル共有の情報を取得する
        共有フォルダの権限情報を取得し、CSVに出力する

    .PARAMETERS
        $MaxDepth 階層の深さ

    .LINK
        https://learn.microsoft.com/en-us/powershell/module/smbshare/get-smbshare?view=windowsserver2025-ps
        https://learn.microsoft.com/ja-jp/powershell/module/smbshare/get-smbshareaccess?view=windowsserver2025-ps
        https://learn.microsoft.com/ja-jp/powershell/module/microsoft.powershell.security/get-acl?view=powershell-7.6

    .OUTPUTS
        Get-FileShare-NTFS-result-yyyymmdd-hhmmss.csv
        Get-FileShare-Share-result-yyyymmdd-hhmmss.csv

    .LASTUPDATE
        2024/08/02
------------------------------------------------------------ #>
param(
    # -----------------------------------------------------------
    # NTFS権限取得階層（無制限：$null、第2階層まで：2 ）
    [int]$MaxDepth = $null,
    # -----------------------------------------------------------
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 文字コード
    [string]$Encoding = "default",
    # 出力ファイル名
    [string]$resultShareFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-Share-result-" + $dateString + ".csv")),
    [string]$resultNTFSFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-NTFS-result-" + $dateString + ".csv")),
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

function Write-BackGreen {
    $Message = ""
    foreach ($arg in $args) { $Message += $arg + " " }
    Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -backgroundColor Green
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
#endregion

function Get-FileShare {

    Write-Cyan "共有フォルダの情報取得" # 管理共有除外
    $Shares = Get-SmbShare | Where-Object { $_.Special -eq $false }

    Write-White "共有権限を取得"

    $allShareDatas = @()

    foreach ($Share in $Shares) {

        $shareAccesses = Get-SmbShareAccess -Name $Share.Name

        foreach ($shareAccess in $shareAccesses) {

            Write-White $share.Name "の" $shareAccess.AccountName "権限取得"

            $data = [PSCustomObject]@{
                ShareName                    = $share.Name
                ShareScopeName               = $share.ScopeName
                SharePath                    = $share.Path
                ShareDescription             = $share.Description
                AccessRightAccountName       = $shareAccess.AccountName
                AccessRightAccessControlType = $shareAccess.AccessControlType 
                AccessRightAccessRight       = $shareAccess.AccessRight 
            }
            $allShareDatas += $data
        }
    }

    $allShareDatas | Export-Csv -Path $resultShareFile -NoTypeInformation -Encoding $Encoding
}


function Get-NTFS {

    Write-Cyan "共有フォルダの情報取得" # 管理共有除外
    $Shares = Get-SmbShare | Where-Object { $_.Special -eq $false }

    $TargetFolders = @()
    $allNtfsDatas = @()

    foreach ($Share in $Shares) {

        Write-Cyan "NTFS権限を再帰取得：フォルダ数が多いと時間がかかります"
        # 共有フォルダ配下の情報取得


        Write-White $Share.Path "の情報取得"
        if ($null -ne $MaxDepth) {
            $TargetFolders += Get-ChildItem -LiteralPath $Share.Path -Directory -Recurse -Depth $MaxDepth -ErrorAction SilentlyContinue
        }
        else {
            $TargetFolders += Get-ChildItem -LiteralPath $Share.Path -Directory -Recurse -ErrorAction SilentlyContinue
        }

        foreach ($Folder in $TargetFolders) {

            $Acl = Get-Acl -LiteralPath $Folder.FullName

            Write-White $Folder.FullName "の権限取得"
            foreach ($Access in $Acl.Access) {
                $data = [PSCustomObject]@{
                    ShareName               = $Share.Name
                    FolderFullName          = $Folder.FullName
                    AccessIdentityReference = $Access.IdentityReference
                    AccessAccessControlType = $Access.AccessControlType
                    AccessFileSystemRights  = $Access.FileSystemRights
                    AccessIsInherited       = $Access.IsInherited
                    AccessInheritanceFlags  = $Access.InheritanceFlags
                }
                $allNtfsDatas += $data
            }
        }
    }

    $allNtfsDatas | Export-Csv -Path $resultNTFSFile -NoTypeInformation -Encoding $Encoding

}

# エラー処理
$ErrorActionPreference = "Stop"

# デバッグ処理
# $DebugPreference = "Continue"
# Write-Debug "hoge"
$DebugPreference = "SilentlyContinue"

# # #ブレークポイントの設定
# # $host.EnterNestedPrompt()

# Transcript 用フォルダの確認
if (-not (Test-Path($logFolderPath))) {
    New-Item $logFolderPath -ItemType Directory
}

Set-Location -LiteralPath $scriptParentPath

# Transcript 開始
Start-Transcript $ScriptLogFile

try {

    Write-Green "共有フォルダ情報取得処理"
    Get-FileShare

    Write-Green "NTFS情報取得処理"
    Get-NTFS

}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Stop-Transcript
    Write-BackGreen "スクリプト終了"
}

