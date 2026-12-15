<# ------------------------------------------------------------
    .NAME
        .\2001_Get-FileInfo.ps1

    .DESCRIPTION
        ファイルの情報を取得する
        特定のフォルダのファイル情報を取得し、CSVに出力する

    .PARAMETERS
        $folderPath    取得したいフォルダのパス
        $flagGetHash    ハッシュ値を取得するかどうかのフラグ（true の場合、ハッシュ値を取得する）

    .LINK

    .OUTPUTS
        Get-FileInfo-Result-yyyymmdd-hhmmss.csv

    .LASTUPDATE
        2024/07/02
------------------------------------------------------------ #>

param(
    # 取得したいフォルダのパス
    [string]$folderPath = "フォルダパス",
    # ハッシュ値を取得するフラグ（true の場合、ハッシュ値を取得する）
    [bool]$flagGetHash = $true,
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # ハッシュアルゴリズム
    [string]$Algorithm = "SHA256",
    # 文字コード
    [string]$Encoding = "default",
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # transcript 保存用フォルダ、ファイル名
    [string]$logFolderPath = [string](Join-Path $scriptParentPath "Log"),
    [string]$ScriptLogFile = [string](Join-Path $logFolderPath ($ScriptFileName + "-Log-" + $dateString + ".log")),
    # 出力ファイル ------------------------------------------------------------------------------------------------------------------
    [string]$ResultFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-Result-" + $dateString + ".csv"))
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

function Write-BackGreen {
    $Message = ""
    foreach ($arg in $args) { $Message += $arg + " " }
    Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -BackgroundColor Green
}
#endregion

#region 関数

function Get-FileHashValue {

    $allFileDatas = @()

    # ファイル情報の取得
    $objFiles = Get-ChildItem -Path $folderPath -Recurse -File -Force |
    Select-Object Mode, DirectoryName, Directory, FullName, Length, Name, Extension, CreationTime , LastAccessTime, LastWriteTime

    [int]$number = 1

    foreach ($item in $objFiles) {

        Write-Cyan "[ $number / $($objFiles.Count) ] ファイル名 : $($item.FullName) の情報取得"
        $number++

        $fileHash = ""

        #region ハッシュ取得
        if ($flagGetHash) {
            try {
                $HashString = Get-FileHash -Path $item.FullName -Algorithm $Algorithm
                $fileHash = $HashString.Hash
                Write-White "[成功] $($item.FullName) のハッシュ取得に成功しました。"
            }
            catch {
                Write-Yellow "[失敗] $($item.FullName) のハッシュ取得に失敗しました。"
                $fileHash = "取得不可"
            }
        }
        #endregion

        $data = [PSCustomObject]@{
            No             = $number - 1
            Mode           = $item.Mode
            FullName       = $item.FullName
            Directory      = $item.Directory
            Name           = $item.Name
            HashString     = $fileHash
            Extension      = $item.Extension
            Length         = $item.Length
            CreationTime   = $item.CreationTime
            LastAccessTime = $item.LastAccessTime
            LastWriteTime  = $item.LastWriteTime
        }
        $allFileDatas += $data
    }
    Write-White "CSVファイル書き出し"
    $allFileDatas | Export-Csv -Path $ResultFile -NoTypeInformation -Encoding $Encoding
}

#endRegion

# エラー処理
$ErrorActionPreference = "Stop"
$DebugPreference = "SilentlyContinue"

# デバッグ処理
# $DebugPreference = "Continue"
# Write-Debug "hoge"

# # #ブレークポイントの設定
# # $host.EnterNestedPrompt()

# Transcript 用フォルダの確認
if (-not (Test-Path($logFolderPath))) {
    Write-White "ログフォルダが存在しない場合は作成する"
    New-Item -ItemType Directory -Path $logFolderPath | Out-Null
}

Set-Location -LiteralPath $scriptParentPath

# Transcript 開始
Start-Transcript $ScriptLogFile

try {

    Write-Green "ローカルのファイル情報取得"
    Get-FileHashValue

}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Stop-Transcript
    Write-BackGreen "スクリプト終了"
}