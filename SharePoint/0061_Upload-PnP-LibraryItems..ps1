<# ------------------------------------------------------------
    .NAME
        .\Upload-PnP-LibraryItems.ps1

    .DESCRIPTION
        SharePointライブラリに、ファイルをアップロードする
        SharePoint への認証は、アプリケーションIDと証明書の拇印を用いた方法を使用する


    .PARAMETERS
        $siteUrl            : 対象SPOサイトのURL
        $appId              : クライアントID
        $Tenant             : テナントID
        $Thumbprint         : 証明書の拇印
        $destLibraryURLPath : アップロード先ライブラリのURLPath

    .LINK
        Add-PnPFile
        https://pnp.github.io/powershell/cmdlets/Add-PnPFile.html

    .OUTPUTS
        該当のライブラリにファイルをアップロード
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
  # アップロードするファイルがあるフォルダ
  [string]$sourceFolder = [string](join-path ([System.Environment]::GetFolderPath("Desktop")) "sourceFolder"),
  # アップロード先ライブラリのURLPath
  [string]$destLibraryURLPath = "対象のライブラリのURLPath",
  # スクリプトファイルフォルダ、ファイル名
  [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
  [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
  # 日付
  [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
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
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Magenta
}

function Write-Yellow {
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Yellow
}
function Write-Cyan {
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Cyan
}

function Write-Blue {
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message -ForegroundColor Blue
}

function Write-Red {
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Error]" $Message -ForegroundColor Red
}

function Write-White {
  foreach ($arg in $args) { $Message += $arg + " " }
  Write-Host "[" (Get-Date -Format "yyyy/MM/dd HH:mm:ss") "] [Info]" $Message
}
#endRegion

#region 関数

function Upload-Files {

  Write-White "アップロードするファイルを取得中..."
  $uploadFiles = Get-ChildItem -Path $sourceFolder -File -Recurse

  $number = 1

  foreach ($uploadFile in $uploadFiles) {
    Write-Cyan "[" $number "/" $uploadFiles.Count "] " $uploadFile.Name "アップロード中..."
    $number++

    # アップロード先のフォルダパスを作成
    $destFolder = ($uploadFile.DirectoryName).Replace($sourceFolder, "").TrimStart("\")
    $folder = ((join-path $destLibraryURLPath $destFolder)).TrimEnd("\")

    # ファイルアップロード
    $uploadResult = Add-PnPFile -Path $uploadFile.FullName -Folder $folder -Connection $pnpConnection

    Write-Magenta "アップロード完了"
    Write-White "ServerRelativeUrl : " $uploadResult.ServerRelativeUrl
    Write-White "TimeCreated       : " ([DateTime]$uploadResult.TimeCreated).ToLocalTime().ToString()
    Write-White "TimeLastModified  : " ([DateTime]$uploadResult.TimeLastModified).ToLocalTime().ToString()
    Write-White "------------------------------------------------------------------"
  }
}

# エラー処理
$ErrorActionPreference = "Stop"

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

  Write-White "ファイルをアップロードします"
  Upload-Files

}
catch [System.Exception] {
  Write-Red $_.Exception.ToString()
}
finally {
  Stop-Transcript
}
