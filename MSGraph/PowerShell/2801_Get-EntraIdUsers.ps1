<# ------------------------------------------------------------
    .NAME
        .\2801_Get-EntraIdUsers.ps1

    .DESCRIPTION
        Entra ID のユーザー情報を取得する
        取得した情報を CSV に出力する

        Install-Module -Name Microsoft.Graph -Scope CurrentUser

        # API のアクセス許可
        Microsoft Graph
            -> AuditLog.Read.All
            -> User.Read.All

    .PARAMETERS
        $TenantId   : テナントID
        $ClientId   : クライアントID
        $Thumbprint : 証明書の拇印

    .LINK
        https://learn.microsoft.com/en-us/powershell/module/smbshare/get-smbshare?view=windowsserver2025-ps
        https://learn.microsoft.com/ja-jp/powershell/module/smbshare/get-smbshareaccess?view=windowsserver2025-ps
        https://learn.microsoft.com/ja-jp/powershell/module/microsoft.powershell.security/get-acl?view=powershell-7.6

    .OUTPUTS
        2801_Get-EntraIdUsers-result-yyyymmdd-hhmmss.csv

    .LASTUPDATE
        2026/01/04
------------------------------------------------------------ #>
param(
    # # テナントID
    # [string]$TenantId = "",
    # # クライアントID
    # [string]$ClientId = "",
    # # 証明書の拇印
    # [string]$Thumbprint = "",
    # 文字コード
    [string]$Encoding = "default",
    # リスト・ライブラリ作成時待機時間
    [int]$waitingTime = 10,
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$scriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 出力ファイル名
    [string]$resultCsvFile = [string](Join-Path $scriptParentPath ($scriptFileName + "-result-" + $dateString + ".csv")),
    # transcript 保存用フォルダ、ファイル名
    [string]$logFolderPath = [string](Join-Path $scriptParentPath "Log"),
    [string]$scriptLogFile = [string](Join-Path $logFolderPath ($scriptFileName + "-Log-" + $dateString + ".log"))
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
function Get-Users {

    $outputDatas = @()

    # Entra IDからユーザー情報取得 -Property で、取得する情報を設定
    $users = Get-MgUser -All -Property Id, UserPrincipalName, DisplayName, Surname, GivenName, AccountEnabled, CreatedDateTime, UserType, AssignedLicenses, AssignedPlans, Identities, Mail, MailNickname, ProxyAddresses, RefreshTokensValidFromDateTime, SignInSessionsValidFromDateTime, UsageLocation, signInActivity, CompanyName, Department, OfficeLocation, City, FollowedSites

    foreach ($user in $users ) {

        Write-Cyan $user.DisplayName "を取得"

        # ProxyAddress は複数あるため分解
        $tmpProxyAddress = ""
        if (0 -ne $user.ProxyAddresses.Count) {
            foreach ($proxyAddress in $user.ProxyAddresses) {
                $tmpProxyAddress += $proxyAddress + ";"
            }
            $tmpProxyAddress = $tmpProxyAddress.trim(';')
        }

        # カスタムオブジェクトの作成
        $Data = [PSCustomObject]@{
            Id                                = $user.Id
            UserPrincipalName                 = $user.UserPrincipalName
            DisplayName                       = $user.DisplayName
            Surname                           = $user.Surname
            GivenName                         = $user.GivenName
            Mail                              = $user.Mail
            UserType                          = $user.UserType
            AccountEnabled                    = $user.AccountEnabled
            Identities                        = $user.Identities
            UsageLocation                     = $user.UsageLocation
            MailNickname                      = $user.MailNickname
            ProxyAddresses                    = $tmpProxyAddress
            AssignedLicenses                  = $user.AssignedLicenses
            AssignedPlans                     = $user.AssignedPlans
            CreatedDateTime                   = $user.CreatedDateTime
            RefreshTokensValidFromDateTime    = $user.RefreshTokensValidFromDateTime
            SignInSessionsValidFromDateTime   = $user.SignInSessionsValidFromDateTime
            LastNonInteractiveSignInDateTime  = $user.signInActivity.LastNonInteractiveSignInDateTime
            LastNonInteractiveSignInRequestId = $user.signInActivity.LastNonInteractiveSignInRequestId
            LastSignInDateTime                = $user.signInActivity.LastSignInDateTime
            LastSignInRequestId               = $user.signInActivity.LastSignInRequestId
            CompanyName                       = $user.CompanyName
            Department                        = $user.Department
            OfficeLocation                    = $user.OfficeLocation
            City                              = $user.City
            FollowedSites                     = $user.FollowedSites
        }

        $outputDatas += $Data
    }
    # 配列を、CSV ファイルに出力
    $outputDatas | Export-Csv -Path $resultCsvFile -NoTypeInformation -Encoding $Encoding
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

Start-Transcript $scriptLogFile

try {

    # Write-Green "MS Graph への認証（ブラウザログイン使用）"
    Connect-MgGraph -Scopes "User.Read.All", "AuditLog.Read.All"

    # Write-Green "MS Graphへの接続（証明書使用）"
    # Connect-MgGraph -Clientid $Clientid -TenantId $TenantId -CertificateThumbprint $Thumbprint

    # ユーザー情報の取得
    Get-Users
}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Write-BackGreen "MS Graphから切断"
    Disconnect-MgGraph
    Write-BackGreen "処理終了"
    Stop-Transcript
}


