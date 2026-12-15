<# ------------------------------------------------------------
    .NAME
        .\2501_Get-MessageCenter_messages.ps1

    .DESCRIPTION
        Microsoft365管理センターのメッセージセンターにある情報を取得する
        Graph への認証は、アプリケーションIDとクライアントシークレットを用いた方法を使用する

        APIのアクセス許可 ： ServiceMessage.Read.All

    .PARAMETERS
        $graphUrl    : Microsoft Graph の URL
        $clientId       : クライアントID
        $tenantId      : テナントID
        $clientSecret  : クライアントシークレット

    .LINK

    .OUTPUTS
        スクリプトと同一フォルダ内に、2500_Get-MessageCenter_messages-result-yyyymmdd-hhmmss.csv を出力
        配下にlogフォルダを作成し、Transcriptログを出力

    .LASTUPDATE
        2024/07/02
------------------------------------------------------------ #>
Param(
    # graphのURL
    [string]$graphUrl = "https://graph.microsoft.com/v1.0/admin/serviceAnnouncement/messages",
    # テナントID
    [string]$tenantId = "",
    # クライアントID
    [string]$clientId = "",
    # クライアントシークレット
    [string]$clientSecret = "",
    # Graph 取得用変数
    [string]$tokenUrlFirst = "https://login.microsoftonline.com/",
    [string]$tokenUrlSecond = "/oauth2/v2.0/token",
    [string]$scope = "https://graph.microsoft.com/.default",
    [string]$contentType = "application/json",
    [string]$contentTypeUrlencord = "application/x-www-form-urlencoded",
    [string]$grant_type = "client_credentials",
    [string]$Authorization = "Authorization",
    # 日付
    [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
    # 文字コード
    [string]$Encoding = "default",
    # スクリプトファイルフォルダ、ファイル名
    [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
    [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
    # 出力ファイル名
    [string]$resultCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-result-" + $dateString + ".csv")),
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

#Region 関数

function Get-Result {

    #region Access Token 取得
    # Token 問い合わせ先URL
    $tokenUrl = $tokenUrlFirst + $tenantId + $tokenUrlSecond

    # Construct Body
    $ReqTokenBody = @{
        client_id     = $clientId
        client_secret = $clientSecret
        scope         = $scope
        grant_type    = $grant_type
    }

    Write-Green "Retrieve Access Token"
    $tokenRequest = Invoke-WebRequest -Method Post -Uri $tokenUrl -ContentType $contentTypeUrlencord -Body $ReqTokenBody -UseBasicParsing
    # Access Token
    $token = ($tokenRequest.Content | ConvertFrom-Json)
    $accessToken = @{$Authorization = ($token.token_type + " " + $token.access_token) }
    #endregion

    if ([string]::IsNullOrEmpty($accessToken) -eq $false) {

        $results = @()

        do {

            Write-Green "Retrieve Graph Data"
            $response = Invoke-RestMethod -Method GET -uri $graphUrl -Headers $accessToken -ContentType $contentType

            Write-Magenta "StatusCode        : " $response.StatusCode # 200
            Write-Magenta "StatusDescription : " $response.StatusDescription # OK

            $number = 1

            foreach ($item in $response.value) {

                Write-White "[" $number "/" $response.value.Count "] Item ID: " $item.id "`tTitle: " $item.title
                $number++

                #region Array -> String
                $tags = ""
                $services = ""
                $details = ""
                $roadmapIds = ""
                $summary = ""
                $platforms = ""
                $featureStatusJson = ""
                $detailsCount = $item.details.Count

                foreach ($tag in $item.tags) {
                    $tags += $tag + ";"
                }
                $tags = $tags.TrimEnd(";")

                foreach ($service in $item.services) {
                    $services += $service + ";"
                }
                $services = $services.TrimEnd(";")

                foreach ($detail in $item.details) {
                    $details += $detail.name + " : " + $detail.value + "`n"

                    switch ($detail.name) {
                        "RoadmapIds" {
                            foreach ($roadmapId in $detail.value) {
                                $roadmapIds += $roadmapId + ";"
                            }
                            $roadmapIds = $roadmapIds.TrimEnd(";")
                        }
                        "Summary" {
                            $summary = $detail.value
                        }
                        "Platforms" {
                            foreach ($platform in $detail.value.Split(",")) {
                                $platforms += $platform.trim() + ";"
                            }
                            $platforms = $platforms.TrimEnd(";")
                        }
                        "FeatureStatusJson" {
                            $featureStatusJson = $detail.value
                        }
                    }
                }

                #endregion

                $data = [PSCustomObject]@{
                    startDateTime        = $item.startDateTime
                    endDateTime          = $item.endDateTime
                    lastModifiedDateTime = $item.lastModifiedDateTime
                    title                = $item.title
                    Coorganizeremails    = $item."Co-organizeremails"
                    id                   = $item.id
                    category             = $item.category
                    severity             = $item.severity
                    tags                 = $tags
                    isMajorChange        = $item.isMajorChange
                    actionRequiredByDate = $item.actionRequiredByDateTime
                    services             = $services
                    hasAttachments       = $item.hasAttachments
                    viewPoint            = $item.viewPoint
                    detailsCount         = $detailsCount
                    details              = $details
                    roadmapIds           = $roadmapIds
                    summary              = $summary
                    featureStatusJson    = $featureStatusJson
                    platforms            = $platforms
                    contentType          = $item.body.contentType
                    content              = $item.body.content
                }

                $results += $data
            }

            # Get the next page URL from the response
            $graphUrl = $response."@odata.nextLink"

            Write-Magenta "Next Page URL : " $graphUrl

        }while ([string]::IsNullOrEmpty($graphUrl) -eq $false)

        $results | Export-Csv -Path $resultCsvFile -Encoding $Encoding -NoTypeInformation

    }
    else {
        Write-Yellow "Access Token is null or empty."
    }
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

    # Execute the main function to get the result from Microsoft Graph API
    Get-Result
}
catch [System.Exception] {
    Write-Red $_.Exception.ToString()
}
finally {
    Stop-Transcript
}

