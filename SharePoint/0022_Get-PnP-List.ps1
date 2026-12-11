<# ------------------------------------------------------------
    .NAME
        .\0022_Get-PnP-List.ps1

    .DESCRIPTION
        SharePointリストの情報を取得する

    .PARAMETERS
        $siteUrl     : 対象SPOサイトのURL
        $appId       : クライアントID
        $Tenant      : テナントID
        $Thumbprint  : 証明書の拇印

    .LINK

    .OUTPUTS
        スクリプトと同一フォルダ内に、リストの一覧を出力
        配下にlogフォルダを作成し、Transcriptログを出力

    .LASTUPDATE
        2024/08/21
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
  # 文字コード
  [string]$Encoding = "default",
  # 日付
  [string]$dateString = [string](Get-Date -Format "yyyyMMdd-HHmmss"),
  # スクリプトファイルフォルダ、ファイル名
  [string]$scriptParentPath = [string](Split-Path -Parent $MyInvocation.MyCommand.Path),
  [string]$ScriptFileName = [string]([System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Path)),
  # transcript 保存用フォルダ、ファイル名
  [string]$logFolderPath = [string](Join-Path $scriptParentPath "Log"),
  [string]$ScriptLogFile = [string](Join-Path $logFolderPath ($ScriptFileName + "-Log-" + $dateString + ".log")),
  # 出力ファイル名
  [string]$outputCsvFile = [string](Join-Path $scriptParentPath ($ScriptFileName + "-result-" + $dateString + ".csv"))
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

#Region 関数
function Get-AllLists {

  # リスト出力用配列
  $outputData = @()

  # リストの出力に以下を追加
  # # HasUniqueRoleAssignments
  # # DefaultDisplayFormUrl
  # # DefaultEditFormUrl
  # # DefaultNewFormUrl
  # # DefaultViewPath
  $lists = Get-PnPList -Includes HasUniqueRoleAssignments, DefaultDisplayFormUrl, DefaultEditFormUrl, DefaultNewFormUrl, DefaultViewPath -Connection $pnpConnection

  $number = 1

  foreach ($list in $lists) {

    Write-White "[ " $number " / " $lists.Count " ] Title : " $list.Title
    $number++

    $data = [PSCustomObject]@{
      Id                          = $list.Id
      BaseTemplate                = $list.BaseTemplate
      BaseType                    = $list.BaseType
      Title                       = $list.Title
      Description                 = $list.Description
      HasUniqueRoleAssignments    = $list.HasUniqueRoleAssignments
      Hidden                      = $list.Hidden
      ItemCount                   = $list.ItemCount
      LastItemModifiedDate        = $list.LastItemModifiedDate
      LastItemUserModifiedDate    = $list.LastItemUserModifiedDate
      EnableVersioning            = $list.EnableVersioning
      MajorVersionLimit           = $list.MajorVersionLimit
      MajorWithMinorVersionsLimit = $list.MajorWithMinorVersionsLimit
      OnQuickLaunch               = $list.OnQuickLaunch
      ContentTypesEnabled         = $list.ContentTypesEnabled
      Created                     = $list.Created
      DefaultDisplayFormUrl       = $list.DefaultDisplayFormUrl
      DefaultEditFormUrl          = $list.DefaultEditFormUrl
      DefaultNewFormUrl           = $list.DefaultNewFormUrl
      DefaultViewUrl              = $list.DefaultViewUrl
      ContentTypes                = $list.ContentTypes
      DefaultView                 = $list.DefaultView
      DefaultViewPath             = $list.DefaultViewPath
      Forms                       = $list.Forms
      Views                       = $list.Views
      # Author                    = $list.Author
      # AdditionalUXProperties        = $list.AdditionalUXProperties
      # AllowContentTypes             = $list.AllowContentTypes
      # AllowDeletion                 = $list.AllowDeletion
      # BrowserFileHandling           = $list.BrowserFileHandling
      # Color                         = $list.Color
      # CrawlNonDefaultViews          = $list.CrawlNonDefaultViews
      # CreatablesInfo                = $list.CreatablesInfo
      # CurrentChangeToken            = $list.CurrentChangeToken
      # CustomActionElements          = $list.CustomActionElements
      # DataSource                    = $list.DataSource
      # DefaultContentApprovalWorkflowId      = $list.DefaultContentApprovalWorkflowId
      # DefaultItemOpenInBrowser      = $list.DefaultItemOpenInBrowser
      # DefaultItemOpenUseListSetting      = $list.DefaultItemOpenUseListSetting
      # DescriptionResource           = $list.DescriptionResource
      # Direction                     = $list.Direction
      # DisableCommenting             = $list.DisableCommenting
      # DisableGridEditing            = $list.DisableGridEditing
      # DocumentTemplateUrl           = $list.DocumentTemplateUrl
      # DraftVersionVisibility        = $list.DraftVersionVisibility
      # EffectiveBasePermissions      = $list.EffectiveBasePermissions
      # EffectiveBasePermissionsForUI = $list.EffectiveBasePermissionsForUI
      # EnableAssignToEmail           = $list.EnableAssignToEmail
      # EnableAttachments             = $list.EnableAttachments
      # EnableFolderCreation          = $list.EnableFolderCreation
      # EnableMinorVersions           = $list.EnableMinorVersions
      # EnableModeration              = $list.EnableModeration
      # EnableRequestSignOff          = $list.EnableRequestSignOff
      # EntityTypeName                = $list.EntityTypeName
      # EventReceivers                = $list.EventReceivers
      # ExcludeFromOfflineClient      = $list.ExcludeFromOfflineClient
      # ExemptFromBlockDownloadOfNonViewableFiles      = $list.ExemptFromBlockDownloadOfNonViewableFiles
      # Fields                        = $list.Fields
      # FileSavePostProcessingEnabled      = $list.FileSavePostProcessingEnabled
      # ForceCheckout                 = $list.ForceCheckout
      # HasExternalDataSource         = $list.HasExternalDataSource
      # HighPriorityMediaProcessing      = $list.HighPriorityMediaProcessing
      # Icon                          = $list.Icon
      # ImagePath                     = $list.ImagePath
      # ImageUrl                      = $list.ImageUrl
      # InformationRightsManagementSettings      = $list.InformationRightsManagementSettings
      # DefaultSensitivityLabelForLibrary      = $list.DefaultSensitivityLabelForLibrary
      # IrmEnabled                    = $list.IrmEnabled
      # IrmExpire                     = $list.IrmExpire
      # IrmReject                     = $list.IrmReject
      # IsApplicationList             = $list.IsApplicationList
      # IsCatalog                     = $list.IsCatalog
      # IsDefaultDocumentLibrary      = $list.IsDefaultDocumentLibrary
      # IsEnterpriseGalleryLibrary      = $list.IsEnterpriseGalleryLibrary
      # IsPredictionModelApplied      = $list.IsPredictionModelApplied
      # IsPrivate                     = $list.IsPrivate
      # IsSiteAssetsLibrary           = $list.IsSiteAssetsLibrary
      # IsSystemList                  = $list.IsSystemList
      # LastItemDeletedDate           = $list.LastItemDeletedDate
      # ListExperienceOptions         = $list.ListExperienceOptions
      # ListFormCustomized            = $list.ListFormCustomized
      # ListItemEntityTypeFullName      = $list.ListItemEntityTypeFullName
      # ListSchemaVersion             = $list.ListSchemaVersion
      # MultipleDataList              = $list.MultipleDataList
      # NoCrawl                       = $list.NoCrawl
      # PageRenderType                = $list.PageRenderType
      # ParentWeb                     = $list.ParentWeb
      # ParentWebPath                 = $list.ParentWebPath
      # ParentWebUrl                  = $list.ParentWebUrl
      # ParserDisabled                = $list.ParserDisabled
      # ReadSecurity                  = $list.ReadSecurity
      # RootFolder                    = $list.RootFolder
      # SchemaXml                     = $list.SchemaXml
      # ServerTemplateCanCreateFolders      = $list.ServerTemplateCanCreateFolders
      # ShowHiddenFieldsInModernForm      = $list.ShowHiddenFieldsInModernForm
      # TemplateFeatureId             = $list.TemplateFeatureId
      # TemplateTypeId                = $list.TemplateTypeId
      # TitleResource                 = $list.TitleResource
      # UserCustomActions             = $list.UserCustomActions
      # ValidationFormula             = $list.ValidationFormula
      # ValidationMessage             = $list.ValidationMessage
      # WorkflowAssociations          = $list.WorkflowAssociations
      # WriteSecurity                 = $list.WriteSecurity
      # FirstUniqueAncestorSecurableObject      = $list.FirstUniqueAncestorSecurableObject
      # RoleAssignments               = $list.RoleAssignments
      # Context                       = $list.Context
      # Tag                           = $list.Tag
      # Path                          = $list.Path
      # ObjectVersion                 = $list.ObjectVersion
      # ServerObjectIsNull            = $list.ServerObjectIsNull
      # TypedObject                   = $list.TypedObject
    }

    $outputData += $data

  }

  Write-BackGreen "CSV出力"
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

  Write-White "リスト一覧を取得する"
  Get-AllLists

}
catch [System.Exception] {
  Write-Red $_.Exception.ToString()
}
finally {
  Write-BackGreen "スクリプト終了"
  Stop-Transcript
}

