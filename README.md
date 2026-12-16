# いろいろなサンプル

## 注意事項

**PowerShell のファイルは UTF8 with BOMで保存してください**

## Microsoft 365

### SharePoint

|  No   |        対象         | 処理     | File                                                                                                                                                  | 備考                                                     |
| :---: | :-----------------: | :------- | ----------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------- |
| 0010. |        Site         | Create   | ---                                                                                                                                                   | ---                                                      |
|   ↑   |          ↑          | Read     | [0012_Get-PnP-Site.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0012_Get-PnP-Site.ps1)                                             | テナント内のサイトの情報を取得                           |
| 0020. |        List         | Create   | ---                                                                                                                                                   | ---                                                      |
|   ↑   |          ↑          | Read     | [0022_Get-PnP-List.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0022_Get-PnP-List.ps1)                                             | 特定のリストの情報を取得                                 |
|   ↑   |          ↑          | Update   | ---                                                                                                                                                   | ---                                                      |
|   ↑   |          ↑          | Delete   | ---                                                                                                                                                   | ---                                                      |
| 0030. |       Library       | Create   | ---                                                                                                                                                   | ---                                                      |
|   ↑   |          ↑          | Read     | [0022_Get-PnP-List.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0022_Get-PnP-List.ps1)                                             | 特定のライブラリの情報を取得<br>リストに対する処理と同一 |
|   ↑   |          ↑          | Update   | ---                                                                                                                                                   | ---                                                      |
|   ↑   |          ↑          | Delete   | ---                                                                                                                                                   | ---                                                      |
| 0040. | List/Library Column | Create   | [0041_Add-PnP-ListFileds.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0041_Add-PnP-ListFileds.ps1)                                 | リスト、ライブラリに、列を追加                           |
|   ↑   |          ↑          | Read     | [0042_Get-PnP-ListFields.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0042_Get-PnP-ListFields.ps1)                                 | リスト、ライブラリに追加された列を出力                   |
|   ↑   |          ↑          | Copy     | [0043_Create-PnP-ListFieldsFromSchemaXml.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0043_Create-PnP-ListFieldsFromSchemaXml.ps1) | 取得した列情報を基に、列を作成する                       |
| 0050. |     List Items      | Create   | [0051_Add-PnP-ListItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0051_Add-PnP-ListItems.ps1)                                   | リストにアイテムを追加する                               |
|   ↑   |          ↑          | Read     | [0052_Get-PnP-ListItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0052_Get-PnP-ListItems.ps1)                                   | リストに登録されている情報を取得する                     |
|   ↑   |          ↑          | Update   | [0053_Set-PnP-ListItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0053_Set-PnP-ListItems.ps1)                                   | リストに設定されている情報を更新する                     |
|   ↑   |          ↑          | Delete   | ---                                                                                                                                                   | ---                                                      |
| 0060. |    Library Items    | Upload   | [0061_Upload-PnP-LibraryItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0061_Upload-PnP-LibraryItems.ps1)                       | ライブラリにファイルをアップロードする                   |
|   ↑   |          ↑          | Read     | [0062_Get-PnP-LibraryItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0062_Get-PnP-LibraryItems.ps1)                             | ライブラリに保存されたファイルの情報を取得する           |
|   ↑   |          ↑          | Download | [0063_Download-PnP-LibraryItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0063_Download-PnP-LibraryItems.ps1)                   | ライブラリからファイルをダウンロードする                 |
|   ↑   |          ↑          | Delete   | ---                                                                                                                                                   | ---                                                      |

#### 権限設定

|  No   |     対象     | 処理   | File                                                                                                                                        | 備考                           |
| :---: | :----------: | ------ | ------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------ |
| 0110. |     Site     | Read   | ---                                                                                                                                         | ---                            |
|   ↑   |      ↑       | Update | ---                                                                                                                                         | ---                            |
|   ↑   |      ↑       | Reset  | ---                                                                                                                                         | ---                            |
| 0120. | List/Library | Read   | [0121_Get-PnP-ListRoleAssignments.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0121_Get-PnP-ListRoleAssignments.ps1)     | リストの個別権限情報を取得     |
|   ↑   |      ↑       | Update | ---                                                                                                                                         | ---                            |
|   ↑   |      ↑       | Reset  | ---                                                                                                                                         | ---                            |
| 0130. |    Folder    | Read   | [0131_Get-PnP-FolderRoleAssignments.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0131_Get-PnP-FolderRoleAssignments.ps1) | フォルダの個別権限の情報を取得 |
|   ↑   |      ↑       | Update | ---                                                                                                                                         | ---                            |
|   ↑   |      ↑       | Reset  | ---                                                                                                                                         | ---                            |
| 0140. |     Item     | Read   | [0141_Get-PnP-ItemsRoleAssignments.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0141_Get-PnP-ItemsRoleAssignments.ps1)   | アイテムの個別権限の情報を取得 |
|   ↑   |      ↑       | Update | ---                                                                                                                                         | ---                            |
|   ↑   |      ↑       | Reset  | ---                                                                                                                                         | ---                            |

#### クラシック環境でのWebParts取得

SharePoint のクラシックUIでは、aspxページ内にWebパーツを配置できるため、配置されたWebパーツを取得する

| No    | 対象                 | File                                                                                                                                | 備考                      |
| ----- | -------------------- | ----------------------------------------------------------------------------------------------------------------------------------- | ------------------------- |
| 0210. | WebPart in Page      | [0211_Get-Classic-Page-WebParts.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0211_Get-Classic-Page-WebParts.ps1) | ページ内のWebパーツ一覧   |
| 0220. | WebPart in List Form | [0221_Get-Classic-Form-WebParts.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0221_Get-Classic-Form-WebParts.ps1) | フォーム内のWebパーツ一覧 |
| 0230. | WebPart in List View | [0231_Get-Classic-View-WebParts.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0231_Get-Classic-View-WebParts.ps1) | ビュー内のWebパーツ一覧   |

## On-Premises

| No    | 対象                 | File                                                                                                      | 備考                                 |
| ----- | -------------------- | --------------------------------------------------------------------------------------------------------- | ------------------------------------ |
| 2001. | ローカルファイル取得 | [2001_Get-FileInfo.ps1](https://github.com/winsquarejp/sample/blob/main/OnPremises/2001_Get-FileInfo.ps1) | ローカルのファイル情報取得           |
| 2002. | 共有フォルダ情報取得 | [2002_Get-FileShare.ps1](https://github.com/winsquarejp/sample/blob/main/OnPremises/)                     | 管理共有以外の共有フォルダの情報取得 |

## MSGraph

### Graph API

* Graph API を使用する際は、[Graph Explorer](https://developer.microsoft.com/en-us/graph/graph-explorer) にログインし、事前にレスポンス、APIのアクセス許可を確認する

| No    | 対象                                      | File                                                                                                                                        | 備考                                               |
| ----- | ----------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------- |
| 2501. | Microsoft 365 管理センター メッセージ取得 | [2501_Get-MessageCenter_messages.ps1](https://github.com/winsquarejp/sample/blob/main/MSGraph/GraphAPI/2501_Get-MessageCenter_messages.ps1) | Microsoft 365 管理センターからメッセージを取得する |


### PowerShell

| No    | 対象                             | File                                                                                                                      | 備考                              |
| ----- | -------------------------------- | ------------------------------------------------------------------------------------------------------------------------- | --------------------------------- |
| 2801. | MMSGraphを使ってユーザー一覧取得 | [2801_Get-EntraIdUsers.ps1](https://github.com/winsquarejp/sample/blob/main/MSGraph/PowerShell/2801_Get-EntraIdUsers.ps1) | Entra ID からユーザーの一覧を取得 |



