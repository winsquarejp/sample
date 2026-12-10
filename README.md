# いろいろなサンプル

## 注意事項

**PowerShell のファイルは UTF8 with BOMで保存してください**

## PowerShell

### SharePoint

|  No   |        対象         | 処理     | File                                                                                                                                                  | 備考                     |
| :---: | :-----------------: | :------- | ----------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------ |
| 0010. |        Site         | Create   | ---                                                                                                                                                   | ---                      |
|   ↑   |          ↑          | Read     | [0012_Get-PnP-Site.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0012_Get-PnP-Site.ps1)                                             | ---                      |
| 0020. |        List         | Create   | ---                                                                                                                                                   | ---                      |
|   ↑   |          ↑          | Read     | [0022_Get-PnP-List.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0022_Get-PnP-List.ps1)                                             | ---                      |
|   ↑   |          ↑          | Update   | ---                                                                                                                                                   | ---                      |
|   ↑   |          ↑          | Delete   | ---                                                                                                                                                   | ---                      |
| 0030. |       Library       | Create   | ---                                                                                                                                                   | ---                      |
|   ↑   |          ↑          | Read     | [0022_Get-PnP-List.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0022_Get-PnP-List.ps1)                                             | リストに対する処理と同一 |
|   ↑   |          ↑          | Update   | ---                                                                                                                                                   | ---                      |
|   ↑   |          ↑          | Delete   | ---                                                                                                                                                   | ---                      |
| 0040. | List/Library Column | Create   | [0041_Add-PnP-ListFileds.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0041_Add-PnP-ListFileds.ps1)                                 | ---                      |
|   ↑   |          ↑          | Read     | [0042_Get-PnP-ListFields.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0042_Get-PnP-ListFields.ps1)                                 | ---                      |
|   ↑   |          ↑          | Copy     | [0043_Create-PnP-ListFieldsFromSchemaXml.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0043_Create-PnP-ListFieldsFromSchemaXml.ps1) | ---                      |
| 0050. |     List Items      | Create   | [0051_Add-PnP-ListItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0051_Add-PnP-ListItems.ps1)                                   | ---                      |
|   ↑   |          ↑          | Read     | [0052_Get-PnP-ListItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0052_Get-PnP-ListItems.ps1)                                   | ---                      |
|   ↑   |          ↑          | Update   | [0053_Set-PnP-ListItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0053_Set-PnP-ListItems.ps1)                                   | ---                      |
|   ↑   |          ↑          | Delete   | ---                                                                                                                                                   | ---                      |
| 0060. |    Library Items    | Upload   | [0061_Upload-PnP-LibraryItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0061_Upload-PnP-LibraryItems.ps1)                       | ---                      |
|   ↑   |          ↑          | Read     | [0062_Get-PnP-LibraryItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0062_Get-PnP-LibraryItems.ps1)                             | ---                      |
|   ↑   |          ↑          | Download | [0063_Download-PnP-LibraryItems.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0063_Download-PnP-LibraryItems.ps1)                   | ---                      |
|   ↑   |          ↑          | Delete   | ---                                                                                                                                                   | ---                      |

#### 権限設定

|  No   |     対象     | 処理   | File                                                                                                                                        | 備考 |
| :---: | :----------: | ------ | ------------------------------------------------------------------------------------------------------------------------------------------- | ---- |
| 0110. |     Site     | Read   | ---                                                                                                                                         | ---  |
|   ↑   |      ↑       | Update | ---                                                                                                                                         | ---  |
|   ↑   |      ↑       | Reset  | ---                                                                                                                                         | ---  |
| 0120. | List/Library | Read   | [0121_Get-PnP-ListRoleAssignments.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0121_Get-PnP-ListRoleAssignments.ps1)     | ---  |
|   ↑   |      ↑       | Update | ---                                                                                                                                         | ---  |
|   ↑   |      ↑       | Reset  | ---                                                                                                                                         | ---  |
| 0130. |    Folder    | Read   | [0131_Get-PnP-FolderRoleAssignments.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0131_Get-PnP-FolderRoleAssignments.ps1) | ---  |
|   ↑   |      ↑       | Update | ---                                                                                                                                         | ---  |
|   ↑   |      ↑       | Reset  | ---                                                                                                                                         | ---  |
| 0140. |     Item     | Read   | [0141_Get-PnP-ItemsRoleAssignments.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0141_Get-PnP-ItemsRoleAssignments.ps1)   | ---  |
|   ↑   |      ↑       | Update | ---                                                                                                                                         | ---  |
|   ↑   |      ↑       | Reset  | ---                                                                                                                                         | ---  |

#### クラシック環境でのWebParts取得

| No    | 対象                 | Read                                                                                                                                |
| ----- | -------------------- | ----------------------------------------------------------------------------------------------------------------------------------- |
| 0210. | WebPart in Page      | [0211_Get-Classic-Page-WebParts.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0211_Get-Classic-Page-WebParts.ps1) |
| 0220. | WebPart in List Form | [0221_Get-Classic-Form-WebParts.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0221_Get-Classic-Form-WebParts.ps1) |
| 0230. | WebPart in List View | [0231_Get-Classic-View-WebParts.ps1](https://github.com/winsquarejp/sample/blob/main/SharePoint/0231_Get-Classic-View-WebParts.ps1) |

### On-Premises





