# KemitekQASolution

這個倉庫收錄了 Kemitek 的品質保證 (QA) 相關專案，整體以 .NET Framework 為核心，使用 Visual Studio 2022 管理。

## 專案內容

- **KemitekQAWeb** – ASP.NET WebForms 網站，用於處理日常 QA 流程。
- **WeyuDbCoreAPI** – 提供 QA 資料與服務的 Web API。
- **WeyuSPCApp** – 桌面托盤應用程式，負責上傳 SPC 檔案。
- **WeyuFileParserForSPC** – 解析量測檔案並轉換為 SPC 格式的工具與函式庫。
- **WeyuModels** – 共用資料模型與記錄器等輔助程式碼。
- **NiceLabelWPFClient** – 用於標籤列印的 WPF 用戶端。

## 建置方式

1. 安裝 Visual Studio 2022（或更新版本），並勾選 **.NET Framework** 開發工作負載。
2. 開啟 `KemitekQASolution.sln`。
3. 若出現提示請還原 NuGet 套件。
4. 選擇需要的組態並建置整個解決方案。

亦可在命令列使用 `msbuild`：

```sh
msbuild KemitekQASolution.sln /t:Restore,Build /p:Configuration=Release
```

## 執行方式

- **KemitekQAWeb** 與 **WeyuDbCoreAPI** 為 Web 專案，可在 Visual Studio 中設定為啟動專案，透過 IIS Express 或其他 Web 伺服器執行。
- **WeyuSPCApp** 與 **NiceLabelWPFClient** 為 Windows 桌面應用程式，可直接在 Visual Studio 中建置並執行。

## License

各檔案如有授權資訊請參考其標頭說明。

### 第三方工具授權

本系統使用開源工具 GhostXPS（gxps.exe）作為 .oxps → .pdf 的轉換元件。
該工具依據 GNU General Public License v3 (GPLv3) 授權條款使用。
詳細授權內容請參見 https://www.gnu.org/licenses/gpl-3.0.html
