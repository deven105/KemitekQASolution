# COMP.B Parser Implementation for AGC

## 概述
新增了一個專門用於解析 AGC COMP.B Excel 檔案的 Parser 類別。

## 建立的檔案

### 1. ParseCompBAGCExcel.cs
**路徑**: `WeyuFileParserForSPC\Parsers\COMP.B(Excel)\ParseCompBAGCExcel.cs`

**功能說明**:
- 實作 `IDocParseType` 介面
- 讀取 Excel 第一個工作表（Sheets[1]）
- 搜尋表頭欄位：lot、Conc、WEYUPROCESS
- 處理標記為 "Y" 的資料行
- 從 lot 欄位提取批號，從 Conc 欄位提取 COMP.B 數值
- 自動識別取樣名稱（支援 1, 2, 5, 6, 10, 49）
- 處理完成後將 WEYUPROCESS 更新為處理時間
- 自動儲存 Excel 檔案

**主要方法**:
- `Parse()`: 主要解析方法
- `GetCellStringValue()`: 安全讀取字串值
- `GetCellDoubleValue()`: 安全讀取數值
- `ExtractLotNumber()`: 從字串中提取批號
- `DetermineSampleName()`: 根據批號決定取樣名稱
- `ContainsLetterAndDigit()`: 檢查字串是否包含字母和數字

**處理流程**:
1. 開啟 Excel 第一個工作表
2. 搜尋欄位位置：lot（預設第1列）、Conc（預設第2列）、WEYUPROCESS（預設第3列）
3. 逐行掃描，找出 WEYUPROCESS = "Y" 的資料
4. 從 lot 欄位提取批號
5. 從 Conc 欄位讀取數值
6. 四捨五入到小數點後 3 位
7. 建立 ParseRowData 物件
8. 更新 WEYUPROCESS 欄位為處理時間
9. 儲存 Excel 檔案

### 2. config.json
**路徑**: `WeyuFileParserForSPC\QASample\COMP.B(Excel)\config.json`

**設定內容**:
```json
{
  "EquipmentName": "COMP.B_AGC",
  "FileFormat": "Excel",
  "DataParseType": "COMPB",
  "SPCGroupName": "AGC-OQC(Analysis)",
  "IsMultiFile": false,
  "IsMatel": false,
  "IsHPLC": false,
  "IsAdj": false,
  "IsFill": false
}
```

## 修改的檔案

### FileParseService.cs
**路徑**: `WeyuFileParserForSPC\FileParseService.cs`

**變更內容**:
在 `GetExcelParseTypeFromConfig` 方法的 switch 中新增 `COMPB` case:
```csharp
case "COMPB":
    {
        excelParseType = new ParseCompBAGCExcel();
        break;
    }
```

## 資料格式

### 輸入格式
- Excel 檔案格式 (.xls, .xlsx)
- 第一個工作表包含資料
- 欄位結構（依序）：
  - **lot**（第1列）：批號欄位
  - **Conc**（第2列）：濃度數值欄位
  - **WEYUPROCESS**（第3列）：處理旗標欄位
- WEYUPROCESS 欄位值為 "Y" 的資料列會被處理

### 輸出格式
```csharp
ParseRowData
{
    ParameterName = "Component_B_濃度",
    Value = 數值（四捨五入到小數點後 3 位）,
    Unit = "",
    Lot = 批號,
    SampleName = 取樣名稱（1, 2, 5, 6, 10, 49 或空字串）,
    Result = "" （無異常）
}
```

## 取樣名稱對應

Parser 支援以下 AGC 取樣編號:
- 1, 2, 5, 6, 10, 49

取樣名稱會從批號字串的最後部分提取，例如:
- "5E281BF-1" → 取樣名稱 = "1"
- "5E281BF_2" → 取樣名稱 = "2"
- "5E281BF" → 取樣名稱 = "" (空字串)

## 使用方式

1. **將 Excel 檔案放置在設定目錄**
   - 目錄需包含 `config.json`
   - config.json 的 `DataParseType` 設為 "COMPB"

2. **檔案處理流程**
   - 系統自動偵測新增的 Excel 檔案
   - 讀取 config.json 判斷使用 ParseCompBAGCExcel
   - 掃描 WEYUPROCESS = "Y" 的資料行
   - 提取並解析資料
   - 更新 WEYUPROCESS 欄位
   - 儲存 Excel 檔案

3. **日誌記錄**
   - 處理開始: 記錄總列數
   - 找到欄位: 記錄欄位位置
   - 提取資料: 記錄批號和數值
   - 更新旗標: 記錄更新時間
   - 儲存檔案: 記錄處理筆數

## 錯誤處理

- **找不到 WEYUPROCESS 欄位**: 使用預設第 3 列
- **找不到有效數值**: 記錄警告，不產生資料
- **更新失敗**: 記錄錯誤但繼續處理其他行
- **儲存失敗**: 記錄錯誤訊息
- **解析失敗**: 記錄完整錯誤和堆疊追蹤

## 建置狀態
? 建置成功

## 測試建議

1. **正常情境測試**
   - 使用範例檔案 `COMP.B(AGC) - SAMPLE.xlsx`
   - 確認 WEYUPROCESS = "Y" 的資料正確處理
   - 驗證批號提取正確
   - 驗證數值四捨五入正確

2. **邊界條件測試**
   - 空白列
   - 缺少 WEYUPROCESS 欄位
   - 數值為空的情況
   - 批號格式不正確

3. **更新驗證**
   - 確認 WEYUPROCESS 更新為時間戳記
   - 確認 Excel 檔案正確儲存
   - 重複執行不會重複處理已處理的資料

## 注意事項

1. Parser 使用第一個工作表（`worksheet = workbook.Sheets[1]`）
2. 欄位順序：lot（第1列）、Conc（第2列）、WEYUPROCESS（第3列）
3. 參數名稱固定為 "Component_B_濃度"
4. 單位為空字串
5. 數值四捨五入到小數點後 3 位
6. 支援 AGC 特定的取樣編號（1, 2, 5, 6, 10, 49）
7. 處理完成會自動儲存 Excel，確保 Excel 程序正確關閉
