# WeyuDBContext 多資料庫支援說明

## 概述
WeyuDBContext 現在支援多種資料庫提供者，包括 SQL Server 和 Oracle。系統會根據連線字串設定中的 `providerName` 自動選擇對應的資料庫連線類型。

## 支援的資料庫提供者

### SQL Server
- `System.Data.SqlClient`
- `Microsoft.Data.SqlClient`

### Oracle
- `Oracle.ManagedDataAccess.Client`
- `Oracle.DataAccess.Client`
- `System.Data.OracleClient` (已過時，不建議使用)

## 設定範例

### App.config / Web.config 設定

```xml
<connectionStrings>
    <!-- SQL Server 連線 -->
    <add name="SqlServerConnection" 
         providerName="System.Data.SqlClient" 
         connectionString="Data Source=server;Initial Catalog=database;User ID=user;Password=password;" />
    
    <!-- Oracle 連線 (使用 Oracle.ManagedDataAccess) -->
    <add name="OracleConnection" 
         providerName="Oracle.ManagedDataAccess.Client" 
         connectionString="Data Source=localhost:1521/XE;User Id=hr;Password=password;" />
    
    <!-- Oracle 連線 (使用 Oracle.DataAccess) -->
    <add name="OracleConnection2" 
         providerName="Oracle.DataAccess.Client" 
         connectionString="Data Source=myserver:1521/ORCL;User Id=myuser;Password=mypassword;" />
</connectionStrings>
```

## 使用方式

### 1. 使用預設連線 (WeYuConnection)
```csharp
using (var db = new WeyuDBContext())
{
    // 使用預設的 WeYuConnection 連線
    var result = db.QueryList<MyModel>("SELECT * FROM MyTable");
}
```

### 2. 使用指定的連線名稱
```csharp
// 使用 SQL Server 連線
using (var db = new WeyuDBContext("SqlServerConnection"))
{
    var result = db.QueryList<MyModel>("SELECT * FROM MyTable WHERE Id = @Id", new { Id = 1 });
}

// 使用 Oracle 連線
using (var db = new WeyuDBContext("OracleConnection"))
{
    // 注意：Oracle 使用 : 作為參數前置字元，但 WeyuDBContext 會自動處理
    var result = db.QueryList<MyModel>("SELECT * FROM MyTable WHERE Id = @Id", new { Id = 1 });
}
```

### 3. 使用完整連線字串
```csharp
// 直接傳入完整連線字串（預設為 SQL Server）
string connStr = "Data Source=server;Initial Catalog=database;User ID=user;Password=password;";
using (var db = new WeyuDBContext(connStr))
{
    var result = db.QueryList<MyModel>("SELECT * FROM MyTable");
}
```

### 4. 使用工廠方法
```csharp
// 使用 CreateInstance 方法
var db = WeyuDBContext.CretaeInstance("OracleConnection");
var result = db.QueryList<MyModel>("SELECT * FROM MyTable");
db.Dispose(); // 別忘記釋放資源
```

## 參數處理
系統會自動處理不同資料庫的參數前置字元：
- SQL Server: `@parameterName`
- Oracle: `:parameterName`

您在程式碼中統一使用 `@` 前置字元即可，系統會自動轉換。

## 必要的 NuGet 套件

### SQL Server (預設已包含)
- System.Data.SqlClient (內建於 .NET Framework)
- Microsoft.Data.SqlClient (可選的新版本)

### Oracle
您需要安裝其中一個 Oracle 提供者：

```powershell
# 推薦使用 Oracle.ManagedDataAccess (不需要 Oracle Client)
Install-Package Oracle.ManagedDataAccess

# 或者使用 Oracle.DataAccess (需要 Oracle Client)
Install-Package Oracle.DataAccess
```

## 注意事項

1. **Oracle 套件**: 使用 Oracle 連線時，請確保已安裝對應的 Oracle 資料提供者套件。
2. **參數命名**: 建議在 SQL 語句中使用 `@` 前置字元，系統會自動轉換為目標資料庫的格式。
3. **SQL 語法差異**: 不同資料庫的 SQL 語法可能有差異，請確保您的 SQL 語句與目標資料庫相容。
4. **連線字串格式**: Oracle 和 SQL Server 的連線字串格式不同，請參考各自的文件。

## 檢查當前使用的資料庫類型

```csharp
using (var db = new WeyuDBContext("OracleConnection"))
{
    Console.WriteLine($"目前使用的資料庫類型: {db.DatabaseProvider}");
    // 輸出: 目前使用的資料庫類型: Oracle
}
```