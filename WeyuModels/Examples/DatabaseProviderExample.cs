using System;
using System.Collections.Generic;
using WeyuCore_H5;
using WeyuCore_H5.Models;

namespace WeyuModels.Examples
{
    /// <summary>
    /// WeyuDBContext 多資料庫支援使用範例
    /// </summary>
    public class DatabaseProviderExample
    {
        /// <summary>
        /// 示範如何使用 SQL Server 連線
        /// </summary>
        public static void SqlServerExample()
        {
            try
            {
                // 使用預設連線 (WeYuConnection)
                using (var db = new WeyuDBContext())
                {
                    Console.WriteLine($"目前資料庫類型: {db.DatabaseProvider}");
                    
                    // 執行查詢
                    var result = db.QueryList<dynamic>("SELECT TOP 1 * FROM INFORMATION_SCHEMA.TABLES");
                    Console.WriteLine($"查詢到 {result.Count} 筆資料");
                }

                // 使用指定的 SQL Server 連線名稱
                using (var db = new WeyuDBContext("WeYuConnection"))
                {
                    Console.WriteLine($"使用指定連線，資料庫類型: {db.DatabaseProvider}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"SQL Server 連線錯誤: {ex.Message}");
            }
        }

        /// <summary>
        /// 示範如何使用 Oracle 連線
        /// </summary>
        public static void OracleExample()
        {
            try
            {
                // 使用 Oracle 連線名稱 (需要在 config 中設定)
                using (var db = new WeyuDBContext("OracleConnection"))
                {
                    Console.WriteLine($"目前資料庫類型: {db.DatabaseProvider}");
                    
                    // Oracle 查詢範例
                    var result = db.QueryList<dynamic>("SELECT * FROM USER_TABLES WHERE ROWNUM <= 1");
                    Console.WriteLine($"查詢到 {result.Count} 筆資料");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Oracle 連線錯誤: {ex.Message}");
                Console.WriteLine("請確認：");
                Console.WriteLine("1. App.config 中有設定 OracleConnection 連線字串");
                Console.WriteLine("2. 已安裝 Oracle.ManagedDataAccess 或 Oracle.DataAccess 套件");
                Console.WriteLine("3. Oracle 資料庫服務正在執行");
            }
        }

        /// <summary>
        /// 示範使用完整連線字串
        /// </summary>
        public static void DirectConnectionStringExample()
        {
            try
            {
                // 直接使用連線字串 (預設為 SQL Server)
                string sqlServerConnStr = "Data Source=localhost;Initial Catalog=tempdb;Integrated Security=true;";
                using (var db = new WeyuDBContext(sqlServerConnStr))
                {
                    Console.WriteLine($"直接連線字串，資料庫類型: {db.DatabaseProvider}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"直接連線字串錯誤: {ex.Message}");
            }
        }

        /// <summary>
        /// 示範參數查詢在不同資料庫中的使用
        /// </summary>
        public static void ParameterQueryExample()
        {
            try
            {
                // SQL Server 參數查詢
                using (var sqlDb = new WeyuDBContext("WeYuConnection"))
                {
                    if (sqlDb.DatabaseProvider == DatabaseProvider.SqlServer)
                    {
                        var result = sqlDb.QueryList<dynamic>(
                            "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_TYPE = @tableType",
                            new { tableType = "BASE TABLE" }
                        );
                        Console.WriteLine($"SQL Server 查詢到 {result.Count} 個基礎資料表");
                    }
                }

                // Oracle 參數查詢 (如果有設定 Oracle 連線)
                try
                {
                    using (var oracleDb = new WeyuDBContext("OracleConnection"))
                    {
                        if (oracleDb.DatabaseProvider == DatabaseProvider.Oracle)
                        {
                            var result = oracleDb.QueryList<dynamic>(
                                "SELECT TABLE_NAME FROM USER_TABLES WHERE TABLE_NAME LIKE @pattern",
                                new { pattern = "%TEST%" }
                            );
                            Console.WriteLine($"Oracle 查詢到 {result.Count} 個包含 TEST 的資料表");
                        }
                    }
                }
                catch
                {
                    Console.WriteLine("Oracle 連線未設定或無法連線");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"參數查詢錯誤: {ex.Message}");
            }
        }

        /// <summary>
        /// 示範工廠方法的使用
        /// </summary>
        public static void FactoryMethodExample()
        {
            try
            {
                // 使用工廠方法建立實例
                var db = WeyuDBContext.CretaeInstance("WeYuConnection");
                Console.WriteLine($"工廠方法建立，資料庫類型: {db.DatabaseProvider}");
                
                // 記得釋放資源
                db.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"工廠方法錯誤: {ex.Message}");
            }
        }

        /// <summary>
        /// 執行所有範例
        /// </summary>
        public static void RunAllExamples()
        {
            Console.WriteLine("=== WeyuDBContext 多資料庫支援範例 ===");
            Console.WriteLine();

            Console.WriteLine("1. SQL Server 範例:");
            SqlServerExample();
            Console.WriteLine();

            Console.WriteLine("2. Oracle 範例:");
            OracleExample();
            Console.WriteLine();

            Console.WriteLine("3. 直接連線字串範例:");
            DirectConnectionStringExample();
            Console.WriteLine();

            Console.WriteLine("4. 參數查詢範例:");
            ParameterQueryExample();
            Console.WriteLine();

            Console.WriteLine("5. 工廠方法範例:");
            FactoryMethodExample();
            Console.WriteLine();

            Console.WriteLine("=== 範例執行完成 ===");
        }
    }
}