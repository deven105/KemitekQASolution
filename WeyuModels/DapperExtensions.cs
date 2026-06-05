using System;
using System.Data;
using System.Linq;
using System.Reflection;
using System.Collections.Generic;
using Dapper;
using WeyuCore_H5.Models;
using System.ComponentModel.DataAnnotations;
using WeyuCore_H5;
using System.ComponentModel.DataAnnotations.Schema; 

/// <summary>
/// 提供 Dapper 擴充方法，支援基本的資料庫操作功能。
/// </summary>
public static class DapperExtensions
{
    /// <summary>
    /// 插入一筆資料到資料庫。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <param name="db">資料庫上下文。</param>
    /// <param name="entity">要插入的資料實體。</param>
    /// <returns>受影響的資料列數。</returns>
    public static int Insert<T>(this WeyuDBContext db, T entity) where T : BaseModel
    {
        var (sql, parameters) = GenerateInsertSql(entity);
        try
        {
            var result = db.Execute(sql, parameters);
            db.InsertLog(entity, "INSERT");
            return result;
        }
        catch (Exception ex)
        {
            WeyuLogger<T>.Error($"Insert<{typeof(T).Name}> 發生錯誤:\nSQL: {sql}", ex);
            throw;
        }
        
    }


    /// <summary>
    /// 更新資料庫中的一筆資料。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <param name="db">資料庫上下文。</param>
    /// <param name="entity">要更新的資料實體。</param>
    /// <returns>受影響的資料列數。</returns>
    public static int Update<T>(this WeyuDBContext db, T entity) where T : BaseModel
    {
        var sql = GenerateUpdateSql<T>();
        try
        {
            var result = db.Connection.Execute(sql, entity);
            db.InsertLog(entity, "UPDATE");
            return result;
        }
        catch (Exception ex)
        {
            WeyuLogger<T>.Error($"Update<{typeof(T).Name}> 發生錯誤:\nSQL: {sql}", ex);
            throw;
        }
    }

    /// <summary>
    /// 根據指定的實體模型，自動產生 WHERE 條件字串與對應的參數（支援複合主鍵）。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <param name="entity">要操作的實體資料。</param>
    /// <returns>包含 WHERE 條件字串與 DynamicParameters 的元組。</returns>
    private static (string whereClause, object parameters) BuildPrimaryKeyCondition<T>(T entity) where T : BaseModel
    {
        var props = typeof(T).GetProperties()
            .Where(p => p.GetCustomAttributes(typeof(KeyAttribute), false).Any())
            .ToList();

        if (!props.Any())
            throw new Exception($"類別 {typeof(T).Name} 未設定 [Key] 屬性");

        var param = new DynamicParameters();
        var conditions = new List<string>();

        foreach (var prop in props)
        {
            var col = BaseModel.GetColumnName(prop);
            var val = prop.GetValue(entity);
            if (val == null) throw new Exception($"主鍵欄位 {col} 的值為 null");

            param.Add(col, val);
            conditions.Add($"{col} = @{col}");
        }

        return (string.Join(" AND ", conditions), param);
    }


    /// <summary>
    /// 根據指定的實體資料刪除對應的資料列，並寫入 LOG 表（若有定義 LogTable）。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <param name="db">資料庫操作物件。</param>
    /// <param name="entity">要刪除的實體物件。</param>
    /// <returns>受影響的資料列數。</returns>
    public static int Delete<T>(this WeyuDBContext db, T entity) where T : BaseModel
    {
        var table = BaseModel.GetTableName<T>();
        var (whereClause, parameters) = BuildPrimaryKeyCondition(entity);

        var sql = $"DELETE FROM {table} WHERE {whereClause};";
        try
        {
            var result = db.Connection.Execute(sql, parameters);
            db.InsertLog(entity, "DELETE");
            return result;
        }
        catch (Exception ex)
        {
            WeyuLogger<T>.Error($"Delete<{typeof(T).Name}> 發生錯誤:\nSQL: {sql}", ex);
            throw;
        }
    }

    /// <summary>
    /// 批次刪除多筆資料，並逐筆寫入 LOG 表（若模型有指定 LogTable）。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <param name="db">資料庫操作物件。</param>
    /// <param name="entities">要刪除的多筆資料集合。</param>
    /// <returns>總共受影響的資料列數。</returns>
    public static int DeleteMany<T>(this WeyuDBContext db, IEnumerable<T> entities) where T : BaseModel
    {
        int total = 0;
        foreach (var entity in entities)
        {
            total += db.Delete(entity); // 單筆刪除 + Log
        }
        return total;
    }

    /// <summary>
    /// 根據指定條件的 WHERE 子句刪除資料（不寫入 LOG）。
    /// 適用於條件式刪除且不需要保留刪除內容記錄的情境。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <param name="db">資料庫操作物件。</param>
    /// <param name="whereSql">WHERE 條件語句（不含 "WHERE" 關鍵字）。</param>
    /// <param name="parameters">查詢參數物件。</param>
    /// <returns>受影響的資料列數。</returns>
    public static int DeleteByCondition<T>(this WeyuDBContext db, string whereSql, object parameters = null) where T : BaseModel
    {
        var table = BaseModel.GetTableName<T>();
        var sql = $"DELETE FROM {table} WHERE {whereSql};";
        return db.Execute(sql, parameters);
    }


    /// <summary>
    /// 取得資料庫中所有資料。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <param name="db">資料庫上下文。</param>
    /// <returns>資料模型的集合。</returns>
    public static IEnumerable<T> GetAll<T>(this WeyuDBContext db) where T : BaseModel
    {
        string sql = GenerateSelectSql<T>();
        return db.Connection.Query<T>(sql);
    }

    /// <summary>
    /// 產生 SELECT SQL 語句。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <returns>SELECT SQL 語句。</returns>
    private static string GenerateSelectSql<T>() where T : BaseModel
    {
        var tableName = BaseModel.GetTableName<T>();
        var columns = string.Join(", ", typeof(T).GetProperties()
            .Select(p => BaseModel.GetColumnName(p)));
        return $"SELECT {columns}, * FROM {tableName};";
    }

    /// <summary>
    /// 產生 INSERT SQL 語句及參數。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <param name="entity">要插入的資料實體。</param>
    /// <returns>包含 SQL 語句及參數的元組。</returns>
    private static (string sql, object parameters) GenerateInsertSql<T>(T entity) where T : BaseModel
    {
        var tableName = BaseModel.GetTableName<T>();
        var type = typeof(T);
        var columns = new List<string>();
        var paramDict = new Dictionary<string, object>();

        foreach (var prop in type.GetProperties())
        {
            if (!prop.GetCustomAttributes(typeof(ColumnAttribute), false).Any())
                continue;
            
            // 排除 Identity 欄位
            var dbGenAttr = prop.GetCustomAttribute<DatabaseGeneratedAttribute>();
            if (dbGenAttr != null && dbGenAttr.DatabaseGeneratedOption == DatabaseGeneratedOption.Identity)
                continue;
            var value = prop.GetValue(entity);
            if (value == null)
                continue;

            var columnName = BaseModel.GetColumnName(prop);
            columns.Add(columnName);
            paramDict.Add(columnName, value);
        }

        if (!columns.Any())
            throw new Exception("沒有可以插入的欄位");

        var columnsSql = string.Join(", ", columns);
        var valuesSql = string.Join(", ", columns.Select(c => $"@{c}"));
        var sql = $"INSERT INTO {tableName} ({columnsSql}) VALUES ({valuesSql});";

        return (sql, paramDict);
    }

    /// <summary>
    /// 產生 UPDATE SQL 語句。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <returns>UPDATE SQL 語句。</returns>
    private static string GenerateUpdateSql<T>() where T : BaseModel
    {
        var tableName = BaseModel.GetTableName<T>();
        var keyProp = typeof(T).GetProperties().FirstOrDefault(p => p.GetCustomAttributes(typeof(KeyAttribute), false).Any());
        var keyColumn = BaseModel.GetColumnName(keyProp);

        var properties = typeof(T).GetProperties()
                   .Where(p => !p.GetCustomAttributes(typeof(KeyAttribute), false).Any() &&
                               !p.GetCustomAttributes(typeof(NotMappedAttribute), false).Any())
                   .Select(p => $"{BaseModel.GetColumnName(p)} = @{p.Name}");

        return $"UPDATE {tableName} SET {string.Join(", ", properties)} WHERE {keyColumn} = @{keyProp.Name};";
    }

    /// <summary>
    /// 產生 DELETE SQL 語句。
    /// </summary>
    /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
    /// <returns>DELETE SQL 語句。</returns>
    private static string GenerateDeleteSql<T>() where T : BaseModel
    {
        var tableName = BaseModel.GetTableName<T>();
        var keyProp = typeof(T).GetProperties().FirstOrDefault(p => p.GetCustomAttributes(typeof(KeyAttribute), false).Any());
        var keyColumn = BaseModel.GetColumnName(keyProp);

        return $"DELETE FROM {tableName} WHERE {keyColumn} = @{keyProp.Name};";
    }

    /// <summary>
    /// 安全地將物件轉換為字串。
    /// </summary>
    /// <param name="obj">要轉換的物件。</param>
    /// <returns>物件的字串表示，若為 null 則回傳空字串。</returns>
    public static string ToStringSafe(this object obj)
    {
        return obj?.ToString() ?? string.Empty;
    }
    private static void InsertLog<T>(this WeyuDBContext db, T entity, string action) where T : BaseModel
    {
        var logTable = BaseModel.GetLogTableName<T>();
        if (string.IsNullOrWhiteSpace(logTable))
            return;

        var props = typeof(T).GetProperties()
            .Where(p => p.GetCustomAttribute<ColumnAttribute>() != null)
            .ToList();

        var logColumns = new List<string> { "LOG_TIME", "LOG_ACTION" };
        var logValues = new List<string> { "@LOG_TIME", "@LOG_ACTION" };
        var parameters = new DynamicParameters();
        parameters.Add("LOG_TIME", DateTime.Now);
        parameters.Add("LOG_ACTION", action);

        foreach (var prop in props)
        {
            var columnName = BaseModel.GetColumnName(prop);
            logColumns.Add(columnName);
            logValues.Add("@" + columnName);
            var value = prop.GetValue(entity);
            parameters.Add(columnName, value == DBNull.Value ? null : value);
        }

        var sql = $"INSERT INTO {logTable} ({string.Join(", ", logColumns)}) VALUES ({string.Join(", ", logValues)});";
        db.Execute(sql, parameters);
    }

}
