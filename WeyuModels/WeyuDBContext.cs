using System;
using System.Data;
using System.Data.SqlClient;
using System.Configuration;
using System.Linq;
using System.Transactions;
using Dapper;
using System.Collections.Generic;
using WeyuCore_H5.Models;
using WeyuModels;

namespace WeyuCore_H5
{
    /// <summary>
    /// 資料庫提供者類型列舉
    /// </summary>
    public enum DatabaseProvider
    {
        SqlServer,
        Oracle
    }

    /// <summary>
    /// 資料庫連線工廠，根據 provider 建立對應的連線物件
    /// </summary>
    public static class DbConnectionFactory
    {
        /// <summary>
        /// 根據連線字串和提供者名稱建立資料庫連線
        /// </summary>
        /// <param name="connectionString">連線字串</param>
        /// <param name="providerName">提供者名稱</param>
        /// <returns>資料庫連線物件</returns>
        public static IDbConnection CreateConnection(string connectionString, string providerName)
        {
            switch (GetDatabaseProvider(providerName))
            {
                case DatabaseProvider.SqlServer:
                    return new SqlConnection(connectionString);
                case DatabaseProvider.Oracle:
                    // 使用反射來建立 Oracle 連線，避免直接相依 Oracle 套件
                    return CreateOracleConnection(connectionString);
                default:
                    throw new NotSupportedException($"不支援的資料庫提供者: {providerName}");
            }
        }

        /// <summary>
        /// 根據提供者名稱取得資料庫提供者類型
        /// </summary>
        /// <param name="providerName">提供者名稱</param>
        /// <returns>資料庫提供者類型</returns>
        private static DatabaseProvider GetDatabaseProvider(string providerName)
        {
            if (string.IsNullOrWhiteSpace(providerName))
                return DatabaseProvider.SqlServer; // 預設為 SQL Server

            switch (providerName.ToLowerInvariant())
            {
                case "system.data.sqlclient":
                case "microsoft.data.sqlclient":
                    return DatabaseProvider.SqlServer;
                case "oracle.manageddataaccess.client":
                case "oracle.dataaccess.client":
                case "system.data.oracleclient":
                    return DatabaseProvider.Oracle;
                default:
                    return DatabaseProvider.SqlServer; // 預設為 SQL Server
            }
        }

        /// <summary>
        /// 使用反射建立 Oracle 連線物件
        /// </summary>
        /// <param name="connectionString">連線字串</param>
        /// <returns>Oracle 連線物件</returns>
        private static IDbConnection CreateOracleConnection(string connectionString)
        {
            try
            {
                // 嘗試使用 Oracle.ManagedDataAccess
                var oracleAssembly = System.Reflection.Assembly.Load("Oracle.ManagedDataAccess");
                var oracleConnectionType = oracleAssembly.GetType("Oracle.ManagedDataAccess.Client.OracleConnection");
                
                if (oracleConnectionType != null)
                {
                    return (IDbConnection)Activator.CreateInstance(oracleConnectionType, connectionString);
                }
            }
            catch
            {
                // 如果載入失敗，嘗試其他 Oracle 提供者
            }

            try
            {
                // 嘗試使用 Oracle.DataAccess
                var oracleAssembly = System.Reflection.Assembly.Load("Oracle.DataAccess");
                var oracleConnectionType = oracleAssembly.GetType("Oracle.DataAccess.Client.OracleConnection");
                
                if (oracleConnectionType != null)
                {
                    return (IDbConnection)Activator.CreateInstance(oracleConnectionType, connectionString);
                }
            }
            catch
            {
                // 繼續嘗試其他提供者
            }
            try
            {
                // 嘗試使用 System.Data.OracleClient
                var oracleAssembly = System.Reflection.Assembly.Load("System.Data.OracleClient");
                var oracleConnectionType = oracleAssembly.GetType("System.Data.OracleClient.OracleConnection");
                
                if (oracleConnectionType != null)
                {
                    return (IDbConnection)Activator.CreateInstance(oracleConnectionType, connectionString);
                }
            }
            catch
            {
                // 如果載入失敗，拋出例外
            }
            throw new InvalidOperationException("找不到 Oracle 資料提供者。請確認已安裝 Oracle.ManagedDataAccess 或 Oracle.DataAccess 套件。");
        }
    }

    /// <summary>
    /// 資料庫操作的上下文類別，提供基本的資料庫操作功能。
    /// </summary>
    public class WeyuDBContext : IDisposable
    {
        private readonly IDbConnection _connection;
        private readonly DatabaseProvider _databaseProvider;
        private bool _disposed;

        /// <summary>
        /// 取得資料庫連線物件。
        /// </summary>
        public IDbConnection Connection => _connection;

        /// <summary>
        /// 取得資料庫提供者類型。
        /// </summary>
        public DatabaseProvider DatabaseProvider => _databaseProvider;

        /// <summary>
        /// 取得預設的資料庫連線字串和提供者資訊。
        /// </summary>
        /// <returns>包含連線字串和提供者名稱的元組。</returns>
        /// <exception cref="Exception">當找不到連線字串時拋出例外。</exception>
        private static (string connectionString, string providerName) GetDefaultConnectionInfo()
        {
            var connectionStringSettings = ConfigurationManager.ConnectionStrings["WeYuConnection"];
            if (connectionStringSettings == null || string.IsNullOrEmpty(connectionStringSettings.ConnectionString))
                throw new Exception("找不到 WeYuConnection 連線字串，請確認 App.config 或 Web.config 設定");

            return (connectionStringSettings.ConnectionString, connectionStringSettings.ProviderName ?? "System.Data.SqlClient");
        }

        /// <summary>
        /// 初始化 WeyuDBContext 類別，並建立資料庫連線。
        /// </summary>
        /// <param name="connection">可選的連線字串或連線名稱，若為 null 則使用預設連線字串。</param>
        public WeyuDBContext(string connection = null)
        {
            try
            {
                string connStr;
                string providerName;

                // 判斷傳進來的是 "名稱" 還是完整的連線字串
                if (string.IsNullOrWhiteSpace(connection))
                {
                    // 預設連線名稱
                    (connStr, providerName) = GetDefaultConnectionInfo();
                }
                else if (IsConnectionStringName(connection))
                {
                    (connStr, providerName) = GetConnectionInfoFromConfig(connection);
                }
                else
                {
                    connStr = connection; // 直接是完整連線字串
                    providerName = "System.Data.SqlClient"; // 預設為 SQL Server
                }

                // 根據提供者建立對應的連線
                _connection = DbConnectionFactory.CreateConnection(connStr, providerName);
                _databaseProvider = GetDatabaseProviderFromName(providerName);
                
                EnsureConnectionOpen(); // 如果你使用延遲連線可拿掉
            }
            catch (Exception ex)
            {
                WeyuLogger<WeyuDBContext>.Error($"初始化 DBContext 時失敗（來源：{connection ?? "預設"}）", ex);
                throw;
            }
        }

        /// <summary>
        /// 產生 WeyuDBContext 類別，並建立資料庫連線。
        /// </summary>
        /// <param name="connectionString">可選的連線字串，若為 null 則使用預設連線字串。如果設定中沒有，則表示為一般連線字串</param>
        public static WeyuDBContext CretaeInstance(string connectionString = null)
        {
            try
            {
                var context = new WeyuDBContext(connectionString);
                return context;
            }
            catch (Exception ex)
            {
                WeyuLogger<WeyuDBContext>.Error($"初始化 DBContext 時失敗（來源：{connectionString ?? "預設"}）", ex);
                throw;
            }
        }

        /// <summary>
        /// 從設定檔取得連線字串和提供者資訊
        /// </summary>
        /// <param name="name">連線字串名稱</param>
        /// <returns>包含連線字串和提供者名稱的元組</returns>
        private static (string connectionString, string providerName) GetConnectionInfoFromConfig(string name)
        {
            var connectionStringSettings = ConfigurationManager.ConnectionStrings[name];

            if (connectionStringSettings == null || string.IsNullOrWhiteSpace(connectionStringSettings.ConnectionString))
            {
                throw new Exception($"找不到連線字串設定：{name}，請確認 App.config 或 Web.config 的 <connectionStrings> 區段");
            }

            return (connectionStringSettings.ConnectionString, connectionStringSettings.ProviderName ?? "System.Data.SqlClient");
        }

        /// <summary>
        /// 檢查是否為連線字串名稱
        /// </summary>
        /// <param name="connection">連線字串或名稱</param>
        /// <returns>是否為連線字串名稱</returns>
        private static bool IsConnectionStringName(string connection)
        {
            return ConfigurationManager.ConnectionStrings[connection] != null;
        }

        /// <summary>
        /// 根據提供者名稱取得資料庫提供者類型
        /// </summary>
        /// <param name="providerName">提供者名稱</param>
        /// <returns>資料庫提供者類型</returns>
        private static DatabaseProvider GetDatabaseProviderFromName(string providerName)
        {
            if (string.IsNullOrWhiteSpace(providerName))
                return DatabaseProvider.SqlServer;

            switch (providerName.ToLowerInvariant())
            {
                case "oracle.manageddataaccess.client":
                case "oracle.dataaccess.client":
                case "system.data.oracleclient":
                    return DatabaseProvider.Oracle;
                default:
                    return DatabaseProvider.SqlServer;
            }
        }

        /// <summary>
        /// 根據資料庫提供者取得參數前置字元
        /// </summary>
        /// <returns>參數前置字元</returns>
        private string GetParameterPrefix()
        {
            return _databaseProvider == DatabaseProvider.Oracle ? ":" : "@";
        }

        /// <summary>
        /// 確保資料庫連線已開啟。
        /// </summary>
        private void EnsureConnectionOpen()
        {
            if (_connection.State != ConnectionState.Open)
                _connection.Open();
        }

        /// <summary>
        /// 確保資料庫連線已關閉。
        /// </summary>
        private void EnsureConnectionClosed()
        {
            if (_connection.State != ConnectionState.Closed)
                _connection.Close();
        }

        /// <summary>
        /// 執行 Insert/Update/Delete 操作（需要交易）。
        /// </summary>
        /// <param name="sql">SQL 語句。</param>
        /// <param name="parameters">參數物件。</param>
        /// <returns>受影響的資料列數。</returns>
        public int Execute(string sql, object parameters = null)
        {
            bool hasExternalTransaction = Transaction.Current != null;

            try
            {
                EnsureConnectionOpen();

                if (hasExternalTransaction)
                {
                    // 外部 TransactionScope 控制
                    return _connection.Execute(sql, parameters);
                }
                else
                {
                    // 自己短暫開一個交易
                    using (var transaction = _connection.BeginTransaction())
                    {
                        try
                        {
                            var result = _connection.Execute(sql, parameters, transaction);
                            transaction.Commit();
                            return result;
                        }
                        catch (Exception ex)
                        {
                            transaction.Rollback();
                            SqlErrorLogger.LogSqlError(sql, parameters, ex, "Execute");
                            throw;
                        }
                    }
                }
            }
            finally
            {
                EnsureConnectionClosed();
            }
        }
        /// <summary>
        /// 執行多筆 SQL 指令（Insert/Update/Delete），每筆 SQL 可對應不同參數，整體在一個交易中執行。
        /// </summary>
        /// <param name="sqlList">SQL 語句集合。</param>
        /// <param name="paramList">對應的參數集合。</param>
        /// <returns>受影響的總資料列數。</returns>
        public int ExecuteBatch(List<string> sqlList, List<object> paramList)
        {
            if (sqlList == null || paramList == null || sqlList.Count != paramList.Count)
                throw new ArgumentException("SQL 與參數數量不一致");

            bool hasExternalTransaction = Transaction.Current != null;
            int totalAffected = 0;

            try
            {
                EnsureConnectionOpen();

                if (hasExternalTransaction)
                {
                    for (int i = 0; i < sqlList.Count; i++)
                    {
                        totalAffected += _connection.Execute(sqlList[i], paramList[i]);
                    }
                }
                else
                {
                    using (var transaction = _connection.BeginTransaction())
                    {
                        try
                        {
                            for (int i = 0; i < sqlList.Count; i++)
                            {
                                totalAffected += _connection.Execute(sqlList[i], paramList[i], transaction);
                            }

                            transaction.Commit();
                        }
                        catch (Exception ex)
                        {
                            transaction.Rollback();
                            SqlErrorLogger.LogSqlError(string.Join(";\n", sqlList), paramList, ex, "ExecuteBatch");
                            throw;
                        }
                    }
                }

                return totalAffected;
            }
            finally
            {
                EnsureConnectionClosed();
            }
}

        /// <summary>
        /// 查詢單筆資料並回傳 BaseModel 派生類型。
        /// </summary>
        /// <typeparam name="T">資料模型類型。</typeparam>
        /// <param name="sql">SQL 語句。</param>
        /// <param name="parameters">參數物件。</param>
        /// <returns>查詢結果的資料模型。</returns>
        public T QueryModel<T>(string sql, object parameters = null)
        {
            if (typeof(BaseModel).IsAssignableFrom(typeof(T)))
            {
                var result = ExecuteModelQuery(sql, parameters, reader =>
                {
                    if (reader.Read())
                    {
                        var model = Activator.CreateInstance<T>() as BaseModel;
                        model.LoadFromDataReader(reader);
                        return (T)(object)model;
                    }
                    return default;
                });

                return result;
            }
            else
            {
                try
                {
                    return _connection.QueryFirstOrDefault<T>(sql, parameters);
                }
                catch (Exception ex)
                {
                    WeyuLogger<WeyuDBContext>.Error($"查詢單筆資料失敗: {sql}", ex);
                    throw;
                }
            }
        }

        /// <summary>
        /// 查詢多筆資料。
        /// </summary>
        /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
        /// <param name="sql">SQL 語句。</param>
        /// <param name="parameters">參數物件。</param>
        /// <returns>資料模型列表。</returns>
        public List<T> QueryModels<T>(string sql, object parameters = null) where T : BaseModel, new()
        {
            return ExecuteModelQuery(sql, parameters, reader => MapToModel<T>(reader));
        }
        /// <summary>
        /// 查詢多筆資料。
        /// </summary>
        /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
        /// <param name="sql">SQL 語句。</param>
        /// <param name="parameters">參數物件。</param>
        /// <returns>資料模型列表。</returns>
        public List<T> QueryList<T>(string sql, object parameters = null) 
        {
            try
            {
                EnsureConnectionOpen();
                return _connection.Query<T>(sql, parameters).ToList();
            }
            catch (Exception ex)
            {
                SqlErrorLogger.LogSqlError(sql, parameters, ex, nameof(ExecuteModelQuery));
                throw;
            }
            finally
            {
                EnsureConnectionClosed();
            }
        }

        /// <summary>
        /// 將 IDataReader 的所有資料列轉換為指定型別的 Model 列表。
        /// </summary>
        /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
        /// <param name="reader">資料讀取器。</param>
        /// <returns>資料模型列表。</returns>
        public static List<T> MapToModel<T>(IDataReader reader) where T : BaseModel, new()
        {
            var list = new List<T>();
            while (reader.Read())
            {
                var model = new T();
                model.LoadFromDataReader(reader);
                list.Add(model);
            }
            return list;
        }

        /// <summary>
        /// 執行 SQL 並透過 IDataReader 進行自訂處理（針對 BaseModel）。
        /// </summary>
        /// <typeparam name="TResult">處理結果的類型。</typeparam>
        /// <param name="sql">SQL 語句。</param>
        /// <param name="parameters">參數物件。</param>
        /// <param name="readerHandler">資料讀取器的處理邏輯。</param>
        /// <returns>處理結果。</returns>
        private TResult ExecuteModelQuery<TResult>(string sql, object parameters, Func<IDataReader, TResult> readerHandler)
        {
            try
            {
                EnsureConnectionOpen();
                using (var command = _connection.CreateCommand())
                {
                    command.CommandText = sql;
                    AddParameters(command, parameters);

                    using (var reader = command.ExecuteReader())
                    {
                        return readerHandler(reader);
                    }
                }
            }
            catch (Exception ex)
            {
                SqlErrorLogger.LogSqlError(sql, parameters, ex, nameof(ExecuteModelQuery));
                throw;
            }
            finally
            {
                EnsureConnectionClosed();
            }
        }

        /// <summary>
        /// 將參數加入 DbCommand（支援不同資料庫的參數格式）。
        /// </summary>
        /// <param name="command">資料庫命令物件。</param>
        /// <param name="parameters">參數物件。</param>
        private void AddParameters(IDbCommand command, object parameters)
        {
            if (parameters == null) return;

            var paramPrefix = GetParameterPrefix();
            var props = parameters.GetType().GetProperties();
            
            foreach (var prop in props)
            {
                string paramName = prop.Name.StartsWith(paramPrefix) ? prop.Name : paramPrefix + prop.Name;

                var dbParam = command.CreateParameter();
                dbParam.ParameterName = paramName;
                dbParam.Value = prop.GetValue(parameters) ?? DBNull.Value;
                command.Parameters.Add(dbParam);
            }
        }

        /// <summary>
        /// 執行 Stored Procedure 並回傳 BaseModel 派生類型的列表。
        /// </summary>
        /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
        /// <param name="procName">Stored Procedure 名稱。</param>
        /// <param name="parameters">參數物件。</param>
        /// <returns>資料模型列表。</returns>
        public List<T> ExecuteProcedureModels<T>(string procName, object parameters = null) where T : BaseModel, new()
        {
            try
            {
                EnsureConnectionOpen();
                using (var command = _connection.CreateCommand())
                {
                    command.CommandText = procName;
                    command.CommandType = CommandType.StoredProcedure;
                    AddParameters(command, parameters);

                    using (var reader = command.ExecuteReader())
                    {
                        return MapToModel<T>(reader);
                    }
                }
            }
            catch (Exception ex)
            {
                SqlErrorLogger.LogSqlError(procName, parameters, ex, nameof(ExecuteProcedureModels));
                throw;
            }
            finally
            {
                EnsureConnectionClosed();
            }
        }

        /// <summary>
        /// 執行 Stored Procedure 並回傳 BaseModel 單一筆資料。
        /// </summary>
        /// <typeparam name="T">資料模型類型，需繼承 BaseModel。</typeparam>
        /// <param name="procName">Stored Procedure 名稱。</param>
        /// <param name="parameters">參數物件。</param>
        /// <returns>資料模型。</returns>
        public T ExecuteProcedureSingleModel<T>(string procName, object parameters = null) where T : BaseModel, new()
        {
            var list = ExecuteProcedureModels<T>(procName, parameters);
            return list.FirstOrDefault();
        }

        /// <summary>
        /// 查詢 DataTable。
        /// </summary>
        /// <param name="sqlString">SQL 語句。</param>
        /// <returns>查詢結果的 DataTable。</returns>
        public DataTable GetTable(string sqlString, object parameters = null)
        {
            try
            {
                EnsureConnectionOpen();
                var reader = _connection.ExecuteReader(sqlString, parameters);
                var dt = new DataTable();
                dt.Load(reader);
                reader.Close();
                EnsureConnectionClosed();
                return dt;
            }
            finally
            {
                EnsureConnectionClosed();
            }
        }

        public T GetSingleResult<T>(string sql, object parameters = null)
        {
            try
            {
                EnsureConnectionOpen();

                var result = _connection.Query<T>(sql, parameters).ToList();

                if (result.Count > 1)
                {
                    WeyuLogger<WeyuDBContext>.Warn($"GetSingleResult 回傳多筆資料，僅取第一筆，SQL: {sql}");
                }

                return result.FirstOrDefault();
            }
            catch (Exception ex)
            {
                SqlErrorLogger.LogSqlError(sql, parameters, ex, nameof(GetSingleResult));
                throw;
            }
            finally
            {
                EnsureConnectionClosed();
            }
        }
        /// <summary>
        /// 查詢單一結果，針對數值類型可選擇查無資料時的預設值
        /// </summary>
        /// <typeparam name="T">資料類型</typeparam>
        /// <param name="sql">SQL 語句</param>
        /// <param name="parameters">參數物件</param>
        /// <param name="defaultValue">查無資料時的預設值</param>
        /// <returns>查詢結果</returns>
        public T GetSingleResult<T>(string sql, object parameters = null, T defaultValue = default(T))
        {
            try
            {
                EnsureConnectionOpen();
                var result = _connection.Query<T>(sql, parameters).ToList();

                if (result.Count == 0)
                {
                    return defaultValue; // 使用指定的預設值
                }

                if (result.Count > 1)
                {
                    WeyuLogger<WeyuDBContext>.Warn($"GetSingleResult 回傳多筆資料，僅取第一筆，SQL: {sql}");
                }

                return result.First();
            }
            catch (Exception ex)
            {
                SqlErrorLogger.LogSqlError(sql, parameters, ex, nameof(GetSingleResult));
                throw;
            }
            finally
            {
                EnsureConnectionClosed();
            }
        }

        /// <summary>
        /// 釋放資源。
        /// </summary>
        public void Dispose()
        {
            if (!_disposed)
            {
                try
                {
                    _connection?.Dispose();
                }
                finally
                {
                    _disposed = true;
                }
            }
        }
    }
}
