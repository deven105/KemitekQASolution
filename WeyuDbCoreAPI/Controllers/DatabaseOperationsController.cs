using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Web.Http;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using WeyuCore_H5;
using WeyuCore_H5.Models;

namespace WeyuDbCoreAPI.Controllers
{
    /// <summary>
    /// 提供通用的資料庫操作API，支援新增、修改、刪除功能
    /// </summary>
    [RoutePrefix("api/db")]
    public class DatabaseOperationsController : ApiController
    {
       // 異動類型列舉
        public enum OperationType
        {
            Insert,
            Update,
            Delete,
            Query
        }

        #region 請求和回應模型

        /// <summary>
        /// 資料庫操作請求模型 - 單筆操作
        /// </summary>
        public class DbOperationRequest
        {
            /// <summary>
            /// 資料表名稱
            /// </summary>
            public string TableName { get; set; }

            /// <summary>
            /// Where 條件 (SQL WHERE 子句，不包含 WHERE 關鍵字)
            /// </summary>
            public string WhereCondition { get; set; }

            /// <summary>
            /// 操作類型：0:Insert, 1:Update, 2:Delete, 3:Query
            /// </summary>
            public OperationType OperationType { get; set; }

            /// <summary>
            /// 資料 JSON (欄位名稱和值的鍵值對)
            /// </summary>
            public Dictionary<string, object> DataJson { get; set; } // 修改為直接接受物件
        }

        /// <summary>
        /// 資料庫操作請求模型 - 批量操作
        /// </summary>
        public class DbBatchOperationRequest
        {
            /// <summary>
            /// 資料表名稱
            /// </summary>
            public string TableName { get; set; }

            /// <summary>
            /// 操作類型：0:Insert, 1:Update, 2:Delete
            /// </summary>
            public OperationType OperationType { get; set; }

            /// <summary>
            /// 批量資料 JSON 數組 (每個元素為一筆資料的欄位與值)
            /// </summary>
            public List<Dictionary<string, object>> DataJsonArray { get; set; } // 修改為直接接受陣列

            /// <summary>
            /// 批量 Where 條件數組 (用於批量更新或刪除)
            /// </summary>
            public List<string> WhereConditions { get; set; }

            /// <summary>
            /// 是否在事務中執行（預設為 true）
            /// </summary>
            public bool UseTransaction { get; set; } = true;
        }

        /// <summary>
        /// 查詢請求模型
        /// </summary>
        public class DbQueryRequest
        {
            /// <summary>
            /// 資料表名稱
            /// </summary>
            public string TableName { get; set; }

            /// <summary>
            /// 自訂 SQL (若提供則優先使用，忽略其他參數)
            /// </summary>
            public string CustomSql { get; set; }

            /// <summary>
            /// Where 條件 (SQL WHERE 子句，不包含 WHERE 關鍵字)
            /// </summary>
            public string WhereCondition { get; set; }

            /// <summary>
            /// 要查詢的欄位，以逗號分隔，默認為 *
            /// </summary>
            public string Columns { get; set; } = "*";

            /// <summary>
            /// 排序條件 (SQL ORDER BY 子句，不包含 ORDER BY 關鍵字)
            /// </summary>
            public string OrderBy { get; set; }

            /// <summary>
            /// 分頁 - 每頁記錄數
            /// </summary>
            public int? PageSize { get; set; }

            /// <summary>
            /// 分頁 - 頁碼 (從1開始)
            /// </summary>
            public int? PageNumber { get; set; }
        }

        /// <summary>
        /// 資料庫操作回應模型
        /// </summary>
        public class DbOperationResponse
        {
            /// <summary>
            /// 是否成功
            /// </summary>
            public bool Success { get; set; }

            /// <summary>
            /// 影響的行數
            /// </summary>
            public int AffectedRows { get; set; }

            /// <summary>
            /// 錯誤訊息 (若有)
            /// </summary>
            public string ErrorMessage { get; set; }
        }

        /// <summary>
        /// 批量操作回應模型
        /// </summary>
        public class DbBatchOperationResponse
        {
            /// <summary>
            /// 是否全部成功
            /// </summary>
            public bool Success { get; set; }

            /// <summary>
            /// 總影響的行數
            /// </summary>
            public int TotalAffectedRows { get; set; }

            /// <summary>
            /// 處理成功的記錄數
            /// </summary>
            public int SuccessCount { get; set; }

            /// <summary>
            /// 處理失敗的記錄數
            /// </summary>
            public int FailureCount { get; set; }

            /// <summary>
            /// 錯誤訊息 (若有)
            /// </summary>
            public string ErrorMessage { get; set; }

            /// <summary>
            /// 詳細操作結果
            /// </summary>
            public List<BatchOperationDetail> Details { get; set; } = new List<BatchOperationDetail>();
        }

        /// <summary>
        /// 批量操作詳細結果
        /// </summary>
        public class BatchOperationDetail
        {
            /// <summary>
            /// 操作索引
            /// </summary>
            public int Index { get; set; }

            /// <summary>
            /// 是否成功
            /// </summary>
            public bool Success { get; set; }

            /// <summary>
            /// 影響的行數
            /// </summary>
            public int AffectedRows { get; set; }

            /// <summary>
            /// 錯誤訊息 (若有)
            /// </summary>
            public string ErrorMessage { get; set; }
        }

        /// <summary>
        /// 查詢結果回應模型
        /// </summary>
        public class DbQueryResponse
        {
            /// <summary>
            /// 是否成功
            /// </summary>
            public bool Success { get; set; }

            /// <summary>
            /// 查詢結果總行數
            /// </summary>
            public int TotalRows { get; set; }

            /// <summary>
            /// 當前頁碼
            /// </summary>
            public int? CurrentPage { get; set; }

            /// <summary>
            /// 總頁數
            /// </summary>
            public int? TotalPages { get; set; }

            /// <summary>
            /// 查詢結果資料
            /// </summary>
            public List<Dictionary<string, object>> Data { get; set; }

            /// <summary>
            /// 欄位資訊
            /// </summary>
            public List<ColumnInfo> Columns { get; set; }

            /// <summary>
            /// 錯誤訊息 (若有)
            /// </summary>
            public string ErrorMessage { get; set; }
        }

        /// <summary>
        /// 欄位資訊模型
        /// </summary>
        public class ColumnInfo
        {
            /// <summary>
            /// 欄位名稱
            /// </summary>
            public string Name { get; set; }

            /// <summary>
            /// 資料類型
            /// </summary>
            public string DataType { get; set; }
        }

        #endregion

        #region API端點

       /// <summary>
        /// 執行單筆資料庫操作
        /// </summary>
        /// <param name="request">操作請求</param>
        /// <returns>操作結果</returns>
        [HttpPost]
        [Route("execute")]
        public IHttpActionResult ExecuteOperation([FromBody] DbOperationRequest request)
        {
            var response = new DbOperationResponse
            {
                Success = false,
                AffectedRows = 0
            };

            try
            {
                // 驗證請求
                if (request == null)
                {
                    response.ErrorMessage = "請求不能為空";
                    return Ok(response);
                }

                if (string.IsNullOrWhiteSpace(request.TableName))
                {
                    response.ErrorMessage = "資料表名稱不能為空";
                    return Ok(response);
                }

                // 防止SQL注入
                ValidateTableName(request.TableName);

                // 處理查詢操作
                if (request.OperationType == OperationType.Query)
                {
                    var queryRequest = new DbQueryRequest
                    {
                        TableName = request.TableName,
                        WhereCondition = request.WhereCondition
                    };
                    return ExecuteQuery(queryRequest);
                }

                if (request.OperationType != OperationType.Insert && string.IsNullOrWhiteSpace(request.WhereCondition))
                {
                    response.ErrorMessage = "修改或刪除操作必須提供 Where 條件";
                    return Ok(response);
                }

                if ((request.OperationType == OperationType.Insert || request.OperationType == OperationType.Update) 
                    && (request.DataJson == null || !request.DataJson.Any()))
                {
                    response.ErrorMessage = "新增或修改操作必須提供資料";
                    return Ok(response);
                }

                // 直接使用 DataJson 物件，無需解析
                Dictionary<string, object> dataDict = request.DataJson;

                // 建立SQL和參數
                string sql = string.Empty;
                var parameters = new System.Dynamic.ExpandoObject() as IDictionary<string, object>;

                switch (request.OperationType)
                {
                    case OperationType.Insert:
                        sql = BuildInsertSql(request.TableName, dataDict, parameters);
                        break;
                    case OperationType.Update:
                        sql = BuildUpdateSql(request.TableName, dataDict, request.WhereCondition, parameters);
                        break;
                    case OperationType.Delete:
                        sql = BuildDeleteSql(request.TableName, request.WhereCondition, parameters);
                        break;
                    default:
                        response.ErrorMessage = "不支援的操作類型";
                        return Ok(response);
                }

                // 執行SQL
                using (var db = new WeyuDBContext())
                {
                    int result = db.Execute(sql, parameters);
                    response.Success = true;
                    response.AffectedRows = result;
                }

                return Ok(response);
            }
            catch (Exception ex)
            {
                response.ErrorMessage = $"操作失敗: {ex.Message}";
                WeyuLogger<DatabaseOperationsController>.Error("資料庫操作API錯誤", ex);
                return Ok(response);
            }
        }

        /// <summary>
        /// 執行批量資料庫操作
        /// </summary>
        /// <param name="request">批量操作請求</param>
        /// <returns>批量操作結果</returns>
        [HttpPost]
        [Route("batch")]
        public IHttpActionResult ExecuteBatchOperation([FromBody] DbBatchOperationRequest request)
        {
            var response = new DbBatchOperationResponse
            {
                Success = false,
                TotalAffectedRows = 0,
                SuccessCount = 0,
                FailureCount = 0
            };

            try
            {
                // 驗證請求
                if (request == null)
                {
                    response.ErrorMessage = "請求不能為空";
                    return Ok(response);
                }

                if (string.IsNullOrWhiteSpace(request.TableName))
                {
                    response.ErrorMessage = "資料表名稱不能為空";
                    return Ok(response);
                }

                // 防止SQL注入
                ValidateTableName(request.TableName);

                // 處理批量資料 - 移除了JSON解析部分
                List<Dictionary<string, object>> dataList = request.DataJsonArray ?? new List<Dictionary<string, object>>();
        
                if ((request.OperationType == OperationType.Insert || request.OperationType == OperationType.Update) &&
                    (dataList == null || dataList.Count == 0))
                {
                    response.ErrorMessage = "批量新增或修改操作必須提供資料陣列";
                    return Ok(response);
                }

                // 處理批量WHERE條件
                if ((request.OperationType == OperationType.Update || request.OperationType == OperationType.Delete) &&
                    (request.WhereConditions == null || request.WhereConditions.Count == 0))
                {
                    response.ErrorMessage = "批量修改或刪除操作必須提供Where條件陣列";
                    return Ok(response);
                }

                // 執行批量操作
                using (var db = new WeyuDBContext())
                {
                    // 根據操作類型進行批量處理
                    switch (request.OperationType)
                    {
                        case OperationType.Insert:
                            response = ExecuteBatchInsert(db, request.TableName, dataList, request.UseTransaction);
                            break;
                    
                        case OperationType.Update:
                            if (dataList.Count != request.WhereConditions.Count)
                            {
                                response.ErrorMessage = "資料陣列和WHERE條件陣列長度不一致";
                                return Ok(response);
                            }
                            response = ExecuteBatchUpdate(db, request.TableName, dataList, request.WhereConditions, request.UseTransaction);
                            break;
                    
                        case OperationType.Delete:
                            response = ExecuteBatchDelete(db, request.TableName, request.WhereConditions, request.UseTransaction);
                            break;
                    
                        default:
                            response.ErrorMessage = "不支援的批量操作類型";
                            return Ok(response);
                    }
                }

                return Ok(response);
            }
            catch (Exception ex)
            {
                response.ErrorMessage = $"批量操作失敗: {ex.Message}";
                WeyuLogger<DatabaseOperationsController>.Error("批量資料庫操作API錯誤", ex);
                return Ok(response);
            }
        }
        /// <summary>
        /// 執行資料庫查詢
        /// </summary>
        /// <param name="request">查詢請求</param>
        /// <returns>查詢結果</returns>
        [HttpPost]
        [Route("query")]
        public IHttpActionResult ExecuteQuery([FromBody] DbQueryRequest request)
        {
            var response = new DbQueryResponse
            {
                Success = false,
                Data = new List<Dictionary<string, object>>(),
                Columns = new List<ColumnInfo>()
            };

            try
            {
                // 驗證請求
                if (request == null)
                {
                    response.ErrorMessage = "請求不能為空";
                    return Ok(response);
                }

                if (string.IsNullOrWhiteSpace(request.CustomSql) && string.IsNullOrWhiteSpace(request.TableName))
                {
                    response.ErrorMessage = "自訂SQL或資料表名稱必須提供其一";
                    return Ok(response);
                }

                // 建立SQL
                string sql = string.Empty;
                string countSql = string.Empty;
                
                var parameters = new System.Dynamic.ExpandoObject() as IDictionary<string, object>;

                // 使用自訂SQL或建立查詢SQL
                if (!string.IsNullOrWhiteSpace(request.CustomSql))
                {
                    sql = request.CustomSql;
                    
                    // 對於自訂SQL，我們不進行分頁處理，因為這需要更複雜的SQL解析
                    if (request.PageSize.HasValue || request.PageNumber.HasValue)
                    {
                        response.ErrorMessage = "使用自訂SQL時不支援分頁功能";
                        return Ok(response);
                    }
                }
                else
                {
                    // 防止SQL注入
                    ValidateTableName(request.TableName);
                    
                    // 建立基本查詢SQL
                    string baseSelect = $"SELECT {(string.IsNullOrWhiteSpace(request.Columns) ? "*" : request.Columns)} FROM [{request.TableName}]";
                    string whereClause = !string.IsNullOrWhiteSpace(request.WhereCondition) ? $" WHERE {request.WhereCondition}" : "";
                    string orderByClause = !string.IsNullOrWhiteSpace(request.OrderBy) ? $" ORDER BY {request.OrderBy}" : "";
                    
                    // 處理分頁
                    if (request.PageSize.HasValue && request.PageNumber.HasValue && request.PageSize.Value > 0 && request.PageNumber.Value > 0)
                    {
                        // SQL Server 2012+支援OFFSET FETCH
                        int offset = (request.PageNumber.Value - 1) * request.PageSize.Value;
                        
                        // 需要ORDER BY子句才能使用OFFSET FETCH
                        if (string.IsNullOrWhiteSpace(orderByClause))
                        {
                            // 如果未提供ORDER BY子句，使用第一個欄位（通常是主鍵）
                            orderByClause = " ORDER BY (SELECT NULL)";
                        }
                        
                        sql = $"{baseSelect}{whereClause}{orderByClause} OFFSET {offset} ROWS FETCH NEXT {request.PageSize.Value} ROWS ONLY";
                        
                        // 總記錄數查詢
                        countSql = $"SELECT COUNT(*) FROM [{request.TableName}]{whereClause}";
                    }
                    else
                    {
                        sql = $"{baseSelect}{whereClause}{orderByClause}";
                    }
                }

                // 執行查詢
                using (var db = new WeyuDBContext())
                {
                    // 如果有分頁，先獲取總記錄數
                    if (!string.IsNullOrWhiteSpace(countSql))
                    {
                        var totalCount = db.GetSingleResult<int>(countSql, parameters);
                        response.TotalRows = totalCount;
                        
                        if (request.PageSize.HasValue && request.PageSize.Value > 0)
                        {
                            response.TotalPages = (int)Math.Ceiling((double)totalCount / request.PageSize.Value);
                            response.CurrentPage = request.PageNumber;
                        }
                    }
                    
                    // 獲取資料表結構
                    DataTable schemaTable = db.GetTable($"SELECT TOP 0 {(string.IsNullOrWhiteSpace(request.Columns) || request.Columns == "*" ? "*" : request.Columns)} FROM [{request.TableName}]");
                    
                    foreach (DataColumn column in schemaTable.Columns)
                    {
                        response.Columns.Add(new ColumnInfo
                        {
                            Name = column.ColumnName,
                            DataType = column.DataType.Name
                        });
                    }
                    
                    // 執行主查詢
                    DataTable result = db.GetTable(sql);
                    response.TotalRows = response.TotalRows == 0 ? result.Rows.Count : response.TotalRows;
                    
                    // 轉換結果為列表
                    foreach (DataRow row in result.Rows)
                    {
                        var item = new Dictionary<string, object>();
                        foreach (DataColumn column in result.Columns)
                        {
                            item[column.ColumnName] = row[column] == DBNull.Value ? null : row[column];
                        }
                        response.Data.Add(item);
                    }
                    
                    response.Success = true;
                }

                return Ok(response);
            }
            catch (Exception ex)
            {
                response.ErrorMessage = $"查詢失敗: {ex.Message}";
                WeyuLogger<DatabaseOperationsController>.Error("資料庫查詢API錯誤", ex);
                return Ok(response);
            }
        }

        #endregion

        #region 輔助方法

        /// <summary>
        /// 批量插入處理
        /// </summary>
        private DbBatchOperationResponse ExecuteBatchInsert(WeyuDBContext db, string tableName, List<Dictionary<string, object>> dataList, bool useTransaction)
        {
            var response = new DbBatchOperationResponse
            {
                Success = true,
                TotalAffectedRows = 0,
                SuccessCount = 0,
                FailureCount = 0,
                Details = new List<BatchOperationDetail>()
            };
            
            if (useTransaction)
            {
                // 使用事務進行批量插入
                using (var scope = new System.Transactions.TransactionScope())
                {
                    try
                    {
                        for (int i = 0; i < dataList.Count; i++)
                        {
                            var parameters = new System.Dynamic.ExpandoObject() as IDictionary<string, object>;
                            string sql = BuildInsertSql(tableName, dataList[i], parameters);
                            
                            int result = db.Execute(sql, parameters);
                            
                            var detail = new BatchOperationDetail
                            {
                                Index = i,
                                Success = true,
                                AffectedRows = result
                            };
                            
                            response.Details.Add(detail);
                            response.TotalAffectedRows += result;
                            response.SuccessCount++;
                        }
                        
                        scope.Complete();
                    }
                    catch (Exception ex)
                    {
                        response.Success = false;
                        response.ErrorMessage = $"批量插入事務失敗: {ex.Message}";
                        response.FailureCount = dataList.Count;
                        response.SuccessCount = 0;
                        return response;
                    }
                }
            }
            else
            {
                // 不使用事務，逐一處理
                for (int i = 0; i < dataList.Count; i++)
                {
                    try
                    {
                        var parameters = new System.Dynamic.ExpandoObject() as IDictionary<string, object>;
                        string sql = BuildInsertSql(tableName, dataList[i], parameters);
                        
                        int result = db.Execute(sql, parameters);
                        
                        var detail = new BatchOperationDetail
                        {
                            Index = i,
                            Success = true,
                            AffectedRows = result
                        };
                        
                        response.Details.Add(detail);
                        response.TotalAffectedRows += result;
                        response.SuccessCount++;
                    }
                    catch (Exception ex)
                    {
                        var detail = new BatchOperationDetail
                        {
                            Index = i,
                            Success = false,
                            AffectedRows = 0,
                            ErrorMessage = ex.Message
                        };
                        
                        response.Details.Add(detail);
                        response.FailureCount++;
                    }
                }
                
                response.Success = response.FailureCount == 0;
                if (response.FailureCount > 0)
                {
                    response.ErrorMessage = $"{response.FailureCount} 筆資料插入失敗，請查看詳細結果";
                }
            }
            
            return response;
        }

        private DbBatchOperationResponse ExecuteBatchUpdate(WeyuDBContext db, string tableName, List<Dictionary<string, object>> dataList, List<string> whereConditions, bool useTransaction)
        {
            var response = new DbBatchOperationResponse
            {
                Success = true,
                TotalAffectedRows = 0,
                SuccessCount = 0,
                FailureCount = 0,
                Details = new List<BatchOperationDetail>()
            };
            
            if (useTransaction)
            {
                // 使用事務進行批量更新
                using (var scope = new System.Transactions.TransactionScope())
                {
                    try
                    {
                        for (int i = 0; i < dataList.Count; i++)
                        {
                            var parameters = new System.Dynamic.ExpandoObject() as IDictionary<string, object>;
                            string sql = BuildUpdateSql(tableName, dataList[i], whereConditions[i], parameters);
                            
                            int result = db.Execute(sql, parameters);
                            
                            var detail = new BatchOperationDetail
                            {
                                Index = i,
                                Success = true,
                                AffectedRows = result
                            };
                            
                            response.Details.Add(detail);
                            response.TotalAffectedRows += result;
                            response.SuccessCount++;
                        }
                        
                        scope.Complete();
                    }
                    catch (Exception ex)
                    {
                        response.Success = false;
                        response.ErrorMessage = $"批量更新事務失敗: {ex.Message}";
                        response.FailureCount = dataList.Count;
                        response.SuccessCount = 0;
                        return response;
                    }
                }
            }
            else
            {
                // 不使用事務，逐一處理
                for (int i = 0; i < dataList.Count; i++)
                {
                    try
                    {
                        var parameters = new System.Dynamic.ExpandoObject() as IDictionary<string, object>;
                        string sql = BuildUpdateSql(tableName, dataList[i], whereConditions[i], parameters);
                        
                        int result = db.Execute(sql, parameters);
                        
                        var detail = new BatchOperationDetail
                        {
                            Index = i,
                            Success = true,
                            AffectedRows = result
                        };
                        
                        response.Details.Add(detail);
                        response.TotalAffectedRows += result;
                        response.SuccessCount++;
                    }
                    catch (Exception ex)
                    {
                        var detail = new BatchOperationDetail
                        {
                            Index = i,
                            Success = false,
                            AffectedRows = 0,
                            ErrorMessage = ex.Message
                        };
                        
                        response.Details.Add(detail);
                        response.FailureCount++;
                    }
                }
                
                response.Success = response.FailureCount == 0;
                if (response.FailureCount > 0)
                {
                    response.ErrorMessage = $"{response.FailureCount} 筆資料更新失敗，請查看詳細結果";
                }
            }
            
            return response;
        }

        private DbBatchOperationResponse ExecuteBatchDelete(WeyuDBContext db, string tableName, List<string> whereConditions, bool useTransaction)
        {
            var response = new DbBatchOperationResponse
            {
                Success = true,
                TotalAffectedRows = 0,
                SuccessCount = 0,
                FailureCount = 0,
                Details = new List<BatchOperationDetail>()
            };
            
            if (useTransaction)
            {
                // 使用事務進行批量刪除
                using (var scope = new System.Transactions.TransactionScope())
                {
                    try
                    {
                        for (int i = 0; i < whereConditions.Count; i++)
                        {
                            var parameters = new System.Dynamic.ExpandoObject() as IDictionary<string, object>;
                            string sql = BuildDeleteSql(tableName, whereConditions[i], parameters);
                            
                            int result = db.Execute(sql, parameters);
                            
                            var detail = new BatchOperationDetail
                            {
                                Index = i,
                                Success = true,
                                AffectedRows = result
                            };
                            
                            response.Details.Add(detail);
                            response.TotalAffectedRows += result;
                            response.SuccessCount++;
                        }
                        
                        scope.Complete();
                    }
                    catch (Exception ex)
                    {
                        response.Success = false;
                        response.ErrorMessage = $"批量刪除事務失敗: {ex.Message}";
                        response.FailureCount = whereConditions.Count;
                        response.SuccessCount = 0;
                        return response;
                    }
                }
            }
            else
            {
                // 不使用事務，逐一處理
                for (int i = 0; i < whereConditions.Count; i++)
                {
                    try
                    {
                        var parameters = new System.Dynamic.ExpandoObject() as IDictionary<string, object>;
                        string sql = BuildDeleteSql(tableName, whereConditions[i], parameters);
                        
                        int result = db.Execute(sql, parameters);
                        
                        var detail = new BatchOperationDetail
                        {
                            Index = i,
                            Success = true,
                            AffectedRows = result
                        };
                        
                        response.Details.Add(detail);
                        response.TotalAffectedRows += result;
                        response.SuccessCount++;
                    }
                    catch (Exception ex)
                    {
                        var detail = new BatchOperationDetail
                        {
                            Index = i,
                            Success = false,
                            AffectedRows = 0,
                            ErrorMessage = ex.Message
                        };
                        
                        response.Details.Add(detail);
                        response.FailureCount++;
                    }
                }
                
                response.Success = response.FailureCount == 0;
                if (response.FailureCount > 0)
                {
                    response.ErrorMessage = $"{response.FailureCount} 筆資料刪除失敗，請查看詳細結果";
                }
            }
            
            return response;
        }

        private string BuildInsertSql(string tableName, Dictionary<string, object> data, IDictionary<string, object> parameters)
        {
            var columns = new List<string>();
            var paramPlaceholders = new List<string>();

            foreach (var item in data)
            {
                columns.Add($"[{item.Key}]");
                paramPlaceholders.Add($"@{item.Key}");
                parameters.Add($"{item.Key}", item.Value);
            }

            return $"INSERT INTO [{tableName}] ({string.Join(", ", columns)}) VALUES ({string.Join(", ", paramPlaceholders)})";
        }

        private string BuildUpdateSql(string tableName, Dictionary<string, object> data, string whereCondition, IDictionary<string, object> parameters)
        {
            var setStatements = new List<string>();

            foreach (var item in data)
            {
                setStatements.Add($"[{item.Key}] = @{item.Key}");
                parameters.Add($"{item.Key}", item.Value);
            }

            // 處理 WHERE 條件中的參數
            ProcessWhereConditionParameters(whereCondition, parameters);

            return $"UPDATE [{tableName}] SET {string.Join(", ", setStatements)} WHERE {whereCondition}";
        }

        private string BuildDeleteSql(string tableName, string whereCondition, IDictionary<string, object> parameters)
        {
            // 處理 WHERE 條件中的參數
            ProcessWhereConditionParameters(whereCondition, parameters);

            return $"DELETE FROM [{tableName}] WHERE {whereCondition}";
        }

        /// <summary>
        /// 處理WHERE條件中的參數
        /// </summary>
        /// <param name="whereCondition">WHERE 條件</param>
        /// <param name="parameters">參數字典</param>
        private void ProcessWhereConditionParameters(string whereCondition, IDictionary<string, object> parameters)
        {
            // 這裡可以根據需要解析 WHERE 條件中的參數
            // 例如：WHERE ID = @ID AND Status = @Status
            // 需要確保 parameters 字典中包含 @ID 和 @Status 的值

            // 簡單實現：如果 WHERE 條件直接包含參數化變數，則需要在外部傳入對應的參數值
            // 若需更高級的功能，可能需要使用正則表達式或專門的 SQL 解析器
        }

        /// <summary>
        /// 驗證表名是否合法（防SQL注入）
        /// </summary>
        /// <param name="tableName">資料表名稱</param>
        private void ValidateTableName(string tableName)
        {
            // 表名只允許字母、數字、下划線和點（用於 Schema.Table 格式）
            if (!System.Text.RegularExpressions.Regex.IsMatch(tableName, @"^[a-zA-Z0-9_\.]+$"))
            {
                throw new ArgumentException("資料表名稱含有非法字元");
            }
        }
        #endregion
        /// <summary>
        /// SQL執行請求模型
        /// </summary>
        public class SqlExecuteRequest
        {
            /// <summary>
            /// SQL查詢字串
            /// </summary>
            public string Sql { get; set; }
    
            /// <summary>
            /// SQL參數 (選填)
            /// </summary>
            public Dictionary<string, object> Parameters { get; set; }
        }

        /// <summary>
        /// 多筆 SQL 執行請求模型
        /// </summary>
        public class MultiSqlExecuteRequest
        {
            /// <summary>
            /// SQL 語句集合
            /// </summary>
            public List<string> SqlList { get; set; }

            /// <summary>
            /// 對應每句 SQL 的參數集合
            /// </summary>
            public List<Dictionary<string, object>> ParamList { get; set; }
        }

    /// <summary>
    /// SQL執行回應模型
    /// </summary>
    public class SqlExecuteResponse
    {
        /// <summary>
        /// 是否成功
        /// </summary>
        public bool Success { get; set; }
    
        /// <summary>
        /// 查詢結果資料
        /// </summary>
        public List<Dictionary<string, object>> Data { get; set; }
    
        /// <summary>
        /// 欄位資訊
        /// </summary>
        public List<ColumnInfo> Columns { get; set; }
    
        /// <summary>
        /// 錯誤訊息 (若有)
        /// </summary>
        public string ErrorMessage { get; set; }
    
        /// <summary>
        /// 影響的行數 (用於非查詢操作)
        /// </summary>
        public int AffectedRows { get; set; }
    }

    /// <summary>
    /// 執行前端上傳的SQL查詢，並返回JSON格式結果
    /// </summary>
    /// <param name="request">SQL執行請求</param>
    /// <returns>查詢結果</returns>
    [HttpPost]
    [Route("executesql")]
    public IHttpActionResult ExecuteSql([FromBody] SqlExecuteRequest request)
    {
        var response = new SqlExecuteResponse
        {
            Success = false,
            Data = new List<Dictionary<string, object>>(),
            Columns = new List<ColumnInfo>()
        };

        try
        {
            // 驗證請求
            if (request == null)
            {
                response.ErrorMessage = "請求不能為空";
                return Ok(response);
            }

            if (string.IsNullOrWhiteSpace(request.Sql))
            {
                response.ErrorMessage = "SQL查詢不能為空";
                return Ok(response);
            }

            // 安全檢查 - 禁止危險操作
            string sqlUpperCase = request.Sql.ToUpperInvariant();
            if (sqlUpperCase.Contains("DROP ") || 
                sqlUpperCase.Contains("TRUNCATE ") || 
                sqlUpperCase.Contains("ALTER ") ||
                sqlUpperCase.Contains("EXEC ") || 
                sqlUpperCase.Contains("EXECUTE ") ||
                sqlUpperCase.Contains("SP_") ||
                sqlUpperCase.Contains("XP_"))
            {
                response.ErrorMessage = "不允許執行系統管理或高風險SQL操作";
                return Ok(response);
            }

            // 準備參數
            IDictionary<string, object> parameters = null;
            if (request.Parameters != null && request.Parameters.Count > 0)
            {
                parameters = new System.Dynamic.ExpandoObject() as IDictionary<string, object>;
                foreach (var param in request.Parameters)
                {
                    parameters.Add(param.Key, param.Value);
                }
            }

            // 判斷是否為查詢操作
            bool isQueryOperation = IsQueryOperation(sqlUpperCase);

            // 執行SQL
            using (var db = new WeyuDBContext())
            {
                if (isQueryOperation)
                {
                    // 執行查詢並獲取結果
                    DataTable result = db.GetTable(request.Sql, parameters);
                
                    // 提取欄位資訊
                    foreach (DataColumn column in result.Columns)
                    {
                        response.Columns.Add(new ColumnInfo
                        {
                            Name = column.ColumnName,
                            DataType = column.DataType.Name
                        });
                    }
                
                    // 轉換結果為列表
                    foreach (DataRow row in result.Rows)
                    {
                        var item = new Dictionary<string, object>();
                        foreach (DataColumn column in result.Columns)
                        {
                            item[column.ColumnName] = row[column] == DBNull.Value ? null : row[column];
                        }
                        response.Data.Add(item);
                    }
                }
                else
                {
                    // 執行非查詢操作 (INSERT, UPDATE, DELETE)
                    int affectedRows = db.Execute(request.Sql, parameters);
                    response.AffectedRows = affectedRows;
                }
            
                response.Success = true;
            }

            return Ok(response);
        }
        catch (Exception ex)
        {
            response.ErrorMessage = $"SQL執行失敗: {ex.Message}";
            WeyuLogger<DatabaseOperationsController>.Error("前端SQL執行API錯誤", ex);
            return Ok(response);
        }
    }

    /// <summary>
    /// 執行多筆 SQL 指令
    /// </summary>
    [HttpPost]
    [Route("executebatchsql")]
    public IHttpActionResult ExecuteBatchSql([FromBody] MultiSqlExecuteRequest request)
    {
        var response = new SqlExecuteResponse
        {
            Success = false,
            Data = new List<Dictionary<string, object>>(),
            Columns = new List<ColumnInfo>()
        };

        try
        {
            // 驗證請求內容
            if (request == null || request.SqlList == null || request.ParamList == null)
            {
                response.ErrorMessage = "請求資料不完整";
                return Ok(response);
            }

            if (request.SqlList.Count != request.ParamList.Count)
            {
                response.ErrorMessage = "SQL 數量與參數數量不一致";
                return Ok(response);
            }

            // 安全檢查
            for (int i = 0; i < request.SqlList.Count; i++)
            {
                var sqlUpper = request.SqlList[i].ToUpperInvariant();
                if (sqlUpper.Contains("DROP ") || sqlUpper.Contains("TRUNCATE ") || sqlUpper.Contains("ALTER ") ||
                    sqlUpper.Contains("EXEC ") || sqlUpper.Contains("EXECUTE ") || sqlUpper.Contains("SP_") ||
                    sqlUpper.Contains("XP_"))
                {
                    response.ErrorMessage = $"第{i + 1}筆 SQL 包含危險操作，已被拒絕";
                    return Ok(response);
                }
            }

            using (var db = new WeyuDBContext())
            {
                int affected = db.ExecuteBatch(request.SqlList, request.ParamList.Cast<object>().ToList());
                response.AffectedRows = affected;
                response.Success = true;
            }

            return Ok(response);
        }
        catch (Exception ex)
        {
            response.ErrorMessage = $"多筆 SQL 執行失敗: {ex.Message}";
            WeyuLogger<DatabaseOperationsController>.Error("前端 ExecuteBatchSql 錯誤", ex);
            return Ok(response);
        }
    }

    /// <summary>
    /// 判斷SQL是否為查詢操作
    /// </summary>
    private bool IsQueryOperation(string sql)
    {
        // 移除註解和額外空格
        sql = RemoveSqlComments(sql).Trim();
    
        // 檢查SQL開頭是否為SELECT
        return sql.StartsWith("SELECT ", StringComparison.OrdinalIgnoreCase) ||
               sql.StartsWith("WITH ", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// 移除SQL中的註解
    /// </summary>
    private string RemoveSqlComments(string sql)
    {
        // 簡單實現，移除-- 和 /* */ 註解
        // 更完整的實現可能需要使用正則表達式
        int index;
        while ((index = sql.IndexOf("--")) >= 0)
        {
            int endOfLine = sql.IndexOf('\n', index);
            if (endOfLine < 0) endOfLine = sql.Length;
            sql = sql.Remove(index, endOfLine - index);
        }
    
        while ((index = sql.IndexOf("/*")) >= 0)
        {
            int endComment = sql.IndexOf("*/", index);
            if (endComment < 0) break;
            sql = sql.Remove(index, (endComment + 2) - index);
        }
    
        return sql;
    }
    }
}