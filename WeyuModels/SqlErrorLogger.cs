using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using WeyuCore_H5;

namespace WeyuModels
{
    public static class SqlErrorLogger
{
    public static void LogSqlError(string sql, object parameters, Exception ex, string context = null)
    {
        string paramString = parameters != null ? JsonConvert.SerializeObject(parameters) : "(no parameters)";
        string prefix = string.IsNullOrEmpty(context) ? "" : $"[{context}] ";

        WeyuLogger<WeyuDBContext>.Error($"{prefix}執行 SQL 發生例外\nSQL: {sql}\n參數: {paramString}", ex);
    }
}
}
