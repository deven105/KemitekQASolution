using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations.Schema;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using WeyuModels;

namespace WeyuCore_H5.Models
{
    public class BaseModel
    {
        private readonly Dictionary<string, object> _extraFields = new Dictionary<string, object>();
        private static readonly Dictionary<Type, Dictionary<string, PropertyInfo>> _propertyCache = new Dictionary<Type, Dictionary<string, PropertyInfo>>();
        public BaseModel(){}
        /// <summary>
        /// 取得當前 Model 的屬性對應
        /// </summary>
        /// <returns>屬性對應的字典</returns>
        private Dictionary<string, PropertyInfo> GetPropertyMap()
        {
            Type type = this.GetType();
            if (!_propertyCache.ContainsKey(type))
            {
                var properties = type.GetProperties()
                    .Where(p => p.GetCustomAttributes(typeof(ColumnAttribute), false).Any())
                    .ToDictionary(p => p.GetCustomAttributes(typeof(ColumnAttribute), false)
                                        .Cast<ColumnAttribute>()
                                        .First().Name, p => p, StringComparer.OrdinalIgnoreCase);

                _propertyCache[type] = properties;
            }
            return _propertyCache[type];
        }

        /// <summary>
        /// 取得 SQL 資料表名稱
        /// </summary>
        /// <typeparam name="T">Model 類型</typeparam>
        /// <returns>資料表名稱</returns>
        public static string GetTableName<T>()
        {
            return typeof(T).GetCustomAttributes(typeof(TableAttribute), false)
                            .Cast<TableAttribute>()
                            .FirstOrDefault()?.Name ?? typeof(T).Name;
        }

        /// <summary>
        /// 取得 SQL 欄位名稱
        /// </summary>
        /// <param name="prop">屬性資訊</param>
        /// <returns>欄位名稱</returns>
        public static string GetColumnName(PropertyInfo prop)
        {
            return prop.GetCustomAttributes(typeof(ColumnAttribute), false)
                       .Cast<ColumnAttribute>()
                       .FirstOrDefault()?.Name ?? prop.Name;
        }

        /// <summary>
        /// 支援索引器：讀取或寫入 SQL 欄位
        /// </summary>
        /// <param name="columnName">欄位名稱</param>
        /// <returns>欄位值</returns>
        [NotMapped]
        public object this[string columnName]
        {
            get
            {
                var propertyMap = GetPropertyMap();
                if (propertyMap.ContainsKey(columnName))
                {
                    return propertyMap[columnName].GetValue(this);
                }
                return _extraFields.ContainsKey(columnName) ? _extraFields[columnName] : null;
            }
            set
            {
                var propertyMap = GetPropertyMap();
                if (propertyMap.ContainsKey(columnName))
                {
                    propertyMap[columnName].SetValue(this, value);
                }
                else
                {
                    _extraFields[columnName] = value;
                }
            }
        }

        /// <summary>
        /// 取得所有額外欄位名稱
        /// </summary>
        /// <returns>額外欄位的字典</returns>
        public Dictionary<string, object> GetExtraFields() => _extraFields;

        /// <summary>
        /// 取得欄位值並自動轉型
        /// </summary>
        /// <typeparam name="T">目標型別</typeparam>
        /// <param name="columnName">欄位名稱</param>
        /// <returns>轉型後的欄位值</returns>
        public T Get<T>(string columnName)
        {
            if (_extraFields.ContainsKey(columnName))
            {
                object value = _extraFields[columnName];
                return TryConvert<T>(value);
            }
            return default(T);
        }

        /// <summary>
        /// 自動轉型方法
        /// </summary>
        /// <typeparam name="T">目標型別</typeparam>
        /// <param name="value">要轉型的值</param>
        /// <returns>轉型後的值</returns>
        private static T TryConvert<T>(object value)
        {
            if (value == null) return default(T);

            Type targetType = typeof(T);
            try
            {
                if (targetType == typeof(string))
                {
                    return (T)(object)Convert.ToString(value);
                }
                if (targetType == typeof(int))
                {
                    return (T)(object)Convert.ToInt32(value);
                }
                if (targetType == typeof(decimal))
                {
                    return (T)(object)Convert.ToDecimal(value);
                }
                if (targetType == typeof(double))
                {
                    return (T)(object)Convert.ToDouble(value);
                }
                if (targetType == typeof(bool))
                {
                    return (T)(object)Convert.ToBoolean(value);
                }
                if (targetType == typeof(DateTime))
                {
                    return (T)(object)Convert.ToDateTime(value, CultureInfo.InvariantCulture);
                }
                if (targetType.IsEnum)
                {
                    return (T)Enum.Parse(targetType, value.ToString(), true);
                }

                return (T)Convert.ChangeType(value, targetType);
            }
            catch
            {
                return default(T); // 轉型失敗，回傳預設值
            }
        }

        

        /// 將 SQL 查詢結果載入到 Model 中
        /// </summary>
        /// <param name="reader">資料讀取器</param>
        public void LoadFromDataReader(IDataReader reader)
        {
            var propertyMap = GetPropertyMap();
            for (int i = 0; i < reader.FieldCount; i++)
            {
                string columnName = reader.GetName(i);
                object value = reader.GetValue(i);

                try
                {
                    if (propertyMap.ContainsKey(columnName))
                    {
                        var property = propertyMap[columnName];
                        var targetType = Nullable.GetUnderlyingType(property.PropertyType) ?? property.PropertyType;

                        // Handle DBNull and type conversion
                        var convertedValue = value == DBNull.Value ? null : Convert.ChangeType(value, targetType);
                        property.SetValue(this, convertedValue);
                    }
                    else
                    {
                        _extraFields[columnName] = value == DBNull.Value ? null : value;
                    }
                }
                catch (Exception ex)
                {
                    throw new Exception($"Error setting value for column '{columnName}' in property '{(propertyMap.ContainsKey(columnName) ? propertyMap[columnName].Name : "ExtraField")}'.", ex);
                }
            }
        }

        public static string GetLogTableName<T>() where T : BaseModel
        {
            var attr = typeof(T).GetCustomAttribute<LogTableAttribute>();
            return attr?.TableName;
        }

        

    }
}