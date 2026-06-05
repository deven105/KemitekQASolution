using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WeyuModels
{
[AttributeUsage(AttributeTargets.Class, Inherited = false)]
public class LogTableAttribute : Attribute
{
    public string TableName { get; }

    public LogTableAttribute(string tableName)
    {
        TableName = tableName;
    }
}
}
