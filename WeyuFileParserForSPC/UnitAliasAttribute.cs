using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WeyuSPCService
{
    [AttributeUsage(AttributeTargets.Field, AllowMultiple = true)]
    public class UnitAliasAttribute : Attribute
    {
        public string Alias { get; private set; }

        public UnitAliasAttribute(string alias)
        {
            Alias = alias.ToLowerInvariant(); // 統一轉小寫
        }
    }

}
