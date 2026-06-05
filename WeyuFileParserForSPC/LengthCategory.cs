using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using WeyuSPCService;

namespace WeyuSPCService
{
   public enum LengthUnit
    {
        [UnitAlias("mm")] Millimeter,
        [UnitAlias("cm")] Centimeter,
        [UnitAlias("m")] Meter,
        [UnitAlias("inch")] Inch,
        [UnitAlias("ft")] Foot,
        [UnitAlias("km")] Kilometer
    }
    
    public class LengthCategory : IUnitCategory
{
    private readonly Dictionary<string, LengthUnit> aliasMap;
    private readonly Dictionary<LengthUnit, double> toMeter;

    public LengthCategory()
    {
        aliasMap = new Dictionary<string, LengthUnit>();
        toMeter = new Dictionary<LengthUnit, double>
        {
            { LengthUnit.Millimeter, 0.001 },
            { LengthUnit.Centimeter, 0.01 },
            { LengthUnit.Meter, 1 },
            { LengthUnit.Inch, 0.0254 },
            { LengthUnit.Foot, 0.3048 },
            { LengthUnit.Kilometer, 1000 }
        };
        LoadAlias<LengthUnit>(aliasMap);
    }

    public bool CanConvert(string from, string to)
    {
        return aliasMap.ContainsKey(from.ToLowerInvariant()) && aliasMap.ContainsKey(to.ToLowerInvariant());
    }

    public double Convert(string from, string to, double value)
    {
        LengthUnit fromUnit = aliasMap[from.ToLowerInvariant()];
        LengthUnit toUnit = aliasMap[to.ToLowerInvariant()];
        double valueInMeters = value * toMeter[fromUnit];
        return valueInMeters / toMeter[toUnit];
    }

    private void LoadAlias<TEnum>(Dictionary<string, TEnum> aliasMap) where TEnum : struct
    {
        var fields = typeof(TEnum).GetFields(BindingFlags.Public | BindingFlags.Static);
        foreach (var field in fields)
        {
            var unit = (TEnum)field.GetValue(null);
            var attrs = field.GetCustomAttributes(typeof(UnitAliasAttribute), false) as UnitAliasAttribute[];
            if (attrs != null && attrs.Length > 0)
            {
                foreach (var attr in attrs)
                {
                    if (!aliasMap.ContainsKey(attr.Alias))
                        aliasMap.Add(attr.Alias, unit);
                }
            }
        }
    }
}
}
