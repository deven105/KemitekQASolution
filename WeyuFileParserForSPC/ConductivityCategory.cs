using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using WeyuSPCService;

namespace WeyuSPCService
{
    public enum ConductivityUnit
    {
        [UnitAlias("s/m")]
        [UnitAlias("siemens/meter")]
        SPerM,

        [UnitAlias("mho/meter")]
        MhoPerMeter,

        [UnitAlias("mmhos/cm")]
        MmhosPerCm,

        [UnitAlias("umhos/cm")]
        UmhosPerCm,

        [UnitAlias("s/cm")]
        SPerCm,

        [UnitAlias("s/mm")]
        SPerMm,

        [UnitAlias("s/um")]
        SPerUm,

        [UnitAlias("s/nm")]
        SPerNm,

        [UnitAlias("ms/m")]
        MSPerM,

        [UnitAlias("ks/m")]
        KSPerM,

        [UnitAlias("ms/cm")]
        MSPerCm,

        [UnitAlias("us/m")]
        [UnitAlias("uS/m")]
        USPerM,

        [UnitAlias("us/cm")]
        [UnitAlias("uS/cm")]
        [UnitAlias("μs/cm")]
        [UnitAlias("μS/cm")]
        USPerCm,

        [UnitAlias("abmho/meter")]
        AbmhoPerMeter,

        [UnitAlias("abmho/millimeter")]
        AbmhoPerMillimeter,

        [UnitAlias("abmho/micrometer")]
        AbmhoPerMicrometer,

        [UnitAlias("abmho/nanometer")]
        AbmhoPerNanometer
    }
   public class ConductivityCategory : IUnitCategory
{
    private readonly Dictionary<string, ConductivityUnit> aliasMap;
    private readonly Dictionary<ConductivityUnit, double> toSPerM;

    public ConductivityCategory()
    {
        aliasMap = new Dictionary<string, ConductivityUnit>();
        toSPerM = new Dictionary<ConductivityUnit, double>
        {
            { ConductivityUnit.SPerM, 1 },
            { ConductivityUnit.MhoPerMeter, 1 },
            { ConductivityUnit.MmhosPerCm, 0.1 },
            { ConductivityUnit.UmhosPerCm, 1e-4 },
            { ConductivityUnit.SPerCm, 100 },
            { ConductivityUnit.SPerMm, 1000 },
            { ConductivityUnit.SPerUm, 1e6 },
            { ConductivityUnit.SPerNm, 1e9 },
            { ConductivityUnit.MSPerM, 1e-3 },
            { ConductivityUnit.KSPerM, 1e3 },
            { ConductivityUnit.MSPerCm, 1e-1 },
            { ConductivityUnit.USPerM, 1e-6 },
            { ConductivityUnit.USPerCm, 1e-4 },
            { ConductivityUnit.AbmhoPerMeter, 1e9 },
            { ConductivityUnit.AbmhoPerMillimeter, 1e12 },
            { ConductivityUnit.AbmhoPerMicrometer, 1e15 },
            { ConductivityUnit.AbmhoPerNanometer, 1e18 }
        };

        LoadAlias<ConductivityUnit>(aliasMap);
    }

    public bool CanConvert(string from, string to)
    {
        return aliasMap.ContainsKey(from.ToLowerInvariant()) && aliasMap.ContainsKey(to.ToLowerInvariant());
    }

    public double Convert(string from, string to, double value)
    {
        ConductivityUnit fromUnit = aliasMap[from.ToLowerInvariant()];
        ConductivityUnit toUnit = aliasMap[to.ToLowerInvariant()];
        double valueInSPerM = value * toSPerM[fromUnit];
        return valueInSPerM / toSPerM[toUnit];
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
