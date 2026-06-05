using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;


namespace WeyuSPCService
{
  public class UnitConversionService
{
    private readonly List<IUnitCategory> categories;

    public UnitConversionService()
    {
        categories = new List<IUnitCategory>
        {
            new LengthCategory(),
            new ConductivityCategory()
        };
    }

    public double ConvertUnit(string from, string to, double value)
    {
        foreach (var category in categories)
        {
            if (category.CanConvert(from, to))
                return category.Convert(from, to, value);
        }
        throw new NotSupportedException("不支援的單位轉換類型：" + from + " → " + to);
    }
}

}
