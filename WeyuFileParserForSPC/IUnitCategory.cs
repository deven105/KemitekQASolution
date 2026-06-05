using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WeyuSPCService
{
    public interface IUnitCategory
    {
        bool CanConvert(string from, string to);
        double Convert(string from, string to, double value);
    }
}
