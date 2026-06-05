using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WeyuFileParserForSPC.Parsers.SPCPDF
{
    internal class ZZ_JSR_SPC_FILENAME_CTRL_INFOModel
    {
        public string EQP_NAME { set; get; } //Q27-6
        public string SPC_GROUP_NAME { set; get; } //JSR-OQC(Analysis)
        public string CTRL_NAME { set; get; } //0.56~0.75%
        public string StrIMF { set; get; }
    }
}
