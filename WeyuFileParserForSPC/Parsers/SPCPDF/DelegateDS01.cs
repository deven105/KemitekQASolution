using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WeyuFileParserForSPC.Parsers.SPCPDF
{
    internal class DelegateDS01
    {
        protected internal DataSet DSPDF = new DataSet();
        protected internal string StrCheckFileHeaderName { set; get; } = null;
        protected internal string StrCheckFileMiddleName { set; get; } = null;
    }
}
