using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using WeyuCore_H5;
using Microsoft.Office.Interop.Excel;
using System.IO;

namespace WeyuSPCService
{
    /// <summary>
    /// 中和酸量-初
    /// 中和酸量-中
    /// 中和酸量-後
    /// </summary>
    internal class ParseAlkalinityExcel : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot  { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; }=-1;

        public string SampleName{ get; set; }="NA";

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
                Workbook workbook = docObjs[0] as Workbook;
                _Worksheet worksheet = workbook.Sheets[1];
                Range range = worksheet.UsedRange;
                 // 讀取 C3 與 H3
                string sampleType1 =  GetCellStringValue(worksheet, 3, 2).Replace("流",""); // B3
                string sampleType2 = GetCellStringValue(worksheet, 3, 6).Replace("流","");   // F3
                string sampleType3 = GetCellStringValue(worksheet, 3, 10).Replace("流","");   // J3

                // 讀取初流、中流、後流的 Average 值
                double? initialFlowAverage = GetCellDoubleValue(worksheet, 16, 3); // C16
                double? middleFlowAverage = GetCellDoubleValue(worksheet, 16, 7);  // G16
                double? finalFlowAverage = GetCellDoubleValue(worksheet, 16, 11);  // K16


                // 將值塞到結果集合
                result.Add(new ParseRowData {Lot=Lot, ParameterName = "中和酸量-"+sampleType1, Value = initialFlowAverage ,Unit="mmol/kg"});
                result.Add(new ParseRowData {Lot=Lot, ParameterName = "中和酸量-"+sampleType2, Value = middleFlowAverage ,Unit="mmol/kg"});
                if (sampleType3!="")
                    result.Add(new ParseRowData { Lot=Lot,ParameterName = "中和酸量-"+sampleType3, Value = finalFlowAverage ,Unit="mmol/kg"});
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail { Message = $"Parse Excel 失敗：{ex.Message} StackTrace :{ex.StackTrace}", Type = LogType.Error });
            }

            return result;
        }


        // 小工具方法，安全讀取 Excel 數字
        private double? GetCellDoubleValue(_Worksheet sheet, int row, int col)
        {
            Range cell = sheet.Cells[row, col];
            if (cell != null && cell.Value2 != null)
            {
                double value;
                if (double.TryParse(cell.Value2.ToString(), out value))
                {
                    return value;
                }
            }
            return null;
        }
        
        // 小工具方法，安全讀取 Excel 數字
        private string GetCellStringValue(_Worksheet sheet, int row, int col)
        {
            Range cell = sheet.Cells[row, col];
            if (cell != null && cell.Value2 != null)
            {
                
                return Convert.ToString(cell.Value2);
            }
            return "";
        }

    }
}
