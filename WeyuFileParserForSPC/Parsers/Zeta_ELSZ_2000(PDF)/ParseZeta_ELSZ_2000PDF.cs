using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using WeyuCore_H5;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.parser;
using System.Text;
using Microsoft.Office.Interop.Excel;

namespace WeyuSPCService
{
    internal class ParseZeta_ELSZ_2000PDF : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; }=-1;
        public string SampleName{ get; set; }="NA";
        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
        
                // 從外部傳入的 docObj 獲取 PdfReader 對象
                PdfReader pdfReader = docObjs[0] as PdfReader;

                if (pdfReader == null)
                {
                    log.SubMessages.Add(new LogDetail { Message = "傳入的 docObj 無法轉換為 PdfReader 物件", Type = LogType.Error });
                    return result;
                }

                log.SubMessages.Add(new LogDetail { Message = $"開始解析 PDF 文件: {Files[0].FullName}", Type = LogType.Info });

                // 從 PDF 提取文字
                string pdfText = ExtractTextFromPDF(pdfReader);

                // 提取所需數據
                List<ZetaData> zetaDataList = ExtractZetaPotentialData(pdfText);

                if (zetaDataList.Count == 0)
                {
                    log.SubMessages.Add(new LogDetail { Message = "無法從 PDF 中提取所需數據", Type = LogType.Error });
                    return result;
                }

                // 將提取的數據轉換為 ParseRowData
                foreach (var zetaData in zetaDataList)
                {
                    // 根據 Lot 結尾確定參數名稱
                    string parameterName = "Zeta";
                    if (zetaData.Lot.EndsWith("-I"))
                    {
                        parameterName = "Zeta-初";
                    }
                    else if (zetaData.Lot.EndsWith("-M"))
                    {
                        parameterName = "Zeta-中";
                    }
                    else if (zetaData.Lot.EndsWith("-F"))
                    {
                        parameterName = "Zeta-後";
                    }

                    result.Add(new ParseRowData
                    {
                        Lot=Lot,
                        ParameterName = parameterName,
                        Value = zetaData.ZetaPotentialValue,
                        Unit = "mV"
                    });

                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"提取數據: {parameterName}, {zetaData.Lot}_{zetaData.DateTime}, Zeta Potential: {zetaData.ZetaPotentialValue} mV",
                        Type = LogType.Info
                    });
                }


                log.SubMessages.Add(new LogDetail { Message = $"成功從 PDF 中提取 {result.Count} 筆數據", Type = LogType.Info });
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail { Message = $"PDF 解析失敗: {ex.Message}", Type = LogType.Error });
                log.SubMessages.Add(new LogDetail { Message = $"錯誤詳情: {ex.StackTrace}", Type = LogType.Error });
            }

            return result;
        }

        private string ExtractTextFromPDF(PdfReader reader)
        {
            StringBuilder text = new StringBuilder();

            for (int page = 1; page <= reader.NumberOfPages; page++)
            {
                text.Append(PdfTextExtractor.GetTextFromPage(reader, page));
            }

            return text.ToString();
        }

        private List<ZetaData> ExtractZetaPotentialData(string pdfText)
        {
            List<ZetaData> results = new List<ZetaData>();

            // 尋找表格數據的正則表達式模式
            // 匹配格式: 數字 文件名(如 4G251AW-F) 日期(如 20240729) 時間(如 160751) 後跟 Zeta Potential 值
            var pattern = @"(?<Lot>[A-Z0-9\-]+)_(?<Date>\d{8})_(?<Time>\d{6})\s+\d+\s+\d{2}:\d{2}:\d{2}\s+NA\s+(?<ZetaPotential>-?\d+\.\d+)";

            Regex regex = new Regex(pattern);
            var matches = regex.Matches(pdfText);

            foreach (Match match in matches)
            {
                // 從匹配結果提取文件名和數值
                string lot = $"{match.Groups["Lot"].Value}";
                string dateTime = $"{match.Groups["Date"].Value}_{match.Groups["Time"].Value}";
                double zetaPotential;

                if (double.TryParse(match.Groups["ZetaPotential"].Value, out zetaPotential))
                {
                    results.Add(new ZetaData
                    {
                        Lot = lot,
                        DateTime = dateTime,
                        ZetaPotentialValue = zetaPotential
                    });
                }
                
            }

            return results;
        }

        // 修改 ZetaData 類別，添加 DateTime 屬性
        private class ZetaData
        {
            public string Lot { get; set; }
            public string DateTime { get; set; }
            public double ZetaPotentialValue { get; set; }
        }

    }
}
