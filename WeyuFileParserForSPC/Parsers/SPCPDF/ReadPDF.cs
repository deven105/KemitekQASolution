using iTextSharp.text.pdf;
using iTextSharp.text.pdf.parser;
using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Media;
using WeyuSPCService;

namespace WeyuFileParserForSPC.Parsers.SPCPDF
{
    internal class ReadPDF : IDocParseType
    {
        // 實作介面要求的屬性
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";
        private string SPCGroupName { get; set; }
        private static DelegateDS01 OBJ = null;
        ZZ_JSR_SPC_FILENAME_CTRL_INFODAL ConnDB = new ZZ_JSR_SPC_FILENAME_CTRL_INFODAL();
        ZZ_JSR_SPC_FILENAME_CTRL_INFOModel model = new ZZ_JSR_SPC_FILENAME_CTRL_INFOModel();
        protected internal ReadPDF(string StrSPCGroupName)
        {
            SPCGroupName = StrSPCGroupName;
        }
        /// <summary>
        /// Q27-4
        /// </summary>
        /// <param name="docObjs"></param>
        /// <param name="log"></param>
        /// <param name="spcGroup"></param>
        /// <returns></returns>
        /// <exception cref="Exception"></exception>
        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            string StrDirPath = ConfigurationManager.AppSettings["QARootPath"];
            if (docObjs == null || docObjs.Count == 0) throw new Exception("找不到 PDF 物件");
            System.Data.DataTable dtPDF = null;
            decimal TotalColValue = 0;
            var result = new List<ParseRowData>();
            if (docObjs == null || docObjs.Count == 0)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"⚠️ 找不到 PDF 檔案。",
                    Type = LogType.Error
                });
                return result;
            }
            if (!log.FileName.Trim().Contains("-1") && !log.FileName.Trim().Contains("-2"))
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"⚠️ 找不到 PDF 檔案。",
                    Type = LogType.Error
                });
                throw new Exception("找不到 PDF 檔案");
            }
            try
            {
                dtPDF = ReadPDFMethod(log.FileName, StrDirPath);
                if (dtPDF == null || dtPDF.Rows.Count == 0)
                {
                    // 1. 記錄錯誤訊息到 log 物件中 (畫面或 Log 檔看得到)
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = string.Format($@"⚠️ 在檔案中找不到名為 {log.FileName} 的工作表。"),
                        Type = LogType.Error
                    });
                    // 2. 直接回傳空結果，讓源頭迴圈可以繼續跑下一個檔案
                    return result;
                    throw new Exception($@"找不到 {log.FileName} ,PDF 物件");
                }
                string StrTableName = dtPDF.TableName;
                if (OBJ==null) 
                {
                    OBJ = new DelegateDS01();
                    OBJ.DSPDF.Tables.Add("ResultDT");
                    OBJ.DSPDF.Tables["ResultDT"].TableName = "ResultDT";
                    OBJ.DSPDF.Tables["ResultDT"].Columns.Add("microns", typeof(string));
                    OBJ.DSPDF.Tables["ResultDT"].Columns.Add("#/mL", typeof(decimal));
                }
                //System.IO.Path.GetFileName(log.FileName).Split('-')[0]="26E151BG"
                //System.IO.Path.GetFileName(log.FileName).Split('-')[1]="I"
                if (string.IsNullOrEmpty(OBJ.StrCheckFileHeaderName)) 
                {
                    OBJ.StrCheckFileHeaderName = System.IO.Path.GetFileName(log.FileName).Split('-')[0];
                }
                if (string.IsNullOrEmpty(OBJ.StrCheckFileMiddleName)) 
                {
                    OBJ.StrCheckFileMiddleName = System.IO.Path.GetFileName(log.FileName).Split('-')[1];
                }
                if (!OBJ.StrCheckFileHeaderName.Trim().Contains(Lot) || !OBJ.StrCheckFileMiddleName.Trim().Contains(SampleName))
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"⚠️ 讀取失敗,PDF檔案不同坯。",
                        Type = LogType.Error
                    });
                    throw new Exception("讀取失敗,PDF檔案不同坯");
                }
                OBJ.DSPDF.Tables.Add(dtPDF);
                // 🎯 [中斷點請設在這裡] 🎯
                // 此時 dtExcel 已完整裝載 WEYU 工作表的資料
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"✅ {dtPDF.TableName}讀取成功：取得 {dtPDF.Rows.Count} 列資料",
                    Type = LogType.Info
                });
                foreach (DataRow Row1 in dtPDF.Rows)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"✅ {Row1["microns"].ToString()} {Row1["#/mL"].ToString()} ",
                        Type = LogType.Info
                    });
                }
            }
            catch (Exception ex)
            {
                OBJ.DSPDF = null;
                OBJ.StrCheckFileHeaderName = null;
                OBJ.StrCheckFileMiddleName = null;
                OBJ = null;
                log.SubMessages.Add(new LogDetail { Message = $"❌ 解析失敗: {ex.Message}", Type = LogType.Error });
            }
            if (OBJ != null && OBJ.DSPDF != null && OBJ.DSPDF.Tables.Count==3)
            {
                if (OBJ.DSPDF.Tables[1].Rows.Count != OBJ.DSPDF.Tables[2].Rows.Count)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"⚠️ 管制項目數量不同。",
                        Type = LogType.Error
                    });
                    return result;
                }
                for (int rowindex = 0; rowindex < OBJ.DSPDF.Tables[1].Rows.Count; rowindex++)
                {
                    OBJ.DSPDF.Tables["ResultDT"].Rows.Add(new object[] {
                                    OBJ.DSPDF.Tables[1].Rows[rowindex]["microns"].ToString()
                                });
                    TotalColValue = (decimal.Parse(OBJ.DSPDF.Tables[1].Rows[rowindex]["#/mL"].ToString()) +
                        decimal.Parse(OBJ.DSPDF.Tables[2].Rows[rowindex]["#/mL"].ToString())) / 2;
                    OBJ.DSPDF.Tables["ResultDT"].Rows[rowindex]["#/mL"] = TotalColValue;
                }
                if (OBJ.DSPDF.Tables["ResultDT"] == null || dtPDF.Rows.Count == 0)
                {
                    // 1. 記錄錯誤訊息到 log 物件中 (畫面或 Log 檔看得到)
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"⚠️ 讀取PDF檔案內容失敗,請確定PDF內容格式!",
                        Type = LogType.Error
                    });
                    // 2. 直接回傳空結果，讓源頭迴圈可以繼續跑下一個檔案
                    return result;
                    throw new Exception("讀取PDF檔案內容失敗,請確定PDF內容格式!");
                }
                string StrNormalColName = string.Empty;
                string StrIMF = string.Empty;
                System.Data.DataTable CTRL_NAMEDT = null;
                switch (OBJ.DSPDF.Tables[1].TableName.Split('-')[1]?.ToString().Trim().ToUpper())
                {
                    case "I":
                        StrIMF = "初";
                        break;
                    case "M":
                        StrIMF = "中";
                        break;
                    case "F":
                        StrIMF = "後";
                        break;
                }
                foreach (DataRow row in OBJ.DSPDF.Tables["ResultDT"].Rows)
                {
                    // 1. 抓取批號 (LOT)
                    string currentLot = OBJ.DSPDF.Tables[1].TableName.Split('-')[0]?.ToString();
                    // 2. 基本過濾 (過濾空值、0、Excel 錯誤代碼)
                    if (string.IsNullOrEmpty(currentLot))
                        continue;

                    //資料庫抓到的CTRL_NAME格式為"0.56~0.75 um-初(8倍)",
                    //PDF抓到的microns格式為"0.56~0.75",所以要同時包含才是正確的對應
                    this.model = new ZZ_JSR_SPC_FILENAME_CTRL_INFOModel 
                    {
                        EQP_NAME = EquipmentName,
                        SPC_GROUP_NAME = SPCGroupName,
                        CTRL_NAME = row["microns"].ToString().Trim(),
                        StrIMF = StrIMF
                    };
                    CTRL_NAMEDT = ConnDB.Get_CTRL_NAME(this.model, log);
                    if (CTRL_NAMEDT.Rows.Count == 0) 
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $@"找不到對應的管制項目{this.model.CTRL_NAME}",
                            Type = LogType.Error
                        });
                        StrNormalColName = string.Empty;
                        continue;
                    }
                    //資料庫抓到的CTRL_NAME格式為"0.56~0.75 um-初(8倍)",
                    //PDF抓到的microns格式為"0.56~0.75",所以要同時包含才是正確的對應
                    if (CTRL_NAMEDT.Rows[0]["CTRL_NAME"].ToString().Contains(row["microns"].ToString().Trim()) &&
                        CTRL_NAMEDT.Rows[0]["CTRL_NAME"].ToString().Contains(StrIMF)) 
                    {
                        StrNormalColName = CTRL_NAMEDT.Rows[0]["CTRL_NAME"].ToString();
                    }
                    //StrNormalColName = row["microns"].ToString();
                    // 3. 遍歷數據欄位 (從 Index 1 開始，例如 D25-1, D50-1...)
                    for (int c = 0; c < OBJ.DSPDF.Tables["ResultDT"].Columns.Count; c++)
                    {
                        string colName = OBJ.DSPDF.Tables["ResultDT"].Columns[c].ColumnName;
                        string rawVal = row[c]?.ToString();
                        if (double.TryParse(rawVal, out double doubleVal))
                        {
                            // 建立一筆主要的解析結果
                            var rowData = new ParseRowData
                            {
                                Lot = currentLot,//pdf檔名
                                ParameterName = StrNormalColName,// ml的欄位名稱;colName;CTRL_NAME;0.56~0.75 um-初(8倍)
                                Value = doubleVal,//pdf的#ml值
                                Unit = "",                 // 若無單位可留空
                                SampleName = OBJ.DSPDF.Tables[1].TableName.Split('-')[1]?.ToString(),// -I
                                Result = "",               // 正常資料保留空白
                            };
                            // 4. 填充來源資料 (SourceDataList)
                            // 系統通常會用這個來追溯這筆數值是從哪個檔案、哪個參數來的
                            rowData.SourceDataList.Add(new SourceData
                            {
                                ParameterName = colName,
                                OriginalValue = doubleVal,
                                SPCFileName = this.Files.FirstOrDefault()?.Name ?? "Unknown"
                            });
                            result.Add(rowData);
                        }
                    }
                }
                // 此時 OBJ.DSPDF 已完整裝載 PDF 的資料
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"✅ {OBJ.DSPDF.Tables[1].TableName} And {OBJ.DSPDF.Tables[2].TableName}讀取成功：取得 {OBJ.DSPDF.Tables["ResultDT"].Rows.Count} 列資料",
                    Type = LogType.Info
                });
                foreach (DataRow Row1 in OBJ.DSPDF.Tables["ResultDT"].Rows)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"✅ {Row1["microns"].ToString()} {Row1["#/mL"].ToString()} ",
                        Type = LogType.Info
                    });
                }
                OBJ.DSPDF = null;
                OBJ.StrCheckFileHeaderName = null;
                OBJ.StrCheckFileMiddleName = null;
                OBJ = null;
            }
            return result;
        }

        private System.Data.DataTable ReadPDFMethod(string StrParamPDFPath,string StrParamDirPath)
        {
            string StrFileName = StrParamPDFPath;
            System.Data.DataTable PDFDT = new System.Data.DataTable();
            PDFDT.Columns.Add("microns", typeof(string));
            PDFDT.Columns.Add("#/mL", typeof(decimal));
            string[] sssArray = null;
            using (FileStream FileStream01 = new FileStream(StrFileName, FileMode.Open, FileAccess.Read))
            {
                PDFDT.TableName = System.IO.Path.GetFileName(StrFileName);
                using (iTextSharp.text.pdf.PdfReader READER = 
                    new iTextSharp.text.pdf.PdfReader(StrFileName))
                {
                    for (int i = 1; i <= READER.NumberOfPages; i++)
                    {
                        string StrContent = iTextSharp.text.pdf.parser.PdfTextExtractor.GetTextFromPage(READER, i, new SimpleTextExtractionStrategy());
                        var lines = StrContent.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
                        for (int RowIndex = 18; RowIndex < lines.Count(); RowIndex++)
                        {
                            sssArray = lines[RowIndex].Split(new[] { " " }, StringSplitOptions.RemoveEmptyEntries);
                            PDFDT.Rows.Add(new object[] { string.Format("{0}", sssArray[0] + sssArray[1].ToString().Trim().Replace("---","~") + sssArray[2]), sssArray[5] });
                        }
                    }
                }
            }
            return PDFDT;
        }

        protected internal System.Collections.Generic.List<FileModel>
            GetAllExcelFilesMethod(FileModel model)
        {
            try
            {
                //取檔案所在的資料夾路徑
                //string StrDirPath = model.FilePath;
                System.Collections.Generic.List<FileModel> List01 =
                    new System.Collections.Generic.List<FileModel>();

                System.Collections.Generic.IEnumerable<System.IO.FileInfo> GetFiles =
                    FindAllFiles(model);

                var CreateLinq = from a in GetFiles
                                 where a.Extension.ToLower() == ".pdf"
                                 select new FileModel
                                 {
                                     FilePath = a.Name,
                                     FileFullPath = a.FullName
                                 };
                foreach (FileModel Element in CreateLinq)
                {
                    List01.Add(new FileModel
                    {
                        FilePath = Element.FilePath,
                        FileFullPath = Element.FileFullPath
                    });
                }
                return List01;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

        protected internal System.Collections.Generic.List<System.IO.FileInfo>
            FindAllFiles(FileModel model)
        {
            try
            {
                //取檔案所在的資料夾路徑
                if (!System.IO.Directory.Exists(model.FilePath))
                {
                    throw new System.IO.DirectoryNotFoundException();
                }
                string[] StrFileArray = null;
                StrFileArray = System.IO.Directory.GetFiles(model.FilePath, "*.*",
                    System.IO.SearchOption.TopDirectoryOnly);

                System.Collections.Generic.List<System.IO.FileInfo> List01 =
                    new System.Collections.Generic.List<System.IO.FileInfo>();
                foreach (string Str in StrFileArray)
                {
                    List01.Add(new System.IO.FileInfo(Str));
                }
                return List01;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        ///判斷是否有檔案被使用中
        public bool IsFileInUse(string FileName)
        {
            bool inUse = true;
            System.IO.FileStream fs = null;
            try
            {
                fs = new System.IO.FileStream(FileName, FileMode.Open, FileAccess.Read, FileShare.None);
                inUse = false;
            }
            catch
            {
            }
            finally
            {
                if (fs != null)
                    fs.Close();
            }
            // true表示正在使用, false沒有使用
            return inUse;
        }






    }
}
