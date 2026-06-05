using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using WeyuCore_H5;
using WeyuCore_H5.Models.JSR;
using System.Text;
using System.Linq;
using System.Windows.Documents;
using System.Windows.Xps.Packaging;
using System.Windows.Markup;
using System.Xml;
using System.IO.Packaging;
using System.Threading;

namespace WeyuSPCService
{
    internal class ParseParticleAGCXPS : IDocParseType
    {
        private readonly JSRService _jsrService;

        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        public ParseParticleAGCXPS(JSRService jsrService = null)
        {
            _jsrService = jsrService;
            Files = new List<FileInfo>();
        }

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log,string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
                // 檢查是否有兩個 XPS 檔案傳入
                if (docObjs == null || docObjs.Count < 2)
                {
                    log.SubMessages.Add(new LogDetail { Message = "需要傳入兩個 XPS 檔案進行解析", Type = LogType.Error });
                    return result;
                }

                // 從外部傳入的 docObj 獲取第一個 XpsDocument 對象
                XpsDocument xpsDoc1 = docObjs[0] as XpsDocument;
                if (xpsDoc1 == null)
                {
                    log.SubMessages.Add(new LogDetail { Message = "第一個 docObj 無法轉換為 XpsDocument 物件", Type = LogType.Error });
                    return result;
                }

                // 從外部傳入的 docObj 獲取第二個 XpsDocument 對象
                XpsDocument xpsDoc2 = docObjs[1] as XpsDocument;
                if (xpsDoc2 == null)
                {
                    log.SubMessages.Add(new LogDetail { Message = "第二個 docObj 無法轉換為 XpsDocument 物件", Type = LogType.Error });
                    return result;
                }

                log.SubMessages.Add(new LogDetail { Message = $"開始解析第一個 XPS 文件", Type = LogType.Info });
                string xpsText1 = ExtractTextFromXPS(xpsDoc1, log);

                log.SubMessages.Add(new LogDetail { Message = $"開始解析第二個 XPS 文件", Type = LogType.Info });
                string xpsText2 = ExtractTextFromXPS(xpsDoc2, log);

                // 處理第一個 XPS 的數據
                List<ParticleData> particleDataList1 = ExtractSpecificParticleData(xpsText1, log, "XPS 1");

                // 處理第二個 XPS 的數據
                List<ParticleData> particleDataList2 = ExtractSpecificParticleData(xpsText2, log, "XPS 2");

                // 進行比較並生成結果
                CompareAndGenerateResults(particleDataList1, particleDataList2, result, log, spcGroup);
                //將result value為 null的項目移除
                result.RemoveAll(r => r.Value == null);

                log.SubMessages.Add(new LogDetail { Message = $"成功產生 {result.Count} 筆分析結果", Type = LogType.Info });
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail { Message = $"XPS 解析失敗: {ex.Message}", Type = LogType.Error });
                log.SubMessages.Add(new LogDetail { Message = $"錯誤詳情: {ex.StackTrace}", Type = LogType.Error });
            }

            return result;
        }

        /// <summary>
        /// 從 XPS 文件提取文字內容 - 精簡版本，僅使用 XpsDocument 對象
        /// </summary>
        private string ExtractTextFromXPS(XpsDocument xpsDoc, LogEntry log)
        {
            if (xpsDoc == null)
            {
                log.SubMessages.Add(new LogDetail { Message = "無效的 XPS 文件物件", Type = LogType.Error });
                return string.Empty;
            }

            StringBuilder textContent = new StringBuilder();

            try
            {
                // 方法一: 嘗試使用 Package 從物件直接讀取（不使用檔案路徑）
                log.SubMessages.Add(new LogDetail { Message = "嘗試使用直接 Package 方法讀取", Type = LogType.Info });
                try
                {
                    // 嘗試使用反射獲取 XpsDocument 的 Package 屬性
                    var packageProperty = xpsDoc.GetType().GetProperty("Package",
                        System.Reflection.BindingFlags.Instance |
                        System.Reflection.BindingFlags.NonPublic |
                        System.Reflection.BindingFlags.Public);

                    if (packageProperty != null)
                    {
                        Package package = packageProperty.GetValue(xpsDoc) as Package;
                        if (package != null)
                        {
                            string packageText = ExtractTextFromPackage(package);
                            if (!string.IsNullOrEmpty(packageText))
                            {
                                textContent.Append(packageText);
                                log.SubMessages.Add(new LogDetail { Message = "成功通過 Package 屬性讀取文字", Type = LogType.Info });
                                return textContent.ToString();
                            }
                        }
                    }
                }
                catch (Exception packageEx)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"直接 Package 讀取失敗: {packageEx.Message}",
                        Type = LogType.Warn
                    });
                }

                // 方法二: 在 STA 執行緒上讀取 FixedDocumentSequence
                log.SubMessages.Add(new LogDetail { Message = "嘗試在 STA 執行緒上讀取 XPS 文件", Type = LogType.Info });

                string staResult = RunInStaThread(() =>
                {
                    try
                    {
                        var fixedDocSeq = xpsDoc.GetFixedDocumentSequence();
                        if (fixedDocSeq != null)
                        {
                            return ExtractTextFromFixedDocumentSequence(fixedDocSeq);
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"STA 執行緒中讀取失敗: {ex.Message}");
                    }
                    return string.Empty;
                });

                if (!string.IsNullOrEmpty(staResult))
                {
                    textContent.Append(staResult);
                    log.SubMessages.Add(new LogDetail { Message = "成功在 STA 執行緒中讀取文字", Type = LogType.Info });
                    return textContent.ToString();
                }

                // 方法三: 嘗試使用 FixedDocumentSequenceReader
                log.SubMessages.Add(new LogDetail { Message = "嘗試使用 FixedDocumentSequenceReader 讀取", Type = LogType.Info });
                try
                {
                    var reader = xpsDoc.FixedDocumentSequenceReader;
                    if (reader != null)
                    {
                        string readerText = ExtractTextFromReader(reader);
                        if (!string.IsNullOrEmpty(readerText))
                        {
                            textContent.Append(readerText);
                            log.SubMessages.Add(new LogDetail { Message = "成功使用 FixedDocumentSequenceReader 讀取文字", Type = LogType.Info });
                            return textContent.ToString();
                        }
                    }
                }
                catch (Exception readerEx)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"FixedDocumentSequenceReader 讀取失敗: {readerEx.Message}",
                        Type = LogType.Warn
                    });
                }

                // 如果文字內容為空，記錄警告
                if (textContent.Length == 0)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = "所有讀取方法都失敗，無法從 XPS 文件中提取文字",
                        Type = LogType.Error
                    });
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"提取 XPS 文字時發生未處理的錯誤: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return textContent.ToString();
        }

        /// <summary>
        /// 在 STA 執行緒上執行方法
        /// </summary>
        private string RunInStaThread(Func<string> action)
        {
            string result = string.Empty;

            // 創建一個 STA 執行緒
            Thread thread = new Thread(() =>
            {
                try
                {
                    result = action();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"STA 執行緒中發生錯誤: {ex.Message}");
                }
            });

            // 設置為 STA 模式
            thread.SetApartmentState(ApartmentState.STA);

            // 啟動執行緒並等待完成
            thread.Start();
            thread.Join();

            return result;
        }

        /// <summary>
        /// 從 XpsDocumentReader 提取文字
        /// </summary>
        private string ExtractTextFromReader(IXpsFixedDocumentSequenceReader reader)
        {
            StringBuilder textContent = new StringBuilder();

            try
            {
                // 遍歷所有文件
                for (int i = 0; i < reader.FixedDocuments.Count; i++)
                {
                    var docReader = reader.FixedDocuments[i];

                    // 遍歷所有頁面
                    for (int j = 0; j < docReader.FixedPages.Count; j++)
                    {
                        var pageReader = docReader.FixedPages[j];

                        try
                        {
                            // 嘗試方法1: 直接從 XmlReader 讀取
                            if (pageReader.XmlReader != null)
                            {
                                try
                                {
                                    // 創建一個新的 XmlReader 的副本，因為我們需要從頭開始讀取
                                    using (MemoryStream ms = new MemoryStream())
                                    {
                                        // 將當前 XmlReader 的內容轉儲到字符串
                                        XmlDocument tempDoc = new XmlDocument();

                                        // 創建一個新的 XmlReader 對象，因為原始的可能已經被讀取過
                                        string uri = pageReader.Uri.ToString();

                                        // 嘗試從 Uri 獲取 XML 內容
                                        string xmlString = "";
                                        bool xmlObtained = false;

                                        // 如果有 Stream 屬性，嘗試使用反射獲取
                                        try
                                        {
                                            var streamProperty = pageReader.GetType().GetProperty("Stream",
                                                System.Reflection.BindingFlags.Instance |
                                                System.Reflection.BindingFlags.Public |
                                                System.Reflection.BindingFlags.NonPublic);

                                            if (streamProperty != null)
                                            {
                                                var stream = streamProperty.GetValue(pageReader) as Stream;
                                                if (stream != null && stream.CanRead)
                                                {
                                                    // 保存當前位置
                                                    long position = stream.Position;
                                                    try
                                                    {
                                                        // 重置到流的開始
                                                        stream.Position = 0;

                                                        // 讀取流的內容
                                                        using (StreamReader sr = new StreamReader(stream, Encoding.UTF8, true, 4096, true))
                                                        {
                                                            xmlString = sr.ReadToEnd();
                                                            xmlObtained = true;
                                                        }
                                                    }
                                                    finally
                                                    {
                                                        // 恢復原來的位置
                                                        stream.Position = position;
                                                    }
                                                }
                                            }
                                        }
                                        catch (Exception)
                                        {
                                            // 忽略反射獲取流的錯誤
                                        }

                                        // 如果還沒有獲取到 XML，嘗試讀取原始 XmlReader
                                        if (!xmlObtained)
                                        {
                                            try
                                            {
                                                // 嘗試克隆 XmlReader 或重新創建一個
                                                XmlReaderSettings settings = new XmlReaderSettings();

                                                // 創建一個 StringBuilder 來捕獲 XML 內容
                                                StringBuilder sb = new StringBuilder();

                                                // 使用現有的 XmlReader
                                                XmlReader currentReader = pageReader.XmlReader;

                                                // 嘗試讀取 XmlReader 的當前狀態
                                                if (currentReader.ReadState == ReadState.Initial)
                                                {
                                                    while (currentReader.Read())
                                                    {
                                                        switch (currentReader.NodeType)
                                                        {
                                                            case XmlNodeType.Element:
                                                                sb.Append("<").Append(currentReader.Name);
                                                                if (currentReader.HasAttributes)
                                                                {
                                                                    for (int k = 0; k < currentReader.AttributeCount; k++)
                                                                    {
                                                                        currentReader.MoveToAttribute(k);
                                                                        sb.Append(" ").Append(currentReader.Name).Append("=\"")
                                                                          .Append(currentReader.Value).Append("\"");
                                                                    }
                                                                    currentReader.MoveToElement();
                                                                }
                                                                sb.Append(">");
                                                                break;

                                                            case XmlNodeType.Text:
                                                                sb.Append(currentReader.Value);
                                                                break;

                                                            case XmlNodeType.EndElement:
                                                                sb.Append("</").Append(currentReader.Name).Append(">");
                                                                break;
                                                        }
                                                    }
                                                    xmlString = sb.ToString();
                                                    xmlObtained = true;
                                                }
                                            }
                                            catch (Exception)
                                            {
                                                // 忽略 XmlReader 讀取錯誤
                                            }
                                        }

                                        // 如果成功獲取了 XML 內容
                                        if (xmlObtained && !string.IsNullOrEmpty(xmlString))
                                        {
                                            // 從 XML 提取文字
                                            string extractedText = ExtractTextFromXaml(xmlString);
                                            if (!string.IsNullOrEmpty(extractedText))
                                            {
                                                textContent.AppendLine(extractedText);
                                            }
                                        }
                                    }
                                }
                                catch (Exception)
                                {
                                    // 忽略 XmlReader 處理錯誤
                                }
                            }
                        }
                        catch (Exception)
                        {
                            // 忽略頁面讀取錯誤
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"從 XpsDocumentReader 提取文字時發生錯誤: {ex.Message}");
                throw;
            }

            return textContent.ToString();
        }

        /// <summary>
        /// 從 FixedDocumentSequence 提取文字
        /// </summary>
        private string ExtractTextFromFixedDocumentSequence(FixedDocumentSequence fixedDocSeq)
        {
            StringBuilder textContent = new StringBuilder();

            try
            {
                // 從 DocumentReference 中提取每個文件的文字
                foreach (DocumentReference docRef in fixedDocSeq.References)
                {
                    FixedDocument fixedDoc = docRef.GetDocument(false);
                    if (fixedDoc != null)
                    {
                        foreach (PageContent pageContent in fixedDoc.Pages)
                        {
                            if (pageContent != null)
                            {
                                FixedPage fixedPage = pageContent.GetPageRoot(false);
                                if (fixedPage != null)
                                {
                                    // 轉換 FixedPage 為 XAML 並提取文字
                                    string xaml = XamlWriter.Save(fixedPage);
                                    string pageText = ExtractTextFromXaml(xaml);
                                    textContent.AppendLine(pageText);
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"從 FixedDocumentSequence 提取文字時發生錯誤: {ex.Message}");
                throw;
            }

            return textContent.ToString();
        }

        /// <summary>
        /// 從 XAML 文字中提取純文字
        /// </summary>
        private string ExtractTextFromXaml(string xaml)
        {
            if (string.IsNullOrEmpty(xaml))
                return string.Empty;

            StringBuilder extractedText = new StringBuilder();

            try
            {
                // 尋找所有 Run 標籤中的文字
                var textMatches = Regex.Matches(xaml, "<Run[^>]*>([^<]+)</Run>");
                foreach (Match match in textMatches)
                {
                    if (match.Groups.Count > 1 && !string.IsNullOrEmpty(match.Groups[1].Value))
                    {
                        extractedText.Append(match.Groups[1].Value);
                        extractedText.Append(" ");
                    }
                }

                // 尋找 Glyphs 標籤中的 UnicodeString 屬性
                var glyphMatches = Regex.Matches(xaml, "<Glyphs[^>]*UnicodeString=\"([^\"]+)\"");
                foreach (Match match in glyphMatches)
                {
                    if (match.Groups.Count > 1 && !string.IsNullOrEmpty(match.Groups[1].Value))
                    {
                        extractedText.Append(match.Groups[1].Value);
                        extractedText.Append(" ");
                    }
                }

                // 尋找一般的 TextBlock 文字
                var blockMatches = Regex.Matches(xaml, "<TextBlock[^>]*>([^<]+)</TextBlock>");
                foreach (Match match in blockMatches)
                {
                    if (match.Groups.Count > 1 && !string.IsNullOrEmpty(match.Groups[1].Value))
                    {
                        extractedText.Append(match.Groups[1].Value);
                        extractedText.Append(" ");
                    }
                }

                // 尋找任何純文字節點
                var plainTextMatches = Regex.Matches(xaml, ">([^<]+)<");
                foreach (Match match in plainTextMatches)
                {
                    if (match.Groups.Count > 1)
                    {
                        string text = match.Groups[1].Value.Trim();
                        if (!string.IsNullOrEmpty(text))
                        {
                            extractedText.Append(text);
                            extractedText.Append(" ");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"從 XAML 提取文字時發生錯誤: {ex.Message}");
            }

            return extractedText.ToString();
        }

        /// <summary>
        /// 直接從 Package 提取文字內容
        /// </summary>
        private string ExtractTextFromPackage(Package package)
        {
            StringBuilder textContent = new StringBuilder();

            try
            {
                // 取得封裝中的所有部分
                foreach (PackagePart part in package.GetParts())
                {
                    // 尋找可能包含文字的部分 (.fdoc, .fpage, 或文件關聯)
                    string uri = part.Uri.ToString().ToLower();
                    if (uri.EndsWith(".fdoc") || uri.EndsWith(".fpage") || uri.EndsWith(".piece") || uri.EndsWith(".rels"))
                    {
                        try
                        {
                            using (Stream stream = part.GetStream())
                            using (StreamReader sr = new StreamReader(stream))
                            {
                                string content = sr.ReadToEnd();
                                string extractedText = ExtractTextFromXaml(content);
                                if (!string.IsNullOrEmpty(extractedText))
                                {
                                    textContent.AppendLine(extractedText);
                                }
                            }
                        }
                        catch (Exception partEx)
                        {
                            Console.WriteLine($"讀取 Package 部分時發生錯誤: {partEx.Message}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"從 Package 提取文字時發生錯誤: {ex.Message}");
                throw;
            }

            return textContent.ToString();
        }

        /// <summary>
        /// 從 XPS 文字中提取特定粒徑的 partPerMl 數據
        /// </summary>
        private List<ParticleData> ExtractSpecificParticleData(string xpsText, LogEntry log, string xpsIdentifier)
        {
            List<ParticleData> results = new List<ParticleData>();

            // 目標直徑值
            List<double> targetDiameters = new List<double> { 0.56, 0.97, 0.57, 0.93};
            HashSet<double> foundDiameters = new HashSet<double>();

            try
            {
                // 提取粒徑分布表格數據 - 修改正則表達式以支援科學符號
                var tablePattern = @"([0-9.]+)\s+([0-9]+)\s+([0-9]+)\s+([0-9.]+[Ee][+-]?[0-9]+|[0-9.]+)";
                var tableMatches = Regex.Matches(xpsText, tablePattern);

                foreach (Match match in tableMatches)
                {
                    // 現在只需要 4 個群組（直徑、# Part.、Cum Num、# Part./ml）
                    if (match.Groups.Count >= 5)
                    {
                        string diameter = match.Groups[1].Value;
                        string partPerMl = match.Groups[4].Value;

                        double diameterValue;
                        if (double.TryParse(diameter, System.Globalization.NumberStyles.Float,
                            System.Globalization.CultureInfo.InvariantCulture, out diameterValue))
                        {
                            // 檢查是否為目標直徑且尚未記錄
                            if (targetDiameters.Contains(diameterValue) && !foundDiameters.Contains(diameterValue))
                            {
                                double partPerMlValue;
                                // 使用 NumberStyles.Float | NumberStyles.AllowExponent 來支援科學符號
                                if (double.TryParse(partPerMl, 
                                    System.Globalization.NumberStyles.Float | System.Globalization.NumberStyles.AllowExponent,
                                    System.Globalization.CultureInfo.InvariantCulture, out partPerMlValue))
                                {
                                    results.Add(new ParticleData
                                    {
                                        Diameter = diameterValue,
                                        Value = partPerMlValue,
                                        Unit = "Part/mL"
                                    });

                                    // 標記此直徑已經處理過
                                    foundDiameters.Add(diameterValue);

                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"{xpsIdentifier} - 找到直徑 {diameterValue} μm 的 Part/mL 值: {partPerMlValue:E2} (原始值: {partPerMl})",
                                        Type = LogType.Info
                                    });
                                }
                                else
                                {
                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"{xpsIdentifier} - 無法解析直徑 {diameterValue} μm 的 Part/mL 值: {partPerMl}",
                                        Type = LogType.Warn
                                    });
                                }
                            }
                        }
                    }
                }

                // 記錄成功提取的數據數量
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"{xpsIdentifier} - 成功提取 {results.Count} 筆數據",
                    Type = LogType.Info
                });
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"{xpsIdentifier} - 解析數據時發生錯誤: {ex.Message}",
                    Type = LogType.Error
                });
            }

            return results;
        }
        private string GetAGCRawSampleName()
        {
            if (SampleName == "1" || SampleName == "49")
                return "-I";
            else
                return "-F";
        }
        /// <summary>
        /// 比較兩個 XPS 的數據並生成結果
        /// </summary>
        private void CompareAndGenerateResults(List<ParticleData> dataList1, List<ParticleData> dataList2, List<ParseRowData> result, LogEntry log,string spcGroup)
        {
            // 目標直徑值
           List<double> targetDiameters = new List<double> { 0.56, 0.97, 0.57, 0.93};
            string sampleDesc = SampleName;

            // 準備原始數據字典供補正使用
            var rawData1 = dataList1.ToDictionary(d => $"≧{d.Diameter}", d => d.Value);
            var rawData2 = dataList2.ToDictionary(d => $"≧{d.Diameter}", d => d.Value);

            Dictionary<string, double> correctedData = null;

            // 從檔案目錄載入補正設定
            if (Files != null && Files.Count > 0)
            {
                string fileDirectory = Path.GetDirectoryName(Files[0].FullName);
                if (!string.IsNullOrEmpty(fileDirectory))
                {
                    try
                    {
                        AccusizerDataCorrection.LoadAGCConfigFromDirectory(fileDirectory);
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"從目錄 {fileDirectory} 載入 AGC 補正設定",
                            Type = LogType.Info
                        });
                    }
                    catch (Exception ex)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"載入 AGC 補正設定檔失敗: {ex.Message}，使用預設設定",
                            Type = LogType.Warn
                        });
                    }
                }
            }

            // 嘗試取得料號並執行補正
            string partNumber = GetPartNumberFromLot(Lot, log);
            if (!string.IsNullOrEmpty(partNumber) && AccusizerDataCorrection.HasAGCCorrectionSettings(partNumber))
            {
                try
                {
                    correctedData = AccusizerDataCorrection.CorrectAGCParticleData(rawData1, rawData2, partNumber);
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"成功執行料號 {partNumber} 的 AGC 補正計算，處理 {correctedData.Count} 個參數",
                        Type = LogType.Info
                    });
                    foreach (var correctedItem in correctedData)
                    {
                        string paramKey = correctedItem.Key;
                        double correctedValue = correctedItem.Value;
                            
                        // 取得原始值
                        double originalValue1 = rawData1.TryGetValue(paramKey, out double val1) ? val1 : 0;
                        double originalValue2 = rawData2.TryGetValue(paramKey, out double val2) ? val2 : 0;
                        double originalAverage = (originalValue1 + originalValue2) / 2.0;
                            
                        // 取得補正公式資訊
                        string formula = "未提供";
                        try
                        {
                            // 嘗試從 AccusizerDataCorrection 取得補正公式
                            formula = AccusizerDataCorrection.GetCorrectionFormula(partNumber, paramKey) ?? "未提供";
                        }
                        catch (Exception ex)
                        {
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"取得補正公式失敗 - 參數: {paramKey}, 錯誤: {ex.Message}",
                                Type = LogType.Warn
                            });
                        }
                            
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"Nano 補正詳情 - 參數: {paramKey}, 原始值1: {originalValue1:F0}, 原始值2: {originalValue2:F0}, 原始平均: {originalAverage:F0}, 補正後: {correctedValue:F0}, 補正公式: {formula}",
                            Type = LogType.Info
                        });
                    }
 
                }
                catch (Exception ex)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"AGC 補正計算失敗: {ex.Message}，使用原始數據",
                        Type = LogType.Error
                    });
                    correctedData = null;
                }
            }
            else
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"批號 {Lot} 對應的料號 {partNumber ?? "未知"} 沒有 AGC 補正設定，使用原始數據",
                    Type = LogType.Info
                });
            }

            // 用於追蹤整體通過狀態
            bool allPassed = true;
            string failReason = string.Empty;

            // 收集每個直徑的結果，稍後會一次性添加到結果列表中
            Dictionary<double, ParseRowData> resultDict = new Dictionary<double, ParseRowData>();

            foreach (var diameter in targetDiameters)
            {
                double originalValue1 = rawData1.TryGetValue("≧" + diameter.ToString(), out double val1) ? val1 : 0;
                double originalValue2 = rawData2.TryGetValue("≧" + diameter.ToString(), out double val2) ? val2 : 0;


                // 找到對應直徑的數據
                var data1 = dataList1.FirstOrDefault(d => d.Diameter == diameter);
                var data2 = dataList2.FirstOrDefault(d => d.Diameter == diameter);

                if (data1 != null && data2 != null)
                {
                    // 計算大減小
                    double diff = Math.Abs(data1.Value - data2.Value);

                    // 計算平均值
                    double average = (data1.Value + data2.Value) / 2.0;

                    // 計算比例
                    double ratio = (diff / average) * 100;

                    var errMsg="";
                    // 判斷是否符合標準
                    bool isPassed =true;
                    //if (diameter==0.56)
                    //{ 
                    //    isPassed = ratio < 10;
                    //    if (!isPassed)
                    //        errMsg =$"直徑 {diameter} μm : (Max-Min)/Averge 要小於 10%";
                        
                    //}
                    //if (diameter==0.97)
                    //{ 
                    //    isPassed = ratio < 20;
                        
                    //     if (!isPassed)
                    //        errMsg =$"直徑 {diameter} μm : (Max-Min)/Averge 要小於 20%";
                    //}
                    var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}{GetAGCRawSampleName()}";
                    if (EquipmentName == "Q27-3")
                    {
                        paraName = (diameter < 0.6 ? "≧0.56um" : "≧0.97um") + GetAGCRawSampleName();
                    }
                    // 決定最終呈現的數值：若有補正資料則使用補正後的值
                    double finalValue = data2.Value;
                    string paramKey = $"≧{diameter}";
                    if (correctedData != null && correctedData.ContainsKey(paramKey))
                    {
                        finalValue = correctedData[paramKey];
                    }

                    var parseRowData = new ParseRowData
                    {
                        ParameterName = paraName,
                        Value = finalValue,
                        Unit = "Part./ml",
                        Lot = Lot,
                        SampleName = SampleName,
                        Result = isPassed ? "PASS" : $"FAIL - 數據差異 ({ratio:F2}%) 大於 20%"
                    };
                    //if (EquipmentName == "Q27-3" )
                    //{
                    //    parseRowData.SourceDataList.Add(new SourceData
                    //    {
                    //        SPCFileName = "LPC(2點) N1" + GetAGCRawSampleName(),
                    //        ParameterName = diameter < 0.6 ? "≧0.56um" : "≧0.97um",
                    //        OriginalValue = originalValue1
                    //    });
                    //    parseRowData.SourceDataList.Add(new SourceData
                    //    {
                    //        SPCFileName = "LPC(2點) N2" + GetAGCRawSampleName(),
                    //        ParameterName = diameter < 0.6 ? "≧0.56um" : "≧0.97um",
                    //        OriginalValue = originalValue2
                    //    });
                    //}


                    // 為該直徑創建結果 - 無論通過與否都添加到結果中
                    resultDict[diameter] = parseRowData;

                    if (!isPassed)
                    {
                        // 記錄失敗原因
                        allPassed = false;
                        failReason += $"直徑 {diameter} μm 數據差異 ({ratio:F2}%) ,{errMsg}; ";

                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"直徑 {diameter} μm: XPS1={data1.Value}, XPS2={data2.Value}, " +
                                     $"差異={diff}, 平均={average}, 比例={ratio:F2}%, 結果=FAIL",
                            Type = LogType.Warn
                        });
                    }
                    else
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"直徑 {diameter} μm: XPS2={data2.Value}, 比例={ratio:F2}%, 結果=PASS",
                            Type = LogType.Info
                        });
                    }
                }
                else
                {
                    // 如果缺少數據，整體結果也為失敗
                    allPassed = false;
                    string errorMessage = string.Empty;

                    // 記錄缺失的數據
                    if (data1 == null && data2 != null)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"XPS1 缺少直徑 {diameter} μm 的數據",
                            Type = LogType.Warn
                        });
                        errorMessage = $"XPS1 缺少直徑 {diameter} μm 的數據，無法比較";
                        var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}-{sampleDesc}";
                        // 決定最終呈現的數值：若有補正資料則使用補正後的值
                        double finalValue = data2.Value;
                        string paramKey = $"≧{diameter}";
                        if (correctedData != null && correctedData.ContainsKey(paramKey))
                        {
                            finalValue = correctedData[paramKey];
                        }

                        // 為該直徑創建結果 - 如果有 XPS2 數據，則使用它
                        resultDict[diameter] = new ParseRowData
                        {
                            ParameterName = paraName,
                            Value = finalValue,
                            Unit = "Part./ml",
                            Lot = Lot,
                            SampleName = SampleName,
                            Result = $"FAIL - {errorMessage}"
                        };
                    }
                    else if (data1 != null && data2 == null)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"XPS2 缺少直徑 {diameter} μm 的數據",
                            Type = LogType.Warn
                        });
                        errorMessage = $"XPS2 缺少直徑 {diameter} μm 的數據";
                        var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}-{sampleDesc}";

                        // 若有補正資料則使用補正後的值，否則為 null
                        double? finalValue = null;
                        string paramKey = $"≧{diameter}";
                        if (correctedData != null && correctedData.ContainsKey(paramKey))
                        {
                            finalValue = correctedData[paramKey];
                        }

                        // 為該直徑創建結果 - 沒有 XPS2 數據
                        resultDict[diameter] = new ParseRowData
                        {
                            ParameterName = paraName,
                            Value = finalValue,
                            Unit = "Part./ml",
                            Lot = Lot,
                            SampleName = SampleName,
                            Result = $"FAIL - {errorMessage}"
                        };
                    }
                    else // 兩者都為 null
                    {
                        errorMessage = $"兩個 XPS 都缺少直徑 {diameter} μm 的數據";
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = errorMessage,
                            Type = LogType.Warn
                        });
                        var paraName = sampleDesc == "NA" ? $"≧{diameter}" : $"≧{diameter}-{sampleDesc}";

                        // 為該直徑創建結果 - 兩個 XPS 都沒有數據
                        resultDict[diameter] = new ParseRowData
                        {
                            ParameterName = paraName,
                            Value = null,
                            Unit = "Part./ml",
                            Lot = Lot,
                            SampleName = SampleName,
                            Result = $"FAIL - {errorMessage}"
                        };
                    }

                    failReason += errorMessage + "; ";
                }
            }

            // 生成最終結果
            foreach (var diameter in targetDiameters)
            {
                if (resultDict.ContainsKey(diameter))
                {
                    // 更新每筆數據的結果，包含整體通過狀態
                    var rowData = resultDict[diameter];
                    if (!allPassed && rowData.Result == "PASS")
                    {
                        rowData.Result = "PARTIAL - 此直徑通過但其他直徑未通過";
                    }
                    result.Add(rowData);
                }
            }
        }

        /// <summary>
        /// 從批號取得料號
        /// </summary>
        private string GetPartNumberFromLot(string lot, LogEntry log)
        {
            try
            {
                var partInfo = _jsrService?.GetLotBasPartNo(lot);
                if (partInfo != null)
                {
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"從批號 {lot} 取得料號: {partInfo.PartCategory}",
                        Type = LogType.Info
                    });
                    return partInfo.PartCategory;
                }

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"無法從批號 {lot} 取得料號資訊",
                    Type = LogType.Warn
                });
                return null;
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"從批號 {lot} 取得料號時發生錯誤: {ex.Message}",
                    Type = LogType.Error
                });
                return null;
            }
        }

        /// <summary>
        /// 粒子數據類別
        /// </summary>
        private class ParticleData
        {
            public double Diameter { get; set; }
            public double Value { get; set; }
            public string Unit { get; set; }
        }

        
    }
}