using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using WeyuCore_H5;
using System.Text;
using System.Linq;
using System.Windows.Documents;
using System.Windows.Xps.Packaging;
using System.Windows.Markup;
using System.Xml;
using System.IO.Packaging;
using System.Threading;
//單位記得改 5/5
namespace WeyuSPCService
{
    internal class ParseParticle_NanoXPS : IDocParseType
    {
        public string EquipmentName { get; set; }
        public string Lot { get; set; }
        public List<FileInfo> Files { get; set; }
        public decimal ConvertRatio { get; set; } = -1;
        public string SampleName { get; set; } = "NA";

        // 要處理的目標直徑
        private readonly List<double> targetDiameters = new List<double> { 0.20, 0.29, 0.57, 0.77, 1.03 };

        public List<ParseRowData> Parse(List<Object> docObjs, LogEntry log, string spcGroup)
        {
            var result = new List<ParseRowData>();
            try
            {
                // 解析批號和樣品名稱
                // 例如 "5A253Z-I-2 (Q27-4 n2)" -> 批號="5A253Z", 樣品="I"(初)
                string lotCode = ExtractLotCode(Lot, log);
             
                string sampleDesc = ConvertSampleCodeToName(SampleName);

                log.SubMessages.Add(new LogDetail
                {
                    Message = $"解析批號: {lotCode}, 樣品代碼: {SampleName}, 樣品名稱: {sampleDesc}",
                    Type = LogType.Info
                });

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

                // 應用 ConvertRatio 轉換
                ApplyConvertRatio(particleDataList1, particleDataList2, log);

                // 進行新邏輯比較並生成結果
                CompareAndGenerateResults(particleDataList1, particleDataList2, result, lotCode, sampleDesc, log);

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
        /// 從 Lot 編號中提取主要批號
        /// 例如從 "5A253Z-I-2 (Q27-4 n2)" 提取 "5A253Z"
        /// </summary>
        private string ExtractLotCode(string lot, LogEntry log)
        {
            if (string.IsNullOrEmpty(lot))
                return string.Empty;

            try
            {
                // 正則表達式匹配批號部分 (通常是破折號前的部分)
                Match match = Regex.Match(lot, @"^([^-]+)");
                if (match.Success && match.Groups.Count > 1)
                {
                    return match.Groups[1].Value.Trim();
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"提取批號時發生錯誤: {ex.Message}",
                    Type = LogType.Warn
                });
            }

            // 如果無法提取，返回原始值
            return lot;
        }

        /// <summary>
        /// 從 Lot 編號中提取樣品代碼
        /// 例如從 "5A253Z-I-2 (Q27-4 n2)" 提取 "I"
        /// </summary>
        private string ExtractSampleCode(string lot, LogEntry log)
        {
            if (string.IsNullOrEmpty(lot))
                return string.Empty;

            try
            {
                // 正則表達式匹配第一個破折號後的字元
                Match match = Regex.Match(lot, @"-([A-Za-z])");
                if (match.Success && match.Groups.Count > 1)
                {
                    return match.Groups[1].Value;
                }
            }
            catch (Exception ex)
            {
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"提取樣品代碼時發生錯誤: {ex.Message}",
                    Type = LogType.Warn
                });
            }

            // 如果無法提取，返回空值
            return string.Empty;
        }

        /// <summary>
        /// 將樣品代碼轉換為中文名稱
        /// </summary>
        private string ConvertSampleCodeToName(string code)
        {
            if (string.IsNullOrEmpty(code))
                return "NA";

            switch (code.ToUpper())
            {
                case "I":
                    return "初";
                case "M":
                    return "中";
                case "F":
                    return "後";
                default:
                    return code;
            }
        }

        /// <summary>
        /// 應用 ConvertRatio 到粒子數據
        /// </summary>
        private void ApplyConvertRatio(List<ParticleData> dataList1, List<ParticleData> dataList2, LogEntry log)
        {
            decimal ratio = ConvertRatio;

            log.SubMessages.Add(new LogDetail
            {
                Message = $"應用轉換比率: {ratio}",
                Type = LogType.Info
            });

            // 應用轉換比率到第一個列表
            foreach (var data in dataList1)
            {
                double originalValue = data.Value;
                data.Value = (double)(ratio * (decimal)data.Value);
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"XPS 1 - 直徑 {data.Diameter} μm: 原始值 = {originalValue}, 轉換後 = {data.Value}",
                    Type = LogType.Info
                });
            }

            // 應用轉換比率到第二個列表
            foreach (var data in dataList2)
            {
                double originalValue = data.Value;
                data.Value = (double)(ratio * (decimal)data.Value);
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"XPS 2 - 直徑 {data.Diameter} μm: 原始值 = {originalValue}, 轉換後 = {data.Value}",
                    Type = LogType.Info
                });
            }
        }

        /// <summary>
        /// 從 XPS 文件提取文字內容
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
/// 從 XPS 文字中提取特定粒徑的數據，適應新的數據格式
/// </summary>
private List<ParticleData> ExtractSpecificParticleData(string xpsText, LogEntry log, string xpsIdentifier)
{
    List<ParticleData> results = new List<ParticleData>();
    HashSet<double> foundDiameters = new HashSet<double>();

    log.SubMessages.Add(new LogDetail { 
        Message = $"{xpsIdentifier} - 開始提取粒子數據，文字長度: {xpsText?.Length ?? 0} 字符", 
        Type = LogType.Info 
    });

    try
    {
        // 先檢查是否包含報表表格標記
        if (xpsText.Contains("Report Table") && xpsText.Contains("Diameter") && xpsText.Contains("#/mL"))
        {
            // 使用更精確的正則表達式匹配報表表格中的數據行
            // 尋找像 "0.20 --- 0.29 *   6432 2.85E6 3.14E6 0.23 10.4" 這樣的行
            string diameterRangePattern = @"(\d+\.\d+)\s+---\s+(\d+\.\d+)\s+\*\s+(\d+)\s+([0-9.E+-]+)\s+";
            var matches = Regex.Matches(xpsText, diameterRangePattern);
            
            log.SubMessages.Add(new LogDetail { 
                Message = $"{xpsIdentifier} - 找到 {matches.Count} 個直徑範圍匹配", 
                Type = LogType.Info 
            });

            // 如果沒有找到匹配，嘗試另一種格式
            if (matches.Count == 0)
            {
                diameterRangePattern = @"(\d+\.\d+)\s+---\s+(\d+\.\d+)[\s*]+(\d+)\s+([0-9.E+-]+)\s+";
                matches = Regex.Matches(xpsText, diameterRangePattern);
                log.SubMessages.Add(new LogDetail { 
                    Message = $"{xpsIdentifier} - 使用備用格式找到 {matches.Count} 個直徑範圍匹配", 
                    Type = LogType.Info 
                });
            }

            foreach (Match match in matches)
            {
                if (match.Groups.Count >= 5)
                {
                    // 提取直徑範圍的下限作為標示直徑
                    string lowerDiameter = match.Groups[1].Value;
                    string upperDiameter = match.Groups[2].Value;
                    string particleCount = match.Groups[3].Value; // 可能不需要
                    string partPerMl = match.Groups[4].Value;

                    double lowerDiameterValue, upperDiameterValue, partPerMlValue;
                    
                    if (double.TryParse(lowerDiameter, System.Globalization.NumberStyles.Float,
                        System.Globalization.CultureInfo.InvariantCulture, out lowerDiameterValue) &&
                        double.TryParse(upperDiameter, System.Globalization.NumberStyles.Float,
                        System.Globalization.CultureInfo.InvariantCulture, out upperDiameterValue))
                    {
                        // 檢查直徑範圍的下限是否與目標直徑接近
                        var matchedDiameter = targetDiameters.FirstOrDefault(d => 
                            Math.Abs(d - lowerDiameterValue) < 0.02);
                        
                        if (matchedDiameter != 0 && !foundDiameters.Contains(matchedDiameter))
                        {
                            // 處理科學計數法格式 (如 2.85E6)
                            if (double.TryParse(partPerMl, System.Globalization.NumberStyles.Any,
                                System.Globalization.CultureInfo.InvariantCulture, out partPerMlValue))
                            {
                                // 如果值為0，記錄但仍然添加到結果
                                if (partPerMlValue == 0)
                                {
                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"{xpsIdentifier} - 直徑 {matchedDiameter} μm (範圍 {lowerDiameterValue}-{upperDiameterValue}) 的 #/mL 值為 0",
                                        Type = LogType.Warn
                                    });
                                }

                                results.Add(new ParticleData
                                {
                                    Diameter = matchedDiameter, // 使用標準直徑值
                                    DiameterDescr = $"{lowerDiameterValue:0.00}~{upperDiameterValue:0.00}", // 使用標準直徑值
                                    Value = partPerMlValue,
                                    Unit = "#/mL"
                                });

                                // 標記此直徑已經處理過
                                foundDiameters.Add(matchedDiameter);

                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"{xpsIdentifier} - 找到直徑 {matchedDiameter} μm (範圍 {lowerDiameterValue}-{upperDiameterValue}) 的 #/mL 值: {partPerMlValue}",
                                    Type = LogType.Info
                                });
                            }
                            else
                            {
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"{xpsIdentifier} - 無法解析直徑 {lowerDiameterValue}-{upperDiameterValue} μm 的 #/mL 值: '{partPerMl}'",
                                    Type = LogType.Warn
                                });
                            }
                        }
                    }
                }
            }

            // 檢查是否有遺漏的目標直徑
            foreach (var targetDiameter in targetDiameters)
            {
                if (!foundDiameters.Contains(targetDiameter))
                {
                    // 嘗試使用區間匹配
                    bool rangeMatched = false;
                    
                    foreach (Match match in matches)
                    {
                        if (match.Groups.Count >= 3)
                        {
                            double lowerDiameterValue, upperDiameterValue;
                            if (double.TryParse(match.Groups[1].Value, System.Globalization.NumberStyles.Float,
                                System.Globalization.CultureInfo.InvariantCulture, out lowerDiameterValue) &&
                                double.TryParse(match.Groups[2].Value, System.Globalization.NumberStyles.Float,
                                System.Globalization.CultureInfo.InvariantCulture, out upperDiameterValue))
                            {
                                // 檢查目標直徑是否在此範圍內
                                if (targetDiameter >= lowerDiameterValue && targetDiameter < upperDiameterValue)
                                {
                                    string partPerMl = match.Groups[4].Value;
                                    double partPerMlValue;
                                    
                                    if (double.TryParse(partPerMl, System.Globalization.NumberStyles.Any,
                                        System.Globalization.CultureInfo.InvariantCulture, out partPerMlValue))
                                    {
                                        results.Add(new ParticleData
                                        {
                                            Diameter = targetDiameter,
                                            DiameterDescr = $"{lowerDiameterValue:0.00}~{upperDiameterValue:0.00}", // 使用標準直徑值
                                            Value = partPerMlValue,
                                            Unit = "#/mL"
                                        });
                                        
                                        foundDiameters.Add(targetDiameter);
                                        rangeMatched = true;
                                        
                                        log.SubMessages.Add(new LogDetail
                                        {
                                            Message = $"{xpsIdentifier} - 通過範圍匹配找到直徑 {targetDiameter} μm (在 {lowerDiameterValue}-{upperDiameterValue} 範圍內) 的 #/mL 值: {partPerMlValue}",
                                            Type = LogType.Info
                                        });
                                        
                                        break;
                                    }
                                }
                            }
                        }
                    }
                    
                    if (!rangeMatched)
                    {
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"{xpsIdentifier} - 未找到直徑 {targetDiameter} μm 的數據",
                            Type = LogType.Warn
                        });
                    }
                }
            }
        }
        else
        {
            // 如果沒有找到報表表格標記，嘗試使用通用表格格式
            var tablePattern = @"([0-9.]+)\s+([0-9]+)\s+([0-9.E+-]+)\s+([0-9.E+-]+)";
            var tableMatches = Regex.Matches(xpsText, tablePattern);

            log.SubMessages.Add(new LogDetail { 
                Message = $"{xpsIdentifier} - 使用通用格式找到 {tableMatches.Count} 個表格數據匹配", 
                Type = LogType.Info 
            });

            foreach (Match match in tableMatches)
            {
                // 處理類似 "0.56 123 456 789" 格式的行
                if (match.Groups.Count >= 5)
                {
                    string diameter = match.Groups[1].Value;
                    string partPerMl = match.Groups[3].Value; // 假設第三個值是 #/mL

                    double diameterValue;
                    if (double.TryParse(diameter, System.Globalization.NumberStyles.Float,
                        System.Globalization.CultureInfo.InvariantCulture, out diameterValue))
                    {
                        // 檢查是否與目標直徑接近（允許一定範圍的誤差）
                        var matchedDiameter = targetDiameters.FirstOrDefault(d => Math.Abs(d - diameterValue) < 0.02);
                        
                        if (matchedDiameter != 0 && !foundDiameters.Contains(matchedDiameter))
                        {
                            double partPerMlValue;
                            if (double.TryParse(partPerMl, System.Globalization.NumberStyles.Any,
                                System.Globalization.CultureInfo.InvariantCulture, out partPerMlValue))
                            {
                                results.Add(new ParticleData
                                {
                                    Diameter = matchedDiameter, // 使用標準直徑值
                                    DiameterDescr = $"{matchedDiameter:0.00}", // 使用標準直徑值
                                    Value = partPerMlValue,
                                    Unit = "#/mL"
                                });

                                // 標記此直徑已經處理過
                                foundDiameters.Add(matchedDiameter);

                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"{xpsIdentifier} - 找到直徑 {matchedDiameter} μm 的 #/mL 值: {partPerMlValue}",
                                    Type = LogType.Info
                                });
                            }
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
        /// <summary>
        /// 使用新標準比較兩個 XPS 的數據並生成結果
        /// </summary>
        private void CompareAndGenerateResults(List<ParticleData> dataList1, List<ParticleData> dataList2,
            List<ParseRowData> result, string lotCode, string sampleDesc, LogEntry log)
        {
            // 比較標準： 分析兩筆數據，每個粒徑的MAX/MIN≦1.7
            const double COMPARISON_THRESHOLD = 1.7;

            log.SubMessages.Add(new LogDetail
            {
                Message = $"使用比較標準: 每個粒徑的MAX/MIN <= {COMPARISON_THRESHOLD}",
                Type = LogType.Info
            });

            // 收集每個直徑的結果
            Dictionary<double, ParseRowData> resultDict = new Dictionary<double, ParseRowData>();

            foreach (var diameter in targetDiameters)
            {
                // 找到對應直徑的數據
                var data1 = dataList1.FirstOrDefault(d => Math.Abs(d.Diameter - diameter) < 0.02);
                var data2 = dataList2.FirstOrDefault(d => Math.Abs(d.Diameter - diameter) < 0.02);

                if (data1 != null && data2 != null)
                {
                    // 計算較大和較小的值
                    double maxValue = Math.Max(data1.Value, data2.Value);
                    double minValue = Math.Min(data1.Value, data2.Value);

                    // 計算差值
                    double diff = maxValue - minValue;

                    // 計算平均值
                    double average = (data1.Value + data2.Value) / 2.0;

                    // 計算比例 MAX/MIN
                    double ratio = Math.Round(maxValue / minValue, 2);


                    // 判斷ratio 是否符合標準 > 1.7
                    bool isPassed = COMPARISON_THRESHOLD >= ratio ;
                    var paraName = sampleDesc == "NA" ? $"{data1.DiameterDescr}" : $"{data1.DiameterDescr}-{sampleDesc}";

                    // 為該直徑創建結果
                    resultDict[diameter] = new ParseRowData
                    {
                        ParameterName = paraName,
                        Value = Math.Round(average, 0, MidpointRounding.AwayFromZero), // 傳統四捨五入
                        Unit = "#/mL",
                        Lot = lotCode,
                        SampleName = SampleName,
                        Result = isPassed ? "PASS" : $"FAIL - 數據差異比例 ({ratio:F2}) 大於 {COMPARISON_THRESHOLD}"
                    };

                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"直徑 {diameter} μm: XPS1={data1.Value}, XPS2={data2.Value}, " +
                                 $"差異={diff}, 平均={average}, 比例={ratio:F2}, 結果={resultDict[diameter].Result}",
                        Type = isPassed ? LogType.Info : LogType.Warn
                    });
                }
                else
                {
                    // 缺少數據
                    string errorMessage = string.Empty;

                    if (data1 == null && data2 == null)
                    {
                        errorMessage = $"兩個 XPS 都缺少直徑 {diameter} μm 的數據";
                    }
                    else if (data1 == null)
                    {
                        errorMessage = $"XPS1 缺少直徑 {diameter} μm 的數據";
                    }
                    else
                    {
                        errorMessage = $"XPS2 缺少直徑 {diameter} μm 的數據";
                    }

                    log.SubMessages.Add(new LogDetail
                    {
                        Message = errorMessage,
                        Type = LogType.Warn
                    });

                    // 為該直徑創建結果
                    resultDict[diameter] = new ParseRowData
                    {
                        ParameterName = $"{diameter}μm",
                        Value = null,
                        Unit = "#/mL",
                        Lot = lotCode,
                        SampleName = SampleName,
                        Result = $"FAIL - {errorMessage}"
                    };
                }
            }

            // 生成最終結果
            foreach (var diameter in targetDiameters)
            {
                if (resultDict.ContainsKey(diameter))
                {
                    // 將結果加入到列表中
                    result.Add(resultDict[diameter]);
                }
            }
        }

        /// <summary>
        /// 粒子數據類別
        /// </summary>
        private class ParticleData
        {
            public double Diameter { get; set; }
            public string DiameterDescr { get; set; }
            public double Value { get; set; }
            public string Unit { get; set; }
        }
    }
}