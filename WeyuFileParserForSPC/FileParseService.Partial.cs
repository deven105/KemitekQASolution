using Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;
using Org.BouncyCastle.Asn1.Ocsp;
using Org.BouncyCastle.Tls.Crypto;
using Org.BouncyCastle.Utilities;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Diagnostics;
using System.Diagnostics.Eventing.Reader;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Policy;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Threading;
using WeyuCore_H5;
using WeyuCore_H5.Models;
using WeyuCore_H5.Models.DCMate;
using WeyuCore_H5.Models.JSR;


namespace WeyuSPCService
{

    public partial class FileParseService
    {

        private void HandleResult(FileConfig fileConfig, IDocParseType docType, List<ParseRowData> parsedRows, LogEntry log)
        {
            var AGCSampleList = new List<string> { "1", "2", "5", "6", "10", "49" };
            //取得批號對應的料號
            //透過料號和料號分類取得SPC檔案名稱
            if (docType.Lot != "NA") //所有項目同一個批號
            {
                var partNo = _jsrService.GetLotBasPartNo(docType.Lot);
                if (partNo != null)
                {
                    var spcFileName = "";
                    
                    var kemitekHost=ConfigurationManager.AppSettings["KemitekHost"];
                    if (kemitekHost=="JSR")
                    { 
                        #region JSR
                        //料號對應的分類，等同SPC檔案名稱
                        spcFileName = partNo.PartCategory;
                        if (partNo.PartNo == "C02-02033")
                        {
                            spcFileName+="%UMCi%";
                        }
                        if (partNo.PartNo == "C02-02035")
                        {
                            spcFileName+="%Innotron%";
                        }
                        if (fileConfig.IsMatel)
                        {
                            spcFileName+=" Metal"; //金屬類別的SPC檔案名稱
                        } //英文名稱對應 Metal
                        else if (fileConfig.IsHPLC)
                        {
                            spcFileName+=" HPLC"; //HPLC類別的SPC檔案名稱
                        } //英文名稱對應 HPLC
                    
                        if (fileConfig.SPCGroupName.Contains("洗槽水"))
                        {
                            var woInfo = _jsrService.GetWOByLot(docType.Lot);

                            var parts = Convert.ToString(woInfo["ZZ_TA_SFB07"]).Split('-');
                            //JSR-4T2 轉換為4T(2)
                            if (parts.Length > 1)
                            {
                                var code = parts[1]; // e.g. "4T2", "4T10"
                                var match = Regex.Match(code, @"^(.+?)(\d+)$");
                                if (match.Success)
                                {
                                    var main = match.Groups[1].Value; // 4T
                                    var num = match.Groups[2].Value;  // 2
                                    spcFileName = $"{main}({num})"; // 4T(2)

                                }
                                else
                                {
                                    // fallback: 直接用原字串
                                    spcFileName = code;
                                }
                            }

                        }
                        else if (fileConfig.SPCGroupName == "JSR-OQC")
                        {
                            var parts = partNo.PartCategory.Split('-');

                            if (parts.Length > 1)
                            {
                                spcFileName = parts[1];
                            }
                            else
                            {
                                spcFileName = parts[0];
                            }
                            var spcFiles = JsrSpcFilename.GetSPCFileInfos(fileConfig.SPCGroupName, $"JSR {spcFileName} %OQC");
                            if (!fileConfig.IsHPLC)
                            {
                                spcFiles = spcFiles.Where(f => !f.SpcFileName.ToUpperInvariant().Contains("HPLC")).ToList();
                            }
                            if (spcFiles.Count > 0)
                                spcFileName = spcFiles[0].SpcFileName; //取第一個SPC檔案名稱
                            else 
                            { 
                                spcFiles = JsrSpcFilename.GetSPCFileInfos(fileConfig.SPCGroupName, $"JSR {spcFileName} %HPLC");                  
                                if (spcFiles.Count > 0)
                                    spcFileName = spcFiles[0].SpcFileName; //取第一個SPC檔案名稱
                            }
                        }
                        #endregion
                    }
                    else if (kemitekHost=="AGC")
                    { 
                        EqpMaster eqpMaster= _dcMateService.GetEqpMaster(docType.EquipmentName);
                        var sampleName = docType.SampleName;
                        if (sampleName!="1")
                            sampleName="2";
                        var spcFilename = eqpMaster?.EqpAttr03;
                        if (spcFilename != "Metal raw data")
                            spcFilename = eqpMaster?.EqpAttr03 + (sampleName == "NA" ? "" : " N" + sampleName);
                        #region AGC
                        var spcSetting = PartSPCSetting.Find(partNo.PartSpec,SpcType.Raw, spcFilename);
                        if (fileConfig.IsMatel)
                           spcSetting= PartSPCSetting.Find(partNo.PartSpec,SpcType.Metal, spcFilename);
                        else if (fileConfig.IsHPLC)
                           spcSetting= PartSPCSetting.Find(partNo.PartSpec,SpcType.HPLC, spcFilename);
                        else if (fileConfig.IsAdj)
                           spcSetting= PartSPCSetting.Find(partNo.PartSpec,SpcType.Adj, spcFilename);
                        else if (fileConfig.IsFill)
                           spcSetting= PartSPCSetting.Find(partNo.PartSpec,SpcType.Fill, spcFilename);
                        if (spcSetting != null)
                            spcFileName= spcSetting.SPCFile;
                        #endregion
                    }
                    if (spcFileName == "")
                    {
                        log.SubMessages.Add(new LogDetail { Message = $"批號 {docType.Lot} ,品名  {partNo.PartSpec} - 在{fileConfig.SPCGroupName} 找不到對應的 SPC 檔案", Type = LogType.Error });
                        return;
                    }
                    //取得SPC檔案名稱對應的SPC File Info
                    var spcfile = JsrSpcFilename.GetSPCFileInfo(fileConfig.SPCGroupName, spcFileName);
                    
                    if (spcfile == null)
                    {
                        //因為可能檔名和料號不完全相同，取得SPC檔案名稱模糊對應的SPC File Info
                        var spcFiles = JsrSpcFilename.GetSPCFileInfos(fileConfig.SPCGroupName, spcFileName);
                        if (!fileConfig.IsHPLC)
                        {
                            spcFiles = spcFiles.Where(f => !f.SpcFileName.ToUpperInvariant().Contains("HPLC")).ToList();
                        }
                        if (!fileConfig.IsMatel)
                        {
                            spcFiles = spcFiles.Where(f => !f.SpcFileName.ToUpperInvariant().Contains("金屬不純")).ToList();
                        } 
                        if (spcFiles.Count > 0)
                        { 
                            if (spcFiles.Count==1)
                            {   
                                spcFileName = spcFiles[0].SpcFileName; //取第一個SPC檔案名稱
                               
                            }
                            else
                            { 
                                var spcFind = spcFiles.Find(p=>p.SpcFileName==spcFileName+"_");;
                                if (spcFind != null)
                                {    
                                    spcFileName= spcFind.SpcFileName; //取第一個 "_" SPC檔案名稱
                                  
                                }
                                else
                                { 
                                    // 優先找出含TSMC的項目
                                    var tsmcFile = spcFiles.FirstOrDefault(f => f.SpcFileName.ToUpperInvariant().Contains("TSMC"));
                                    if (tsmcFile != null)
                                    {
                                        spcFileName = tsmcFile.SpcFileName; // 取含TSMC的SPC檔案名稱
                                    }
                                    else
                                    {
                                        spcFileName = spcFiles[0].SpcFileName; //取第一個SPC檔案名稱
                                    }
                                }

                            }
                            
                        }
                        else
                        {
                            //如果還是沒有對應的SPC檔案名稱，則RESET為料號分類名稱，應該是只剩金屬中文字對應
                            spcFileName = partNo.PartCategory;
                            if (fileConfig.IsMatel)
                            {
                                spcFileName += "- 金屬%"; //金屬類別的SPC檔案名稱
                            }
                           
                            spcFiles = JsrSpcFilename.GetSPCFileInfos(fileConfig.SPCGroupName, spcFileName);
                            if (spcFiles.Count > 0)
                            { 
                                spcFileName = spcFiles[0].SpcFileName; //取第一個SPC檔案名稱
                                
                            }
                            else
                            {
                                log.SubMessages.Add(new LogDetail { Message = $"批號 {docType.Lot} - 在{fileConfig.SPCGroupName} 找不到對應的 SPC 檔案 {spcFileName}", Type = LogType.Error });
                                return;
                            }
                        }
                        
                    }
                    //紀錄使用的SPCGroupName，spcFileName
                    log.SubMessages.Add(new LogDetail
                    {
                        Message = $"批號 {docType.Lot} 依據 {fileConfig.SPCGroupName}/{spcFileName} 進行轉換。",
                        Type = LogType.Info
                    });
                    var spcControlInfos = SpcFileCtrlInfo.GetSpcFileCtrlInfo(fileConfig.SPCGroupName, spcFileName, "%");
                    if (docType is ParseParticleAGCPDF && ((ParseParticleAGCPDF)docType).IsDIWater==true )
                    { 
                        spcControlInfos = spcControlInfos.Where(info => info.CtrlName.Contains("洗槽水")).ToList();
                    }
                    // 找出spcControlInfos裡面有沒有對應到Excel的參數名稱，只要有部分字串符合就可以
                    foreach (var row in parsedRows)
                    {
                        SpcFileCtrlInfo matchingControlInfo = null;
                       
                        if (fileConfig.SPCGroupName.Contains("洗槽水"))
                        {
                            if (row.ParameterName.Contains("1.01") || row.ParameterName.Contains("1.29"))
                            {
                                log.SubMessages.Add(new LogDetail { Message = $"批號 {docType.Lot} - 在{fileConfig.SPCGroupName}/{spcFileName} 忽略 SPC 項目 {row.ParameterName}", Type = LogType.Info });
                                continue; // 這兩個參數不需要處理，直接跳過
                            }
                        }
                        // 預處理：拆解 paraParts
                        var paraParts = row.ParameterName.Replace("Component","HPLC")//替換關鍵字，避免和Co元素名稱衝突
                            .Replace("\r\n", " ")  // 將 Windows 換行字元換成空白
                            .Replace("\n", " ")    // 將 Unix 換行字元換成空白
                            .Replace("\r", " ")    // 將 Mac 換行字元換成空白
                            .Replace(" 初", "-初")    // 初流
                            .Replace(" 中", "-中")    // 初流
                            .Replace(" 後", "-後")    // 初流
                            .Split('-')
                            .Select(p => p.Trim().ToLowerInvariant())
                            .Where(p => !string.IsNullOrEmpty(p))
                            .ToArray();

                        string CleanNamePart(string input)
                        {
                            // 去除括號內容、空白、轉小寫
                            return Regex.Replace(input ?? "", @"\([^)]*\)", "").Trim().ToLowerInvariant();
                        }
                        matchingControlInfo=spcControlInfos.FirstOrDefault( info=>info.CtrlName==row.ParameterName);
                        if (matchingControlInfo==null)
                        { 
                            matchingControlInfo = spcControlInfos.FirstOrDefault(info =>
                            {
                              
                                #region 將SPC的 CONTROL NAME 先做一致化處理
                                var ctrlName = SpcMapping.SpcMappingDic.ContainsKey(info.CtrlName)
                                    ? SpcMapping.SpcMappingDic[info.CtrlName]
                                    : info.CtrlName;    
                                ctrlName = ctrlName.ToLower().Replace("r.d.","-");
                                        ctrlName=ctrlName.Replace("cps ","cps_");
                                        ctrlName=ctrlName.Replace(" 初流","-初");
                                        ctrlName=ctrlName.Replace(" 中流","-中");
                                        ctrlName=ctrlName.Replace(" 後流","-後");
                                #endregion
                                // 將 CtrlName 拆成兩段（最後一個 `-` 為界）
                                var lastDash = ctrlName.LastIndexOf('-');
                                string[] nameParts;


                                if (lastDash >= 0)
                                {
                                    //比對 "-" 切分後，前後段的參數名稱是否相同
                                    // 只從最後一個 "-" 切分
                                    var leftPart = ctrlName.Substring(0, lastDash).Trim().ToLowerInvariant();
                                    var rightPart = ctrlName.Substring(lastDash + 1).Trim().ToLowerInvariant();
                                    nameParts = new[] { leftPart, rightPart };
                                   
                                    bool allMatch = true;
                                    if (nameParts.Length == paraParts.Length)
                                    {
                                        for (int i = 0; i < nameParts.Length; i++)
                                        {
                                            if (nameParts[i] != paraParts[i])
                                            {
                                                allMatch = false;
                                                break;
                                            }
                                        }
                                    }

                                    if (allMatch == false)
                                    {
                                        //移除初，中，後以外的特殊字串
                                        var left = CleanNamePart(ctrlName.Substring(0, lastDash));
                                        var right = CleanNamePart(ctrlName.Substring(lastDash + 1));
                                        nameParts = new[] {left, right};
                                    }
                                }
                                else
                                {
                                    var trimmed = ctrlName.Trim();

                                    var suffixCandidates = new[] { "初", "中", "後" }.Concat(AGCSampleList).ToArray();
                                    var AGCSpecialPara  = new[] { "d25", "d55", "d80", "d99" };
                                    if (trimmed.Length >= 1 && suffixCandidates.Contains(trimmed.Last().ToString()) && !AGCSpecialPara.Contains(ctrlName) )
                                    {
                                        var right = CleanNamePart(trimmed.Substring(trimmed.Length - 1));
                                        var left = CleanNamePart(trimmed.Substring(0, trimmed.Length - 1));
                                        nameParts = new[] { left, right };
                                    }
                                    else
                                    {
                                        nameParts = new[] { CleanNamePart(ctrlName) };
                                    }
                                }
                                if (paraParts.Length < nameParts.Length && row.SampleName!="NA")
                                {
                                    //傳入的參數名稱無初，中，後
                                    var tempList = paraParts.ToList();
                                    tempList.Add(row.SampleName);
                                    paraParts = tempList.ToArray();
                                }


                                // 比對長度與內容（以包含為準）
                                return LooseCompare(paraParts, nameParts);

                            });
                        }
                        if (matchingControlInfo != null)
                        {
                            # region 新增 JsrQcDcData
                            var jsrQcDcData = new JsrQcDcData
                            {
                                IpAddress = docType.EquipmentName,
                                Batch = docType.Lot,
                                Lot = docType.Lot,
                                EquipName = docType.EquipmentName,
                                Parameter = matchingControlInfo.CtrlName,
                                DcValue = row.Value.ToString(),
                                Unit = row.Unit == null ? "--" : row.Unit,
                                DcTime = DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss"),
                                ProcessFlag = "Y",
                                ProcessName = "SpcParseService"
                            };
                            _dbContext.Insert(jsrQcDcData);
                            #endregion
                            HandleSPCUploadData(matchingControlInfo, docType, row, log);


                        }
                        else
                        {
                            // 如果包含 D25~D99，則忽略不報錯
                            if (Regex.IsMatch(row.ParameterName, @"D(2[5-9]|[3-9][0-9])\b") && kemitekHost=="JSR")
                            {
                                // 不符合忽略條件，記錄錯誤
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"批號 {docType.Lot} - 在{fileConfig.SPCGroupName}/{spcFileName} 不須對應 SPC 項目 {row.ParameterName}",
                                    Type = LogType.Info
                                });
                                continue;
                            }
                            // 如果包含 DMAX，則忽略不報錯
                            if (row.ParameterName.ToUpperInvariant().Contains("DMAX"))
                            {
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"批號 {docType.Lot} - 在{fileConfig.SPCGroupName}/{spcFileName} 不須對應 SPC 項目 {row.ParameterName}",
                                    Type = LogType.Info
                                });
                                continue;
                            }
                            // 不符合忽略條件，記錄錯誤
                            log.SubMessages.Add(new LogDetail
                            {
                                Message = $"批號 {docType.Lot} - 在{fileConfig.SPCGroupName}/{spcFileName} 中找不到對應的 SPC 項目 {row.ParameterName}",
                                Type = LogType.Error
                            });
                        }

                    }
                }
            }
            else //不同批號
            { 
                parsedRows.ForEach(row =>
                {
                    var partNo = _jsrService.GetLotBasPartNo(row.Lot);
                    if (partNo != null)
                    {
                        var spcFileName = "";
                    
                        var kemitekHost=ConfigurationManager.AppSettings["KemitekHost"];
                       
                        if (kemitekHost=="JSR")
                        { 
                            #region JSR
                            //料號對應的分類，等同SPC檔案名稱
                            spcFileName = partNo.PartCategory;
                            if (fileConfig.SPCGroupName.Contains("洗槽水"))
                            {
                                var woInfo = _jsrService.GetWOByLot(row.Lot);

                                var parts = Convert.ToString(woInfo["ZZ_TA_SFB07"]).Split('-');
                                //JSR-4T2 轉換為4T(2)
                                if (parts.Length > 1)
                                {
                                    var code = parts[1]; // e.g. "4T2", "T23"
                                    var match = Regex.Match(code, @"^(.+?)(\d+)$");
                                    if (match.Success)
                                    {
                                        var main = match.Groups[1].Value; // 4T
                                        var num = match.Groups[2].Value;  // 2
                                        spcFileName = $"{main}({num})"; // 4T(2)

                                    }
                                    else
                                    {
                                        // fallback: 直接用原字串
                                        spcFileName = code;
                                    }
                                }

                            }
                            else if (fileConfig.SPCGroupName == "JSR-OQC")
                            {
                                var parts = partNo.PartCategory.Split('-');

                                if (parts.Length > 1)
                                {
                                    spcFileName = parts[1];
                                }
                                else
                                {
                                    spcFileName = parts[0];
                                }
                                var spcFiles = JsrSpcFilename.GetSPCFileInfos(fileConfig.SPCGroupName, spcFileName);
                                if (spcFiles.Count > 0)
                                    spcFileName = spcFiles[0].SpcFileName; //取第一個SPC檔案名稱
                            }
                            #endregion
                        }
                        else if (kemitekHost=="AGC")
                        {
                            #region AGC
                            EqpMaster eqpMaster = _dcMateService.GetEqpMaster(docType.EquipmentName);
                            var sampleName = docType.SampleName;
                            if (sampleName == "NA")
                                sampleName = row.SampleName;
                            if (sampleName != "1" && sampleName != "49")
                                sampleName = "2";
                            var spcFilename = eqpMaster?.EqpAttr03;
                            if (spcFilename!= "Metal raw data")
                                spcFilename = eqpMaster?.EqpAttr03 + (sampleName == "NA" ? "" : " N" + sampleName);
                            if (eqpMaster.EqpNo == "Q55-1"|| eqpMaster.EqpNo == "Q55-2"|| eqpMaster.EqpNo == "Q55-3")
                                spcFilename = "密度 N" + sampleName;
                            else if (eqpMaster.EqpNo == "Q26-2" || eqpMaster.EqpNo == "Q26-4" || eqpMaster.EqpNo == "Q26-5" || eqpMaster.EqpNo == "Q26-6")
                                spcFilename = "黏度 N" + sampleName;
                            var spcSetting = PartSPCSetting.Find(partNo.PartSpec,SpcType.Raw, spcFilename);
                            if (fileConfig.IsMatel && PartSPCSetting.Find(partNo.PartSpec,SpcType.Metal, spcFilename) != null)
                               spcSetting= PartSPCSetting.Find(partNo.PartSpec,SpcType.Metal, spcFilename);
                            else if (fileConfig.IsHPLC && PartSPCSetting.Find(partNo.PartSpec,SpcType.HPLC, spcFilename) != null)
                               spcSetting= PartSPCSetting.Find(partNo.PartSpec,SpcType.HPLC, spcFilename);
                            else if (fileConfig.IsAdj && PartSPCSetting.Find(partNo.PartSpec,SpcType.Adj, spcFilename) != null)
                               spcSetting= PartSPCSetting.Find(partNo.PartSpec,SpcType.Adj, spcFilename);
                            else if (fileConfig.IsFill && PartSPCSetting.Find(partNo.PartSpec,SpcType.Fill, spcFilename) != null)
                               spcSetting= PartSPCSetting.Find(partNo.PartSpec,SpcType.Fill, spcFilename);
                            if (spcSetting != null)
                                spcFileName= spcSetting.SPCFile;
                            #endregion
                        }
                        if (spcFileName == "")
                        {
                            log.SubMessages.Add(new LogDetail { Message = $"批號 {row.Lot} {row.ParameterName},品名  {partNo.PartSpec} - 在{fileConfig.SPCGroupName} 找不到對應的 SPC 檔案", Type = LogType.Error });
                            return;
                        }
                        //取得機台與SPC檔案名稱對應的SPC Control Info
                        var spcfile = JsrSpcFilename.GetSPCFileInfo(fileConfig.SPCGroupName, spcFileName);
                        if (spcfile == null)
                        {
                            var spcFiles = JsrSpcFilename.GetSPCFileInfos(fileConfig.SPCGroupName, spcFileName);
                            if (!fileConfig.IsHPLC)
                            {
                                spcFiles = spcFiles.Where(f => !f.SpcFileName.ToUpperInvariant().Contains("HPLC")).ToList();
                            }

                            if (spcFiles.Count > 0)
                                spcFileName = spcFiles[0].SpcFileName; //取第一個SPC檔案名稱
                            else
                            {
                                log.SubMessages.Add(new LogDetail { Message = $"批號 {row.Lot} - 在{fileConfig.SPCGroupName} 找不到對應的 SPC 檔案", Type = LogType.Error });
                                return;
                            }
                        
                        }
                        //紀錄使用的SPCGroupName，spcFileName
                        log.SubMessages.Add(new LogDetail
                        {
                            Message = $"批號 {row.Lot} 依據 {fileConfig.SPCGroupName}/{spcFileName} 進行轉換。",
                            Type = LogType.Info
                        });
                        var spcControlInfos = SpcFileCtrlInfo.GetSpcFileCtrlInfo(fileConfig.SPCGroupName, spcFileName, "%");
                        // 找出spcControlInfos裡面有沒有對應到Excel的參數名稱，只要有部分字串符合就可以
                   
                            SpcFileCtrlInfo matchingControlInfo = null;
                            if (fileConfig.SPCGroupName == "JSR-OQC")
                                matchingControlInfo = spcControlInfos.FirstOrDefault(info => info.CtrlName.ToLowerInvariant().Contains(row.ParameterName.ToLowerInvariant()));
                            else
                            {
                                if (fileConfig.SPCGroupName.Contains("洗槽水"))
                                {
                                    if (row.ParameterName.Contains("1.01") || row.ParameterName.Contains("1.29"))
                                    {
                                        log.SubMessages.Add(new LogDetail { Message = $"批號 {row.Lot} - 在{fileConfig.SPCGroupName}/{spcFileName} 忽略 SPC 項目 {row.ParameterName}", Type = LogType.Info });
                                        return; // 這兩個參數不需要處理，直接跳過
                                    }
                                }
                                // 預處理：拆解 paraParts
                                var paraParts = row.ParameterName.Replace("Component","HPLC")//替換關鍵字，避免和Co元素名稱衝突
                                    .Split('-')
                                    .Select(p => p.Trim().ToLowerInvariant())
                                    .Where(p => !string.IsNullOrEmpty(p))
                                    .ToArray();

                                string CleanNamePart(string input)
                                {
                                    // 去除括號內容、空白、轉小寫
                                    return Regex.Replace(input ?? "", @"\([^)]*\)", "").Trim().ToLowerInvariant();
                                }


                                matchingControlInfo = spcControlInfos.FirstOrDefault(info =>
                                {
                                    #region 將SPC的 CONTROL NAME 先做一致化處理
                                    var ctrlName = SpcMapping.SpcMappingDic.ContainsKey(info.CtrlName)
                                        ? SpcMapping.SpcMappingDic[info.CtrlName]
                                        : info.CtrlName;    
                                    //如果對照表找到的項目名稱和檔案解析的回傳名稱相同，就不需做後續的比對了
                                    if (row.ParameterName==ctrlName) 
                                        return true;
                                    ctrlName = ctrlName.ToLower().Replace("r.d.","-");
                                    ctrlName=ctrlName.Replace("cps ","cps_");
                                    ctrlName=ctrlName.Replace(" 初流","-初");
                                    ctrlName=ctrlName.Replace(" 中流","-中");
                                    ctrlName=ctrlName.Replace(" 後流","-後");
                                    #endregion

                                    // 將 CtrlName 拆成兩段（最後一個 `-` 為界）
                                    var lastDash = ctrlName.LastIndexOf('-');
                                    string[] nameParts;

                                    if (lastDash >= 0)
                                    {
                                        var left = CleanNamePart(ctrlName.Substring(0, lastDash));
                                        var right = CleanNamePart(ctrlName.Substring(lastDash + 1));
                                        nameParts = new[] { left, right };
                                    }
                                    else
                                    {
                                        var trimmed = ctrlName.Trim();
                                        var suffixCandidates = new[] { "初", "中", "後" };

                                        if (trimmed.Length >= 1 && suffixCandidates.Contains(trimmed.Last().ToString()))
                                        {
                                            var right = CleanNamePart(trimmed.Substring(trimmed.Length - 1));
                                            var left = CleanNamePart(trimmed.Substring(0, trimmed.Length - 1));
                                            nameParts = new[] { left, right };
                                        }
                                        else
                                        {
                                            nameParts = new[] { CleanNamePart(ctrlName) };
                                        }
                                    }
                                    if (paraParts.Length < nameParts.Length)
                                    {
                                        var tempList = paraParts.ToList();
                                        tempList.Add(row.SampleName);
                                        paraParts = tempList.ToArray();
                                    }


                                    // 比對長度與內容（以包含為準）
                                    //return paraParts.Length == nameParts.Length &&
                                    //       paraParts.Zip(nameParts, (para, name) => name.Contains(para)).All(m => m);
                                    return LooseCompare(paraParts, nameParts);

                                });
                            }
                            if (matchingControlInfo != null)
                            {
                                //# region 新增 JsrQcDcData
                                //var jsrQcDcData = new JsrQcDcData
                                //{
                                //    IpAddress = docType.EquipmentName,
                                //    Batch = row.Lot,
                                //    Lot = row.Lot,
                                //    EquipName = docType.EquipmentName,
                                //    Parameter = matchingControlInfo.CtrlName,
                                //    DcValue = row.Value.ToString(),
                                //    Unit = row.Unit == null ? "--" : row.Unit,
                                //    DcTime = DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss"),
                                //    ProcessFlag = "Y",
                                //    ProcessName = "SpcParseService"
                                //};
                                //_dbContext.Insert(jsrQcDcData);
                                //#endregion
                                HandleSPCUploadData(matchingControlInfo, docType, row, log);
                               

                            }
                            else
                            {
                             
                                // 如果包含 D25~D99，則忽略不報錯
                                if (Regex.IsMatch(row.ParameterName, @"D(2[5-9]|[3-9][0-9])\b") && kemitekHost=="JSR")
                                {
                                    // 不符合忽略條件，記錄錯誤
                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"批號 {row.Lot} - 在{fileConfig.SPCGroupName}/{spcFileName} 不須對應 SPC 項目 {row.ParameterName}",
                                        Type = LogType.Info
                                    });
                                    return;
                                }
                                // 如果包含 DMAX，則忽略不報錯
                                if (row.ParameterName.ToUpperInvariant().Contains("DMAX"))
                                {
                                    log.SubMessages.Add(new LogDetail
                                    {
                                        Message = $"批號 {docType.Lot} - 在{fileConfig.SPCGroupName}/{spcFileName} 不須對應 SPC 項目 {row.ParameterName}",
                                        Type = LogType.Info
                                    });
                                    return;
                                }
                                // 不符合忽略條件，記錄錯誤
                                log.SubMessages.Add(new LogDetail
                                {
                                    Message = $"批號 {row.Lot} - 在{fileConfig.SPCGroupName}/{spcFileName} 中找不到對應的 SPC 項目 {row.ParameterName}",
                                    Type = LogType.Error
                                });
                            }

                    
                        }
                    else
                    { 
                        log.SubMessages.Add(new LogDetail { Message = $"批號 {row.Lot} 找不到對應的 Part No!", Type = LogType.Error });
                        return;
    
                    }
                });
            }
        }
        /// <summary>
        /// 比對參數名稱與SPC參數名稱
        /// </summary>
        /// <param name="paraParts">檔案解析參數名稱</param>
        /// <param name="nameParts">SPC參數名稱</param>
        /// <returns></returns>
        bool LooseCompare(string[] paraParts, string[] nameParts)
        {
            if (paraParts == null || nameParts == null)
                return false;

            // fallback: name.Contains(para) 每一段
            if (paraParts.Length != nameParts.Length)
                return false;
            
            bool result = true;
            for (int i = 0; i < paraParts.Length; i++)
            {
                string para = paraParts[i];
                string name = nameParts[i];
                if (name=="surfactension")
                    name="surface tension";
                para = para.Replace(">=", "≧");
                name = name.Replace(">=", "≧");
                para = para.Replace("-", "~");
                name = name.Replace("-", "~");
                para = para.Replace("um", ""); 
                name = name.Replace("um", "");
                para = para.Replace("μm", ""); 
                name = name.Replace("μm", "");
                para = para.Replace(" ", "");
                name = name.Replace(" ", "");
                para = para.Replace("cps_", "");
                name = name.Replace("cps_", "");
                para = para.Replace("≧", "");
                name = name.Replace("≧", "");

                var paraRange = ParseRangeParts(para);
                var nameRange = ParseRangeParts(name);

                #region 特殊處理
                //HPLC會比對檔案中如Component GG(HIBLESU) HPLC的參數名稱，是否和SPC對應表的 HIBLESU 對應
                if (para.Contains("hplc"))
                    result = result && para.Contains(name);
                else if (para.Contains("1.29") && name.Contains("1.3")) // 只針對 para 是 "1.29"，且 name 是 "1.30" 時視為相等
                    result = result && true; 
                // 比對右側值
                else if ((paraRange.Item1== nameRange.Item1) && (paraRange.Item2.Contains("0.57") && nameRange.Item2.Contains("0.56")))
                    result = result && true;
                // 比對左側值（若你的需求包含）
                else if (paraRange.Item1.Contains("0.57") && nameRange.Item1.Contains("0.56") && (paraRange.Item2== nameRange.Item2))
                    result = result && true;
                else    //非HPLC先比對是否包含SPC的 CtrlName是否包含檔案取得的參數名稱
                    result = result && name.Contains(para);
               
                #endregion

              
               
            }


            return result;
        }

        Tuple<string, string> ParseRangeParts(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return Tuple.Create("", "");

            var parts = input.Split(new[] { '-', '~' }, StringSplitOptions.RemoveEmptyEntries);

            if (parts.Length == 2)
                return Tuple.Create(parts[0].Trim(), parts[1].Trim());

            // 單一值視為左右相同
            return Tuple.Create(parts[0].Trim(), parts[0].Trim());
        }







        private void HandleSPCUploadData(SpcFileCtrlInfo spcFileCtrl, IDocParseType docType, ParseRowData parsedRow, LogEntry log)
        {
            double LCL, UCL;
            var kemitekHost = ConfigurationManager.AppSettings["KemitekHost"];
            if (kemitekHost == "JSR")
            {
                LCL = spcFileCtrl.GetCtrlLcl();
                UCL = spcFileCtrl.GetCtrlUcl();
            }
            else
            {
                LCL = double.TryParse(spcFileCtrl.CtrlLsl, out var lclValue) ? lclValue : double.NaN;
                UCL = double.TryParse(spcFileCtrl.CtrlUsl, out var uclValue) ? uclValue : double.NaN;
            }

            // 檢查是否超規
            bool isOutOfSpec = false;
            string outOfSpecReason = "";

            if (parsedRow.Value.HasValue)
            {
                double value = parsedRow.Value.Value;

                if (!double.IsNaN(LCL) && value < LCL)
                {
                    isOutOfSpec = true;
                    outOfSpecReason = $"數值 {value} 低於下限 {LCL}";
                }
                else if (!double.IsNaN(UCL) && value > UCL)
                {
                    isOutOfSpec = true;
                    outOfSpecReason = $"數值 {value} 超過上限 {UCL}";
                }
            }

            // 如果超規，更新 parsedRow.Result
            if (isOutOfSpec)
            {
                parsedRow.Result = outOfSpecReason;
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"批號 {(docType.Lot != "NA" ? docType.Lot : parsedRow.Lot)} - 參數 {parsedRow.ParameterName} 超規: {outOfSpecReason}",
                    Type = LogType.Warn
                });
            }
            else
            {
                // 未超規，記錄檢查成功訊息
                log.SubMessages.Add(new LogDetail
                {
                    Message = $"批號 {(docType.Lot != "NA" ? docType.Lot : parsedRow.Lot)} - 參數 {parsedRow.ParameterName} SPC 規格檢查通過 (值: {parsedRow.Value}, 範圍: {(double.IsNaN(LCL) ? "無下限" : LCL.ToString())} ~ {(double.IsNaN(UCL) ? "無上限" : UCL.ToString())})",
                    Type = LogType.Info
                });
            }
            string realLot = parsedRow.Lot;
            if (docType.Lot != "NA")
                realLot = docType.Lot;
            WorkOrderMaster wo = _jsrService.GetWOByLot(realLot);
            if (wo == null)
            {
                throw new Exception($"批號 {realLot} 找不到對應的工單資料");
            }
            //執行SPC上傳
            var uploadInfo = _jsrService.GetOrCreateSpcUploadInfoByLot(wo, spcFileCtrl, docType.EquipmentName, _dcMateService.GetDBTime());

            // 確保 Items 集合有初始化
            if (uploadInfo.Items == null)
                uploadInfo.Items = new List<JsrSpcUploadInfoItem>();
            var spcItemValue = parsedRow.Value?.ToString();
            string convertSpcMessage="";
            //如果 uploadInfoItem 的 Formula 有值，代表是nano的倍數資料，進行數字有效位數計算轉換
            if (!String.IsNullOrEmpty(docType.ConvertRatio.ToString()) && docType.ConvertRatio.ToString() != "-1")
            {
                // 使用 SmartRound 方法進行四捨五入處理
                var oldValue = spcItemValue;
                spcItemValue = SmartRound(spcItemValue);
                convertSpcMessage=$", SPC [{spcFileCtrl.CtrlName}] 值轉換 : {oldValue} -> {spcItemValue} 轉換。";
            }
            //如果 spcFilenameCtrlInfo 的 Formula 有值，代表是SPC的上傳的倍數資料，進行數字倍數計算轉換
            if (!String.IsNullOrEmpty(spcFileCtrl.Formula) && docType.ConvertRatio.ToString().Contains("X"))
            {
                int formulaValue = Convert.ToInt32(spcFileCtrl.Formula.Replace("X", ""));
                var oldValue = spcItemValue;
                spcItemValue = (Convert.ToDecimal(spcItemValue) * formulaValue).ToString();
                convertSpcMessage = $", SPC [{spcFileCtrl.CtrlName}] 值轉換 : {oldValue}  ->{spcFileCtrl.Formula}-> {spcItemValue} 轉換。";

            }
            var eqpInfo = _dcMateService.GetEqpMaster(docType.EquipmentName);
            var reportUser = docType.EquipmentName;
            if (eqpInfo != null && !string.IsNullOrEmpty(eqpInfo.BookingLot))
            {
                reportUser = eqpInfo.EditUser;
            }
            // 依據 ParseRowData 加入新的子項目
            // 檢查是否已存在相同的項目
            var existSpcUploadItem = _jsrService.GetSpcUploadInfoItemByLot(uploadInfo.Lot, spcFileCtrl.SpcFileName, spcFileCtrl.SpcGroupName, spcFileCtrl.CtrlName, "PROCESS");
            if (existSpcUploadItem != null)
            {
                uploadInfo.ReportTime = _dcMateService.GetDBTime();
                uploadInfo.ReportUser = reportUser;
                _dbContext.Update(uploadInfo);
                // 更新現有項目的值
                existSpcUploadItem.DcItemValue = parsedRow.Value?.ToString();
                existSpcUploadItem.SpcItemValue = spcItemValue;
                existSpcUploadItem.ReportTime = uploadInfo.ReportTime;
                existSpcUploadItem.ReportUser = reportUser;
                existSpcUploadItem.EquipName = docType.EquipmentName;
                existSpcUploadItem.Valid = parsedRow.Result == null;
                existSpcUploadItem.Notes = parsedRow.Result == null ? "" : Convert.ToString(parsedRow.Result);
                existSpcUploadItem.JsrSpcSummaryFlag = "PROCESS";
                existSpcUploadItem.Formula = docType.ConvertRatio.ToString();
                _dbContext.Update(existSpcUploadItem);
            }
            else
            {
                uploadInfo.ReportTime = _dcMateService.GetDBTime();
                uploadInfo.ReportUser = reportUser;
                _dbContext.Update(uploadInfo);

                // 新增子項目
                var newItem = new JsrSpcUploadInfoItem
                {
                    JsrSpcUploadInfoSid = uploadInfo.JsrSpcUploadInfoSid,
                    DataLinkSid = uploadInfo.DataLinkSid,
                    JsrSpcUploadInfoItemSid = _dcMateService.GetDBSid(),
                    DcItemName = spcFileCtrl.CtrlName,
                    DcItemValue = parsedRow.Value?.ToString(),
                    SpcItemValue = spcItemValue,
                    Lot = uploadInfo.Lot,
                    Wo = uploadInfo.Wo,
                    EquipName = docType.EquipmentName,
                    ReportTime = uploadInfo.ReportTime,
                    ReportUser = reportUser,// 可根據需求替換為實際的使用者
                    Valid = parsedRow.Result == null,
                    Notes = parsedRow.Result == null ? "" : Convert.ToString(parsedRow.Result),
                    Formula = docType.ConvertRatio.ToString(),
                    JsrSpcSummaryFlag = "PROCESS"
                };
                _dbContext.Insert(newItem);
                uploadInfo.Items.Add(newItem);
            }
            if (spcFileCtrl.SpcGroupName.Contains("洗槽水"))
            {
                var spcUpoader = new SpcUploader(_dbContext, log);
                var uploadItems = _jsrService.GetSpcWaitUploadInfoItems(uploadInfo);
                // 排除已經發送過 SPC 的項目，以及已經在 uploadInfo.Items 中的項目（避免重複加入）
                var existingItemSids = new HashSet<decimal>(uploadInfo.Items.Select(i => i.JsrSpcUploadInfoItemSid));
                var itemsToUpload = uploadItems.Where(item => item.SendSPCTime == null && !existingItemSids.Contains(item.JsrSpcUploadInfoItemSid)).ToList();
                var excludedCount = uploadItems.Count - itemsToUpload.Count;
                if (excludedCount > 0)
                {
                    log.SubMessages.Add(new LogDetail { Message = $"批號 {docType.Lot} - 洗槽水排除 {excludedCount} 個已發送或重複的 SPC 項目", Type = LogType.Info });
                }
                uploadInfo.Items.AddRange(itemsToUpload);
                spcUpoader.UploadSPC(uploadInfo, true,null, log);
            }
            log.SubMessages.Add(new LogDetail { Message = $"{parsedRow.Lot} 轉換項目 {parsedRow.ParameterName} 為 {spcFileCtrl.CtrlName} = {parsedRow.Value} 成功 {convertSpcMessage}", Type = LogType.Info });
    
            // 處理 SourceDataList 中的項目
            if (parsedRow.SourceDataList.Count > 0)
            {
                HandleSourceDataUpload(wo, docType, parsedRow,realLot, log);
                
            }
        }
        // 修改 SmartRound 方法：小數點後的數值不算在 length 計算
        public static string SmartRound(string input)
        {
            // 特殊符號判斷（如 "--"）
            if (input == "--")
                return "--";

            // 嘗試轉成數字
            if (!double.TryParse(input, out double number))
                return input; // 無法轉成數字，原樣回傳

            // 只計算小數點前的長度
            int integerLength = input.Contains(".") ? input.Split('.')[0].Length : input.Length;

            // 根據整數位數決定保留幾位（這邊保留 2 位有效位數）
            if (integerLength <= 2)
            {
                return input; // 不進行四捨五入
            }
            else if (integerLength <= 4)
            {
                int roundTo = integerLength - 2;
                double factor = Math.Pow(10, roundTo);
                double rounded = Math.Round(number / factor, MidpointRounding.AwayFromZero) * factor;
                return ((long)rounded).ToString(); // 去掉小數點
            }
            else
            {
                int roundTo = integerLength - 3;
                double factor = Math.Pow(10, roundTo);
                double rounded = Math.Round(number / factor, MidpointRounding.AwayFromZero) * factor;
                return ((long)rounded).ToString(); // 去掉小數點
            }
        }

        /// <summary>
        /// 處理 SourceData 項目的 SPC 上傳
        /// </summary>
        /// <param name="spcFileCtrl">SPC 檔案控制資訊</param>
        /// <param name="docType">文件解析類型</param>
        /// <param name="parsedRow">解析的行數據</param>
        /// <param name="realLot">實際批號</param>
        /// <param name="log">日誌條目</param>
        private void HandleSourceDataUpload(WorkOrderMaster wo, IDocParseType docType, ParseRowData parsedRow, 
          string realLot, LogEntry log)
        {
     
            JsrSpcUploadInfo uploadSrcInfo = null;
            foreach (var sourceData in parsedRow.SourceDataList)
            {
                // 檢查是否有對應的 SPC 控制項目
                var sourceSpcCtrl = _jsrService.GetSPCControlInfo("AGC-OQC(Analysis raw data)", sourceData.SPCFileName, sourceData.ParameterName);
                if (sourceSpcCtrl != null)
                {
                    uploadSrcInfo = _jsrService.GetOrCreateSpcUploadInfoByLot(wo, sourceSpcCtrl, docType.EquipmentName, _dcMateService.GetDBTime(),"FORCE_COMPLETE");

                    // 為 SourceData 項目建立 JsrQcDcData
                    var sourceJsrQcDcData = new JsrQcDcData
                    {
                        IpAddress = docType.EquipmentName,
                        Batch = realLot,
                        Lot = realLot,
                        EquipName = docType.EquipmentName,
                        Parameter = sourceData.ParameterName,
                        DcValue = sourceData.OriginalValue.ToString(),
                        Unit = parsedRow.Unit ?? "--",
                        DcTime = uploadSrcInfo.ReportTime.ToString(),
                        ProcessFlag = "Y",
                        ProcessName = "SpcParseService"
                    };
                    _dbContext.Insert(sourceJsrQcDcData);
                
                    // 為 SourceData 建立 SPC Upload Item
                    var existingSourceItem = _jsrService.GetSpcUploadInfoItemByLot(uploadSrcInfo.Lot, sourceSpcCtrl.SpcFileName, 
                        sourceSpcCtrl.SpcGroupName, sourceData.ParameterName, "PROCESS");
            
                    if (existingSourceItem != null)
                    {
                        // 更新現有的 SourceData 項目
                        existingSourceItem.DcItemValue = sourceData.OriginalValue.ToString();
                        existingSourceItem.SpcItemValue = sourceData.OriginalValue.ToString();
                        existingSourceItem.ReportTime = uploadSrcInfo.ReportTime;
                        existingSourceItem.ReportUser = uploadSrcInfo.ReportUser;
                        existingSourceItem.EquipName = docType.EquipmentName;
                        existingSourceItem.Valid = true;
                        existingSourceItem.Notes = parsedRow.Result == null ? "" : Convert.ToString(parsedRow.Result);
                        existingSourceItem.JsrSpcSummaryFlag = "PROCESS";
                        existingSourceItem.Formula = docType.ConvertRatio.ToString();
                        _dbContext.Update(existingSourceItem);
                    }
                    else
                    {
                        // 新增 SourceData SPC Upload Item
                        var newSourceItem = new JsrSpcUploadInfoItem
                        {
                            JsrSpcUploadInfoSid = uploadSrcInfo.JsrSpcUploadInfoSid,
                            DataLinkSid = uploadSrcInfo.DataLinkSid,
                            JsrSpcUploadInfoItemSid = _dcMateService.GetDBSid(),
                            DcItemName = sourceData.ParameterName,
                            DcItemValue = sourceData.OriginalValue.ToString(),
                            SpcItemValue = sourceData.OriginalValue.ToString(),
                            Lot = uploadSrcInfo.Lot,
                            Wo = uploadSrcInfo.Wo,
                            EquipName = docType.EquipmentName,
                            ReportTime = uploadSrcInfo.ReportTime,
                            ReportUser = docType.EquipmentName,
                            Valid = true,
                            Notes = parsedRow.Result == null ? "" : Convert.ToString(parsedRow.Result),
                            Formula = docType.ConvertRatio.ToString(),
                            JsrSpcSummaryFlag = "PROCESS"
                        };
                        _dbContext.Insert(newSourceItem);
                        uploadSrcInfo.Items.Add(newSourceItem);
                    }

                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"批號 {realLot} : {sourceData.SPCFileName}-{sourceSpcCtrl.CtrlName} 包含原始項目 {sourceData.ParameterName} ，原始資料為 {sourceData.OriginalValue} 成功", 
                        Type = LogType.Info 
                    });
               
                }
                else
                {
                    log.SubMessages.Add(new LogDetail 
                    { 
                        Message = $"批號 {realLot} : {sourceData.SPCFileName} - {sourceData.ParameterName} 在 SPC 中找不到對應的控制項目", 
                        Type = LogType.Warn 
                    });
                }
            }
        }
    }
}