using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Linq;

namespace WeyuSPCService
{
      
    public class SpcApiResult
    {
        public string Result { get; set; }
        public string ApiSn { get; set; }
        public string AlarmMail { get; set; }
        public string InputErr { get; set; }

        // 原始 <exception> XML 清單
        public List<XElement> Exceptions { get; set; } = new List<XElement>();

        // 處理後的 ctrl_item 清單
        public List<CtrlItem> ExceptionItems => Exceptions
            ?.Select(x => new CtrlItem
            {
                CtrlName = x.Element("ctrl_name")?.Value,
                AlarmNo = x.Element("alarm_no")?.Value,
                ErrId = x.Element("err_id")?.Value,

                OosOccurrences = x.Elements("oos_occurred")
                    .Select(o => new OosInfo
                    {
                        OosNo = o.Element("oos_no")?.Value,
                        OosData = o.Element("oos_data")?.Value,
                        OosTime = o.Element("oos_time")?.Value
                    }).ToList(),

                OowOccurrences = x.Elements("oow_occurred")
                    .Select(o => new OowInfo
                    {
                        OowNo = o.Element("oow_no")?.Value,
                        OowData = o.Element("oow_data")?.Value,
                        OowTime = o.Element("oow_time")?.Value
                    }).ToList(),

                OocTime = x.Element("ooc_occurred")?.Element("ooc_time")?.Value,

                OocUpperViolations = x.Element("ooc_occurred")?
                    .Element("ooc_upper")?
                    .Elements("violate_rule")
                    .Select(r => new SpcRuleViolation
                    {
                        RuleNo = r.Element("rule_no")?.Value,
                        RuleMsg = r.Element("rule_msg")?.Value
                    }).ToList() ?? new List<SpcRuleViolation>(),

                OocLowerViolations = x.Element("ooc_occurred")?
                    .Element("ooc_lower")?
                    .Elements("violate_rule")
                    .Select(r => new SpcRuleViolation
                    {
                        RuleNo = r.Element("rule_no")?.Value,
                        RuleMsg = r.Element("rule_msg")?.Value
                    }).ToList() ?? new List<SpcRuleViolation>()
            })
            .ToList() ?? new List<CtrlItem>();
        public string ExceptionCode { get; set; }
        public string ExceptionMessage { get; set; }
        /// <summary>
        /// 將所有 ExceptionItem 彙總為一筆文字描述
        /// </summary>
        public string ToSummaryString()
        {
            return string.Join("；", ExceptionItems.Select(item =>
            {
                var info = new List<string> { item.CtrlName };

                // OOS 資訊
                var oosList = item.OosOccurrences.Select(o =>
                    $"OOS#{o.OosNo} 值:{o.OosData} 時間:{o.OosTime}");

                // OOW 資訊
                var oowList = item.OowOccurrences.Select(o =>
                    $"OOW#{o.OowNo} 值:{o.OowData} 時間:{o.OowTime}");

                // OOC 資訊
                if (!string.IsNullOrEmpty(item.OocTime))
                    info.Add($"OOC時間:{item.OocTime}");

                var oocList = item.OocUpperViolations
                    .Select(v => $"OOC(上側) - {v.RuleMsg}")
                    .Concat(item.OocLowerViolations.Select(v => $"OOC(下側) - {v.RuleMsg}"));

                info.AddRange(oosList);
                info.AddRange(oowList);
                info.AddRange(oocList);

                if (!string.IsNullOrEmpty(item.AlarmNo)) info.Add($"Alarm: {item.AlarmNo}");
                if (!string.IsNullOrEmpty(item.ErrId)) info.Add($"錯誤ID: {item.ErrId}");

                return string.Join("，", info);
            }));
        }

        /// <summary>
        /// 取得所有例外項目的彙總資訊
        /// </summary>
        /// <returns>例外項目的彙總字串</returns>
        public string GetExceptionItemsSummary()
        {
            if (ExceptionItems == null || ExceptionItems.Count == 0)
                return string.Empty;

            var summaryItems = new List<string>();
    
            foreach (var item in ExceptionItems)
            {
                var itemSummary = new List<string>();
        
                // 控制項名稱
                if (!string.IsNullOrWhiteSpace(item.CtrlName))
                    itemSummary.Add($"項目:{item.CtrlName}");
            
                // OOS 項目
                if (item.OosOccurrences != null && item.OosOccurrences.Count > 0)
                    itemSummary.Add($"OOS({item.OosOccurrences.Count}筆)");
            
                // OOW 項目  
                if (item.OowOccurrences != null && item.OowOccurrences.Count > 0)
                    itemSummary.Add($"OOW({item.OowOccurrences.Count}筆)");
            
                // OOC 項目
                var oocCount = (item.OocUpperViolations?.Count ?? 0) + (item.OocLowerViolations?.Count ?? 0);
                if (oocCount > 0)
                    itemSummary.Add($"OOC({oocCount}筆)");
            
                if (itemSummary.Count > 0)
                    summaryItems.Add(string.Join(" ", itemSummary));
            }
    
            return string.Join("; ", summaryItems);
        }
    }

    public class CtrlItem
    {
        public string CtrlName { get; set; }
        public string AlarmNo { get; set; }
        public string ErrId { get; set; }

        public List<OosInfo> OosOccurrences { get; set; } = new List<OosInfo>();
        public List<OowInfo> OowOccurrences { get; set; } = new List<OowInfo>();

        public string OocTime { get; set; }
        public List<SpcRuleViolation> OocUpperViolations { get; set; } = new List<SpcRuleViolation>();
        public List<SpcRuleViolation> OocLowerViolations { get; set; } = new List<SpcRuleViolation>();
    }

    public class OosInfo
    {
        public string OosNo { get; set; }
        public string OosData { get; set; }
        public string OosTime { get; set; }
    }

    public class OowInfo
    {
        public string OowNo { get; set; }
        public string OowData { get; set; }
        public string OowTime { get; set; }
    }

    public class SpcRuleViolation
    {
        public string RuleNo { get; set; }
        public string RuleMsg { get; set; }
    }

}
