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
    /// 定義文件解析類型的介面。
    /// </summary>
    internal interface IDocParseType
    {
        /// <summary>
        /// 取得或設定設備名稱。
        /// </summary>
        string EquipmentName { get; set; }

        /// <summary>
        /// 取得或設定批次號。
        /// </summary>
        string Lot { get; set; }

        /// <summary>
        /// 取得或設定文件資訊。
        /// </summary>
        List<FileInfo> Files { get; set; }

        /// <summary>
        /// 解析文件物件並返回解析的行數據集合。
        /// </summary>
        /// <param name="docObj">要解析的文件物件。</param>
        /// <param name="log">記錄解析過程的日誌條目。</param>
        /// <returns>包含解析結果的行數據集合。</returns>
        List<ParseRowData> Parse(List<object> docObjs, LogEntry log, string spc);
        /// <summary>
        /// 取值後的轉換倍率
        /// </summary>
        decimal ConvertRatio { get; set; }
        /// <summary>
        /// I,M,F
        /// </summary>
        string SampleName { get; set; }
    }
}
