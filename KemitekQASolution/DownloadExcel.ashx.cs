using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel; // 使用 .xlsx 格式
using System;
using System.IO;
using System.Web;
using WeyuCore_H5.Models.JSR;

namespace KemitekQAWeb
{
    public class DownloadExcel : IHttpHandler
    {
        public void ProcessRequest(HttpContext context)
        {
            try
            {
                string sid = context.Request.QueryString["sid"];
                if (string.IsNullOrEmpty(sid))
                {
                    context.Response.StatusCode = 400;
                    context.Response.Write("缺少必要的 sid 參數");
                    return;
                }

                // 取得 SPC 資料（請依你實際邏輯替換）
                var jsrService = JSRService.CretaeInstance();
                var info = jsrService.GetSpcUploadInfosBySID(sid);
                if (info == null || info.Items == null || info.Items.Count == 0)
                {
                    context.Response.StatusCode = 404;
                    context.Response.Write("找不到對應的 SPC 資料");
                    return;
                }
                
                var lotLevels = jsrService.GetJsrSPCLevelValues(info.Lot, info.SpcGroupName,info.SpcFileName);
                if (lotLevels == null  || lotLevels.Count == 0)
                {
                    context.Response.StatusCode = 404;
                    context.Response.Write("找不到對應的層別資料");
                    return;
                }
                IWorkbook workbook = new XSSFWorkbook();
                ISheet sheet = workbook.CreateSheet("SPC");

                // 表頭
                IRow headerRow = sheet.CreateRow(0);
                var colIdx=0;
                headerRow.CreateCell(0).SetCellValue("Lot");
                colIdx++;
                for (int i = 0; i < info.Items.Count; i++)
                {
                    headerRow.CreateCell(colIdx).SetCellValue(info.Items[i].DcItemName);
                    colIdx++;
                }
                for (int i = 0; i < lotLevels.Count; i++)
                {
                    headerRow.CreateCell(colIdx).SetCellValue(lotLevels[i].LevelName);
                    colIdx++;
                }
                // 資料列
                colIdx=0;
                IRow dataRow = sheet.CreateRow(1);
                dataRow.CreateCell(0).SetCellValue(info.Lot);
                colIdx++;
                for (int i = 0; i < info.Items.Count; i++)
                {
                    dataRow.CreateCell(colIdx).SetCellValue(Convert.ToString(info.Items[i].DcItemValue));
                    colIdx++;
                }
                for (int i = 0; i < lotLevels.Count; i++)
                {
                    dataRow.CreateCell(colIdx).SetCellValue(lotLevels[i].LevelValue);
                    colIdx++;
                }
                using (var ms = new MemoryStream())
                {
                    workbook.Write(ms);
                    byte[] fileBytes = ms.ToArray();

                    string fileName = $"SPC_{info.Lot}_{info.SpcFileName}.xlsx";
                    fileName = HttpUtility.UrlEncode(fileName, System.Text.Encoding.UTF8);

                    context.Response.Clear();
                    context.Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
                    context.Response.AddHeader("Content-Disposition", $"attachment; filename={fileName}");
                    context.Response.BinaryWrite(fileBytes);
                    context.Response.Flush();
                    context.Response.End(); // 在 Handler 中使用 OK
                }
            }
            catch (Exception ex)
            {
                context.Response.StatusCode = 500;
                context.Response.Write("匯出發生錯誤：" + ex.Message);
            }
        }

        public bool IsReusable => false;
    }

}