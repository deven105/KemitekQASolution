using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using System.Web;
using System.Web.Http;
using System.Web.Hosting;

namespace WeyuDbCoreAPI.Controllers
{
    public class FilesController : ApiController
    {
        private readonly string _uploadPath;

        public FilesController()
        {
            // 從 web.config 讀取上傳路徑
            var configPath = ConfigurationManager.AppSettings["UploadPath"];
            
            if (string.IsNullOrEmpty(configPath))
            {
                // 如果 web.config 沒有設定，則使用預設路徑
                _uploadPath = HostingEnvironment.MapPath("~/App_Data/uploads/");
            }
            else
            {
                // 如果是相對路徑，則轉換為絕對路徑
                _uploadPath = configPath.StartsWith("~/") 
                    ? HostingEnvironment.MapPath(configPath)
                    : configPath;
            }

            // 確保上傳目錄存在
            if (!Directory.Exists(_uploadPath))
            {
                Directory.CreateDirectory(_uploadPath);
            }
        }

        // GET api/files/{groupName} - 列出指定群組的所有檔案
        [HttpGet]
        [Route("api/files/{groupName}")]
        public IHttpActionResult GetFiles(string groupName)
        {
            try
            {
                if (string.IsNullOrEmpty(groupName))
                {
                    return BadRequest("群組名稱不能為空");
                }

                var groupPath = Path.Combine(_uploadPath, groupName);
                
                if (!Directory.Exists(groupPath))
                {
                    return Ok(new List<object>()); // 回傳空陣列
                }

                var files = Directory.GetFiles(groupPath)
                    .Select(f => new
                    {
                        FileName = Path.GetFileName(f),
                        FileSize = new FileInfo(f).Length,
                        CreatedDate = File.GetCreationTime(f),
                        ModifiedDate = File.GetLastWriteTime(f),
                        GroupName = groupName
                    })
                    .ToList();

                return Ok(files);
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // GET api/files - 列出所有群組
        [HttpGet]
        [Route("api/files")]
        public IHttpActionResult GetGroups()
        {
            try
            {
                var groups = Directory.GetDirectories(_uploadPath)
                    .Select(d => new
                    {
                        GroupName = Path.GetFileName(d),
                        FileCount = Directory.GetFiles(d).Length,
                        CreatedDate = Directory.GetCreationTime(d),
                        ModifiedDate = Directory.GetLastWriteTime(d)
                    })
                    .ToList();

                return Ok(groups);
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // POST api/files/upload/{groupName} - 上傳檔案到指定群組
        [HttpPost]
        [Route("api/files/upload/{groupName}")]
        public async Task<IHttpActionResult> UploadFile(string groupName)
        {
            try
            {
                if (string.IsNullOrEmpty(groupName))
                {
                    return BadRequest("群組名稱不能為空");
                }

                // 檢查是否為 multipart/form-data
                if (!Request.Content.IsMimeMultipartContent())
                {
                    return BadRequest("不支援的內容類型，請使用 multipart/form-data");
                }

                // 建立群組目錄
                var groupPath = Path.Combine(_uploadPath, groupName);
                if (!Directory.Exists(groupPath))
                {
                    Directory.CreateDirectory(groupPath);
                }

                var provider = new MultipartFormDataStreamProvider(groupPath);
                await Request.Content.ReadAsMultipartAsync(provider);

                var uploadedFiles = new List<object>();

                foreach (var fileData in provider.FileData)
                {
                    var originalFileName = fileData.Headers.ContentDisposition.FileName.Trim('"');
                    var finalFilePath = Path.Combine(groupPath, originalFileName);

                    // 如果檔案已存在，則覆蓋
                    if (File.Exists(finalFilePath))
                    {
                        File.Delete(finalFilePath);
                    }

                    // 移動檔案到最終位置（使用原始檔名）
                    File.Move(fileData.LocalFileName, finalFilePath);

                    var fileInfo = new
                    {
                        OriginalFileName = originalFileName,
                        GroupName = groupName,
                        FileSize = new FileInfo(finalFilePath).Length,
                        ContentType = fileData.Headers.ContentType?.MediaType ?? "application/octet-stream",
                        UploadDate = DateTime.Now,
                        FilePath = finalFilePath,
                        Status = File.Exists(Path.Combine(groupPath, originalFileName)) ? "覆蓋" : "新增"
                    };

                    uploadedFiles.Add(fileInfo);
                }

                return Ok(new { message = "檔案上傳成功", groupName = groupName, files = uploadedFiles });
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // GET api/files/download/{groupName}?filename={filename} - 下載指定群組的檔案
        [HttpGet]
        [Route("api/files/download/{groupName}")]
        public HttpResponseMessage DownloadFile(string groupName, string filename)
        {
            try
            {
                if (string.IsNullOrEmpty(groupName) || string.IsNullOrEmpty(filename))
                {
                    return Request.CreateResponse(HttpStatusCode.BadRequest, "群組名稱和檔案名稱不能為空");
                }

                var filePath = Path.Combine(_uploadPath, groupName, filename);

                if (!File.Exists(filePath))
                {
                    return Request.CreateResponse(HttpStatusCode.NotFound, "檔案不存在");
                }

                var fileBytes = File.ReadAllBytes(filePath);
                var response = new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = new ByteArrayContent(fileBytes)
                };

                response.Content.Headers.ContentDisposition = new ContentDispositionHeaderValue("attachment")
                {
                    FileName = filename
                };

                response.Content.Headers.ContentType = new MediaTypeHeaderValue(GetMimeType(filename));

                return response;
            }
            catch (Exception ex)
            {
                return Request.CreateResponse(HttpStatusCode.InternalServerError, ex.Message);
            }
        }

        // DELETE api/files/file/{groupName}?filename={filename} - 刪除指定群組的檔案
        [HttpDelete]
        [Route("api/files/file/{groupName}")]
        public IHttpActionResult DeleteFile(string groupName, string filename)
        {
            try
            {
                if (string.IsNullOrEmpty(groupName) || string.IsNullOrEmpty(filename))
                {
                    return BadRequest("群組名稱和檔案名稱不能為空");
                }

                var filePath = Path.Combine(_uploadPath, groupName, filename);

                if (!File.Exists(filePath))
                {
                    return NotFound();
                }

                File.Delete(filePath);

                // 如果群組目錄為空，可選擇是否刪除目錄
                var groupPath = Path.Combine(_uploadPath, groupName);
                if (Directory.Exists(groupPath) && !Directory.GetFiles(groupPath).Any())
                {
                    Directory.Delete(groupPath);
                }

                return Ok(new { message = "檔案刪除成功", groupName = groupName, filename = filename });
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // DELETE api/files/group/{groupName} - 刪除整個群組
        [HttpDelete]
        [Route("api/files/group/{groupName}")]
        public IHttpActionResult DeleteGroup(string groupName)
        {
            try
            {
                if (string.IsNullOrEmpty(groupName))
                {
                    return BadRequest("群組名稱不能為空");
                }

                var groupPath = Path.Combine(_uploadPath, groupName);

                if (!Directory.Exists(groupPath))
                {
                    return NotFound();
                }

                Directory.Delete(groupPath, true); // 遞迴刪除目錄及其內容

                return Ok(new { message = "群組刪除成功", groupName = groupName });
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // 取得檔案的 MIME 類型
        private string GetMimeType(string fileName)
        {
            var extension = Path.GetExtension(fileName).ToLowerInvariant();
            
            var mimeTypes = new Dictionary<string, string>
            {
                { ".txt", "text/plain" },
                { ".pdf", "application/pdf" },
                { ".doc", "application/msword" },
                { ".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
                { ".xls", "application/vnd.ms-excel" },
                { ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
                { ".png", "image/png" },
                { ".jpg", "image/jpeg" },
                { ".jpeg", "image/jpeg" },
                { ".gif", "image/gif" },
                { ".csv", "text/csv" },
                { ".zip", "application/zip" },
                { ".rar", "application/x-rar-compressed" }
            };

            return mimeTypes.ContainsKey(extension) ? mimeTypes[extension] : "application/octet-stream";
        }
    }
}