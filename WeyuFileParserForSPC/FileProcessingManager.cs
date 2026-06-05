// 新建一個檔案：WeyuFileParserForSPC/FileProcessingManager.cs
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;

namespace WeyuSPCService
{
    /// <summary>
    /// 全局檔案處理管理器，負責追蹤正在處理的檔案
    /// </summary>
    public static class FileProcessingManager
    {
        // 全局檔案處理清單 - 使用 ConcurrentDictionary 確保線程安全
        private static ConcurrentDictionary<string, FileProcessInfo> _globalFileProcessingList = new ConcurrentDictionary<string, FileProcessInfo>();
        
        // 檔案處理狀態變化事件
        public static event EventHandler<FileProcessEventArgs> FileProcessChanged;

        // 檢查檔案是否正在處理中
        public static bool IsFileProcessing(string filePath)
        {
            // 檢查檔案是否在處理中且動作為處理中
            return _globalFileProcessingList.TryGetValue(filePath, out var fileInfo) &&
                   fileInfo.LastAction == FileProcessAction.Started;
        }

        // 取得所有處理中的檔案清單
        public static List<FileProcessInfo> GetAllProcessingFiles()
        {
            return new List<FileProcessInfo>(_globalFileProcessingList.Values);
        }

        // 添加檔案到處理中清單
        public static void AddFileToProcessingList(string filePath, string processType)
        {
            var fileInfo = new FileProcessInfo
            {
                FilePath = filePath,
                FileName = Path.GetFileName(filePath),
                ProcessType = processType,
                StartTime = DateTime.Now,
                Status = "處理中",
                LastAction = FileProcessAction.Started // 紀錄動作
            };

            _globalFileProcessingList.TryAdd(filePath, fileInfo);
            
            // 觸發檔案處理狀態變化事件
            OnFileProcessChanged(new FileProcessEventArgs(fileInfo, FileProcessAction.Started));
        }

        // 移除檔案從處理中清單
        public static void RemoveFileFromProcessingList(string filePath, bool isSuccess = true)
        {
            if (_globalFileProcessingList.TryGetValue(filePath, out var fileInfo))
            {
                fileInfo.EndTime = DateTime.Now;
                fileInfo.Status = isSuccess ? "完成" : "失敗";
                fileInfo.ElapsedTime = (fileInfo.EndTime - fileInfo.StartTime).TotalSeconds.ToString("F2") + " 秒";
                fileInfo.LastAction = FileProcessAction.Completed; // 紀錄動作
                
                // 觸發檔案處理狀態變化事件
                OnFileProcessChanged(new FileProcessEventArgs(fileInfo, FileProcessAction.Completed));
                
                // 暫時保留檔案記錄，不立即移除
                // _globalFileProcessingList.TryRemove(filePath, out _);
            }
        }

        // 清除過期的檔案記錄 (超過指定時間的)
        public static void ClearExpiredEntries(TimeSpan expiryTime)
        {
            var expiredItems = new List<string>();
            foreach (var kvp in _globalFileProcessingList)
            {
                // 如果處理已完成且超過指定時間，標記為過期
                if (kvp.Value.Status != "處理中" && 
                    (DateTime.Now - kvp.Value.EndTime) > expiryTime)
                {
                    expiredItems.Add(kvp.Key);
                }
            }

            // 移除過期項目
            foreach (var key in expiredItems)
            {
                if (_globalFileProcessingList.TryRemove(key, out var fileInfo))
                {
                    fileInfo.LastAction = FileProcessAction.Removed; // 紀錄動作
                    
                    // 觸發檔案處理狀態變化事件
                    OnFileProcessChanged(new FileProcessEventArgs(fileInfo, FileProcessAction.Removed));
                }
            }
        }

        // 觸發檔案處理狀態變化事件
        private static void OnFileProcessChanged(FileProcessEventArgs e)
        {
            FileProcessChanged?.Invoke(null, e);
        }
    }

    // 檔案處理資訊類別
    public class FileProcessInfo
    {
        public string FilePath { get; set; }
        public string FileName { get; set; }
        public string ProcessType { get; set; }
        public DateTime StartTime { get; set; }
        public DateTime EndTime { get; set; }
        public string Status { get; set; }
        public string ElapsedTime { get; set; }
        public FileProcessAction LastAction { get; set; } // 紀錄最後動作
    }

    // 檔案處理事件參數
    public class FileProcessEventArgs : EventArgs
    {
        public FileProcessInfo FileInfo { get; }
        public FileProcessAction Action { get; }

        public FileProcessEventArgs(FileProcessInfo fileInfo, FileProcessAction action)
        {
            FileInfo = fileInfo;
            Action = action;
        }
    }

    // 檔案處理動作列舉
    public enum FileProcessAction
    {
        Started,
        Completed,
        Removed
    }
}
