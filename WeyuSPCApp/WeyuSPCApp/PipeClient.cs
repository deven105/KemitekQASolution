using System;
using System.Configuration;
using System.IO;
using System.IO.Pipes;
using System.Text;
using System.Threading.Tasks;

namespace WeyuSPCApp
{
    public static class PipeClient
    {
        public static async Task StartListeningAsync(Action<string> onMessage)
        {
            string pipeName = ConfigurationManager.AppSettings["PipeName"] ?? "WeyuLogPipe";
            while (true)
            {
                try
                {
                    using (var pipe = new NamedPipeClientStream(".", pipeName, PipeDirection.In))
                    {
                        pipe.Connect(5000);
                        using (var reader = new StreamReader(pipe, Encoding.UTF8))
                        {
                            while (pipe.IsConnected && !reader.EndOfStream)
                            {
                                string message = reader.ReadLine();
                                if (!string.IsNullOrEmpty(message))
                                {
                                    onMessage?.Invoke(message);
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("PipeClient 發生錯誤：" + ex.Message);
                }

                // 等待一段時間後重試連線
                await Task.Delay(5000);
            }
        }
    }
}
