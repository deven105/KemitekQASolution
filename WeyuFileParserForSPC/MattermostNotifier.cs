using Newtonsoft.Json;
using System;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading.Tasks;

namespace WeyuFileParserForSPC
{
    public class MattermostNotifier
    {
        private readonly string _serverUrl;
        private readonly string _channelId;
        private readonly string _botToken;
        private readonly HttpClient _httpClient;

        public MattermostNotifier(string serverUrl, string channelId, string botToken)
        {
            _serverUrl = serverUrl.TrimEnd('/');
            _channelId = channelId;
            _botToken = botToken;

            _httpClient = new HttpClient();
            _httpClient.DefaultRequestHeaders.Authorization =
                new AuthenticationHeaderValue("Bearer", _botToken);
        }

        public async Task<bool> SendAlertAsync(string message)
        {
            var postUrl = $"{_serverUrl}/api/v4/posts";

            var payload = new
            {
                channel_id = _channelId,
                message = message
            };

            var content = new StringContent(JsonConvert.SerializeObject(payload), Encoding.UTF8, "application/json");
            var response = await _httpClient.PostAsync(postUrl, content);

            if (response.IsSuccessStatusCode)
            {
                Console.WriteLine("✅ 訊息發送成功！");
                return true;
            }
            else
            {
                Console.WriteLine($"❌ 發送失敗: {response.StatusCode}, {await response.Content.ReadAsStringAsync()}");
                return false;
            }
        }
    }
}
