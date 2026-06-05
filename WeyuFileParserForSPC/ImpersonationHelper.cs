using System;
using System.Runtime.InteropServices;
using System.Security.Principal;


namespace WeyuSPCService
{
    /// <summary>
    /// 提供模擬使用者身份的輔助方法。
    /// </summary>
    public static class ImpersonationHelper
    {
        /// <summary>
        /// 使用 advapi32.dll 的 LogonUser 函式進行使用者登入。
        /// </summary>
        /// <param name="lpszUsername">使用者名稱。</param>
        /// <param name="lpszDomain">使用者所屬的網域。</param>
        /// <param name="lpszPassword">使用者密碼。</param>
        /// <param name="dwLogonType">登入類型。</param>
        /// <param name="dwLogonProvider">登入提供者。</param>
        /// <param name="phToken">返回的使用者權杖。</param>
        /// <returns>如果登入成功，返回 true；否則返回 false。</returns>
        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern bool LogonUser(string lpszUsername, string lpszDomain, string lpszPassword,
            int dwLogonType, int dwLogonProvider, out IntPtr phToken);

        /// <summary>
        /// 模擬指定的網域使用者身份。
        /// </summary>
        /// <param name="domainUser">網域使用者名稱，格式為 "網域名稱\使用者名稱"。</param>
        /// <param name="password">使用者密碼。</param>
        /// <returns>返回一個 <see cref="WindowsImpersonationContext"/> 物件，用於管理模擬上下文。</returns>
        /// <exception cref="UnauthorizedAccessException">當登入失敗時拋出此例外。</exception>
        public static WindowsImpersonationContext Impersonate(string domainUser, string password)
        {
            string[] parts = domainUser.Split('\\');
            string domain = parts.Length > 1 ? parts[0] : ".";
            string username = parts.Length > 1 ? parts[1] : parts[0];

            if (!LogonUser(username, domain, password, 2, 0, out IntPtr token))
            {
                throw new UnauthorizedAccessException("LogonUser failed: " + Marshal.GetLastWin32Error());
            }

            var identity = new WindowsIdentity(token);
            return identity.Impersonate();
        }
    }

}
