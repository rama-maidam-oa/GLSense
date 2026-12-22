// OISR-23238: talks to the server's add-in installer endpoints.
//   Download: {LoginUrl}/web/secure/addon-download?addonKey=GLSENSE   (built by the server team, 22-Dec-2026)
//   Details:  {LoginUrl}/web/secure/addon-download/info?addonKey=GLSENSE
//             shortcut: the details endpoint is our proposal (spec "Server endpoints"); change InfoPath and
//             InstallerInfo when the server team confirms the real form.
using GLSense.Addin.Core.Helpers;
using GLSense.Addin.Core.Infrastructure;
using GLSense.Shared;
using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Authentication;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;

namespace GLSense.Addin.Core.Utilities.InstallerUpdate
{
    /// <summary>What the server says about the installer it publishes for one add-in.</summary>
    internal sealed class InstallerInfo
    {
        public string FileName { get; set; }
        public string Version { get; set; }
        public string ReleaseDate { get; set; }   // yyyy-MM-dd, same as <release_date> / InstallerRelease
        public long? Size { get; set; }
        public string Sha256 { get; set; }
        public bool? SelfInstall { get; set; }    // false: the server turns installing off (Download stays)

        public DateTime? ReleaseDateValue => InstallerRelease.Parse(ReleaseDate);

        public string SafeFileName
        {
            get
            {
                string name = Path.GetFileName(FileName ?? "");
                return name.EndsWith(".msi", StringComparison.OrdinalIgnoreCase) && name.IndexOfAny(Path.GetInvalidFileNameChars()) < 0
                    ? name : null;
            }
        }
    }

    internal static class InstallerUpdateClient
    {
        public const string GLSenseKey = "GLSENSE";
        public const string XLEdgeKey = "XLEDGE";
        private const string DownloadPath = "/web/secure/addon-download";
        private const string InfoPath = "/web/secure/addon-download/info";

        public static string DownloadUrl(string loginUrl, string addonKey) => Url(loginUrl, DownloadPath, addonKey);
        public static string InfoUrl(string loginUrl, string addonKey) => Url(loginUrl, InfoPath, addonKey);

        private static string Url(string loginUrl, string path, string addonKey) =>
            (loginUrl ?? "").TrimEnd('/') + path + "?addonKey=" + Uri.EscapeDataString(addonKey);

        private static HttpClient CreateClient(string loginToken, TimeSpan timeout)
        {
            // Same TLS / certificate / proxy setup as ApiHelper.
            var handler = new HttpClientHandler
            {
                SslProtocols = SslProtocols.Tls12 | SslProtocols.Tls13,
                ServerCertificateCustomValidationCallback = StrictCertificateValidator.Validate,
                UseProxy = false,
                AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate
            };
            var client = new HttpClient(handler) { Timeout = timeout };
            client.DefaultRequestHeaders.ExpectContinue = false;
            if (!string.IsNullOrEmpty(loginToken))
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", loginToken);
            return client;
        }

        /// <summary>The installer details, or null when none is published (404) or the call fails (logged).</summary>
        public static async Task<InstallerInfo> GetInfoAsync(string loginUrl, string loginToken, string addonKey, TimeSpan timeout, CancellationToken token)
        {
            string url = InfoUrl(loginUrl, addonKey);
            try
            {
                using (var client = CreateClient(loginToken, timeout))
                using (var response = await client.GetAsync(url, token).ConfigureAwait(false))
                {
                    if (response.StatusCode == HttpStatusCode.NotFound)
                    {
                        ServiceLocator.Logger?.LogDebug($"InstallerUpdateClient: no installer published for {addonKey} (404).");
                        return null;
                    }
                    if (!response.IsSuccessStatusCode)
                    {
                        ServiceLocator.Logger?.LogWarn($"InstallerUpdateClient: installer details for {addonKey}: HTTP {(int)response.StatusCode} {response.ReasonPhrase}.");
                        return null;
                    }
                    string json = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    var info = JsonSerializer.Deserialize<InstallerInfo>(json, JsonGlobals.Options);
                    if (info?.ReleaseDateValue == null)
                    {
                        ServiceLocator.Logger?.LogWarn($"InstallerUpdateClient: installer details for {addonKey} have no usable releaseDate: {json}");
                        return null;
                    }
                    return info;
                }
            }
            catch (OperationCanceledException) when (token.IsCancellationRequested) { throw; }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"InstallerUpdateClient: installer details for {addonKey} failed: {ex.GetType().Name}: {ex.GetBaseException().Message}");
                return null;
            }
        }

        /// <summary>
        /// Downloads the installer to <paramref name="targetPath"/> (via a .part file). Returns null on success,
        /// else a reason for the log / details text. A failed download leaves no file behind.
        /// </summary>
        public static async Task<string> DownloadAsync(string loginUrl, string loginToken, string addonKey, InstallerInfo info,
            string targetPath, Action<long, long> progress, CancellationToken token)
        {
            string url = DownloadUrl(loginUrl, addonKey);
            string part = targetPath + ".part";
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(targetPath));
                using (var client = CreateClient(loginToken, Timeout.InfiniteTimeSpan))
                using (var response = await client.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, token).ConfigureAwait(false))
                {
                    if (!response.IsSuccessStatusCode)
                        return $"HTTP {(int)response.StatusCode} {response.ReasonPhrase} from {url}";

                    long total = response.Content.Headers.ContentLength ?? info?.Size ?? 0;
                    using (Stream body = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                    using (var fs = new FileStream(part, FileMode.Create, FileAccess.Write, FileShare.None, 1 << 16, true))
                    {
                        var buffer = new byte[1 << 16];
                        long done = 0;
                        int read;
                        while ((read = await body.ReadAsync(buffer, 0, buffer.Length, token).ConfigureAwait(false)) > 0)
                        {
                            await fs.WriteAsync(buffer, 0, read, token).ConfigureAwait(false);
                            done += read;
                            progress?.Invoke(done, total);
                        }
                    }
                }
                if (File.Exists(targetPath)) File.Delete(targetPath);
                File.Move(part, targetPath);
                return null;
            }
            catch (OperationCanceledException) when (token.IsCancellationRequested) { TryDelete(part); throw; }
            catch (Exception ex)
            {
                TryDelete(part);
                return $"{ex.GetType().Name}: {ex.GetBaseException().Message} ({url})";
            }
        }

        private static void TryDelete(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); } catch { }
        }
    }
}
