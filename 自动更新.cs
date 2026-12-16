using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Reflection;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Authentication;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

// 不接受加载项传递的地址、文件名或散列。安装来源始终由更新助手独立确认。
static class WpsUpdater
{
    const string Repository = "https://github.com/demon8288/WPSTools";
    const string Latest = "https://api.github.com/repos/demon8288/WPSTools/releases/latest";
    const int MaxBytes = 32 * 1024 * 1024;
    const string Gate = @"Local\ChageWpsToolboxUpdate";
    static readonly Regex Number = new Regex(@"\A(0|[1-9][0-9]{0,4})\.(0|[1-9][0-9]{0,4})\.(0|[1-9][0-9]{0,4})\z");

    [DataContract]
    internal sealed class Asset
    {
        [DataMember] public string name;
        [DataMember] public string state;
        [DataMember] public string browser_download_url;
        [DataMember] public string digest;
        [DataMember] public long size;
    }

    [DataContract]
    sealed class Release
    {
        [DataMember(IsRequired = true)] public string tag_name { get; set; }
        [DataMember(IsRequired = true)] public bool draft { get; set; }
        [DataMember(IsRequired = true)] public bool prerelease { get; set; }
        [DataMember(IsRequired = true)] public string html_url { get; set; }
        [DataMember(IsRequired = true)] public Asset[] assets { get; set; }
    }

    internal static bool IsNewer(string target, string current)
    {
        return Number.IsMatch(target ?? "") && Number.IsMatch(current ?? "") &&
            new Version(target) > new Version(current);
    }

    static void CheckAsset(Asset asset, string version, bool page)
    {
        string name = "WPSTools-v" + version + ".exe";
        if (!Number.IsMatch(version) || asset == null || asset.name != name || asset.state != "uploaded" ||
            asset.browser_download_url != Repository + "/releases/download/v" + version + "/" + name ||
            (!page && (asset.size <= 0 || asset.size > MaxBytes)) ||
            !Regex.IsMatch(asset.digest ?? "", @"\Asha256:[a-fA-F0-9]{64}\z"))
            throw new InvalidDataException("asset");
    }

    internal static Asset SelectAsset(byte[] json, string version)
    {
        Release release;
        using (var data = new MemoryStream(json))
            release = (Release)new DataContractJsonSerializer(typeof(Release)).ReadObject(data);
        string tag = "v" + version;
        if (release == null || release.draft || release.prerelease || release.tag_name != tag ||
            release.html_url != Repository + "/releases/tag/" + tag || release.assets == null)
            throw new InvalidDataException("release");
        var matches = release.assets.Where(a => a != null && a.name == "WPSTools-" + tag + ".exe").ToArray();
        if (matches.Length != 1) throw new InvalidDataException("asset");
        CheckAsset(matches[0], version, false);
        return matches[0];
    }

    // API 限流时只读 GitHub 自己的最新版本跳转和对应附件的摘要。
    internal static Asset FromPage(string html, string version)
    {
        string name = "WPSTools-v" + version + ".exe";
        string path = "/demon8288/WPSTools/releases/download/v" + version + "/" + name;
        if (html.Length > 2 * 1024 * 1024) throw new InvalidDataException("asset");
        foreach (Match row in Regex.Matches(html, @"<li\b[^>]*>(.*?)</li>", RegexOptions.Singleline))
        {
            if (!Regex.IsMatch(row.Value, "<a\\b[^>]*\\shref=\"" + Regex.Escape(path) + "\"")) continue;
            foreach (Match item in Regex.Matches(row.Value, @"<clipboard-copy\b[^>]*>"))
            {
                if (!item.Value.Contains("aria-label=\"Copy to clipboard digest for " + name + "\"")) continue;
                var hash = Regex.Match(item.Value, "\\svalue=\"(sha256:[a-fA-F0-9]{64})\"");
                if (!hash.Success) continue;
                var asset = new Asset { name = name, state = "uploaded", digest = hash.Groups[1].Value,
                    size = -1, browser_download_url = "https://github.com" + path };
                CheckAsset(asset, version, true);
                return asset;
            }
        }
        throw new InvalidDataException("asset");
    }

    static Asset LatestAsset(HttpClient client, string version)
    {
        using (var metadata = client.GetAsync(Latest).GetAwaiter().GetResult())
        {
            if ((int)metadata.StatusCode != 403 && (int)metadata.StatusCode != 429)
            {
                metadata.EnsureSuccessStatusCode();
                return SelectAsset(metadata.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult(), version);
            }
        }
        using (var head = new HttpRequestMessage(HttpMethod.Head, Repository + "/releases/latest"))
        using (var latest = client.SendAsync(head).GetAwaiter().GetResult())
        {
            if ((int)latest.StatusCode / 100 != 3 || latest.Headers.Location == null ||
                new Uri(new Uri(Repository), latest.Headers.Location).AbsoluteUri != Repository + "/releases/tag/v" + version)
                throw new InvalidDataException("release");
        }
        return FromPage(client.GetStringAsync(Repository + "/releases/expanded_assets/v" + version)
            .GetAwaiter().GetResult(), version);
    }

    internal static bool Allowed(Uri uri)
    {
        return uri != null && uri.IsAbsoluteUri && uri.Scheme == Uri.UriSchemeHttps && uri.IsDefaultPort &&
            uri.UserInfo.Length == 0 && (uri.Host == "github.com" || uri.Host == "release-assets.githubusercontent.com" ||
            uri.Host == "objects.githubusercontent.com");
    }

    internal static byte[] Fetch(string version, out Asset asset)
    {
        if (!Number.IsMatch(version)) throw new InvalidDataException("release");
        var handler = new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false, SslProtocols = SslProtocols.Tls12 };
        using (var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(60), MaxResponseContentBufferSize = MaxBytes })
        {
            client.DefaultRequestHeaders.UserAgent.ParseAdd("ChageWpsToolbox/" + Setup.CurrentVersion);
            client.DefaultRequestHeaders.AcceptLanguage.ParseAdd("en");
            client.DefaultRequestHeaders.CacheControl = new System.Net.Http.Headers.CacheControlHeaderValue { NoCache = true };
            asset = LatestAsset(client, version);
            var url = new Uri(asset.browser_download_url);
            for (int i = 0; i <= 5 && Allowed(url); i++)
            {
                using (var response = client.GetAsync(url).GetAwaiter().GetResult())
                {
                    int status = (int)response.StatusCode;
                    if (status == 301 || status == 302 || status == 303 || status == 307 || status == 308)
                    {
                        if (response.Headers.Location == null) break;
                        url = new Uri(url, response.Headers.Location);
                        continue;
                    }
                    if (status != 200) throw new HttpRequestException();
                    return response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
                }
            }
        }
        throw new InvalidDataException("asset");
    }

    internal static void Verify(Stream stream, Asset asset)
    {
        using (var sha = SHA256.Create())
        {
            if (stream.Length == 0 || stream.Length > MaxBytes || (asset.size != -1 && stream.Length != asset.size) ||
                !String.Equals("sha256:" + BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", ""),
                    asset.digest, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("hash");
        }
    }

    internal static void VerifyIdentity(string path, string version)
    {
        var info = AssemblyName.GetAssemblyName(path);
        if (info.Name != "查哥工具箱 WPS版安装程序" || info.Version.ToString() != version + ".0" ||
            FileVersionInfo.GetVersionInfo(path).FileVersion != version + ".0")
            throw new InvalidDataException("identity");
    }

    // 独立于 WPS 进程。等待期间写入心跳，避免关机中断后误报仍有任务。
    static void Report(string version, string phase)
    {
        var path = Path.Combine(Setup.UpdateData, "update.txt");
        string stamp = ((DateTime.UtcNow.Ticks - 621355968000000000L) / TimeSpan.TicksPerMillisecond).ToString();
        for (int attempt = 0; ; attempt++)
        {
            try
            {
                File.WriteAllText(path, version + "|" + phase + "|" + stamp, new UTF8Encoding(false));
                return;
            }
            catch (IOException)
            {
                if (attempt >= 2) throw;
                Thread.Sleep(100);
            }
        }
    }

    internal static void WaitForExit(Func<bool> running, Action pause, Action pulse)
    {
        int idle = 0;
        for (int i = 0; idle < 2; i++)
        {
            if (i % 10 == 0) pulse();
            idle = running() ? 0 : idle + 1;
            if (idle < 2) pause();
        }
    }

    static void DownloadAndInstall(string version)
    {
        Report(version, "downloading");
        Asset asset;
        byte[] package = Fetch(version, out asset);
        using (var data = new MemoryStream(package)) Verify(data, asset);

        var directory = Path.Combine(Path.GetTempPath(), "ChageWpsUpdates", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        var path = Path.Combine(directory, asset.name);
        using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            output.Write(package, 0, package.Length);
        // 校验落盘文件后保持只读锁，直到安装进程退出。
        using (var locked = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            Verify(locked, asset);
            VerifyIdentity(path, version);
            WaitForExit(Setup.WpsOpen, () => Thread.Sleep(1000), () => Report(version, "waiting"));
            if (!Setup.IsCurrentInstall()) throw new InvalidDataException("changed");
            Report(version, "installing");
            using (var setup = Process.Start(new ProcessStartInfo(path, "--update-from " + Setup.CurrentVersion) {
                UseShellExecute = false, WorkingDirectory = directory
            }))
            {
                if (setup == null) throw new InvalidDataException("install");
                setup.WaitForExit();
                if (setup.ExitCode != 0) throw new InvalidDataException(setup.ExitCode == 3 ? "changed" : "install");
            }
        }
        Report(version, "done");
    }

    internal static int Run(string version)
    {
        if (!IsNewer(version, Setup.CurrentVersion)) return 2;
        try
        {
            bool first;
            using (var gate = new Mutex(false, Gate, out first))
            {
                if (!first) return 0;
                if (!Setup.IsCurrentInstall()) return 3;
                try
                {
                    DownloadAndInstall(version);
                    return 0;
                }
                catch (Exception error)
                {
                    string reason = error is InvalidDataException ? error.Message :
                        error is HttpRequestException || error is OperationCanceledException ? "network" :
                        error is SerializationException ? "asset" : "failed";
                    Report(version, reason);
                    return 1;
                }
            }
        }
        catch (Exception) { return 1; }
    }
}
