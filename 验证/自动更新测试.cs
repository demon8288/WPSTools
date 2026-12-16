using System;
using System.IO;
using System.Reflection;
using System.Text;

static class VerifyUpdates
{
    const string Repo = "https://github.com/demon8288/WPSTools/releases/";
    const string Hash = "sha256:ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad";

    static void Expect(bool ok, string description)
    {
        if (!ok) throw new Exception(description);
    }

    static void Reject(Action test, string reason)
    {
        try { test(); }
        catch (InvalidDataException error) { if (error.Message == reason) return; throw; }
        throw new Exception("Expected rejection: " + reason);
    }

    static WpsUpdater.Asset Select(string json)
    {
        return WpsUpdater.SelectAsset(Encoding.UTF8.GetBytes(json), "1.7.1");
    }

    static void Offline(string package)
    {
        Expect(WpsUpdater.IsNewer("1.10.0", "1.9.0"), "numeric comparison");
        foreach (string invalid in new[] { "1.7.0", "1.6.1", "1.7.0.1", "1.07.2", "1.8.1\n", "1.7.1-beta", "../9.9.9" })
            Expect(!WpsUpdater.IsNewer(invalid, "1.7.0"), "invalid or older version " + invalid);
        Expect(WpsUpdater.Allowed(new Uri("https://release-assets.githubusercontent.com/a")), "asset host");
        foreach (string bad in new[] { "http://github.com/", "https://github.com.evil.invalid/", "https://x@github.com/", "https://github.com:4433/" })
            Expect(!WpsUpdater.Allowed(new Uri(bad)), "redirect " + bad);

        string file = "WPSTools-v1.7.1.exe";
        string path = "download/v1.7.1/" + file;
        string asset = "{\"name\":\"" + file + "\",\"state\":\"uploaded\",\"size\":3,\"digest\":\"" + Hash +
            "\",\"browser_download_url\":\"" + Repo + path + "\"}";
        string json = "{\"tag_name\":\"v1.7.1\",\"draft\":false,\"prerelease\":false,\"html_url\":\"" +
            Repo + "tag/v1.7.1\",\"assets\":[" + asset + "]}";
        var chosen = Select(json);
        Reject(() => Select(json.Replace("tag/v1.7.1", "tag/v1.7.2")), "release");
        Reject(() => Select(json.Replace("\"draft\":false", "\"draft\":true")), "release");
        Reject(() => Select(json.Replace("\"prerelease\":false", "\"prerelease\":true")), "release");
        foreach (var bad in new[] { json.Replace(asset, asset + "," + asset), json.Replace(file, "ExcelTools-v1.7.1.exe"),
            json.Replace("uploaded", "new"), json.Replace("download/v", "download/X"), json.Replace(Hash, ""),
            json.Replace("\"size\":3", "\"size\":99999999") })
            Reject(() => Select(bad), "asset");

        string row = "<li><a href=\"/demon8288/WPSTools/releases/" + path + "\"></a><clipboard-copy " +
            "aria-label=\"Copy to clipboard digest for " + file + "\" value=\"" + Hash + "\"></clipboard-copy></li>";
        Expect(WpsUpdater.FromPage(row, "1.7.1").digest == Hash, "GitHub HTML fallback");
        Reject(() => WpsUpdater.FromPage(row.Replace("for WPSTools", "for Other"), "1.7.1"), "asset");
        Reject(() => WpsUpdater.FromPage(row.Replace("</a>", "</a></li><li>"), "1.7.1"), "asset");
        WpsUpdater.Verify(new MemoryStream(Encoding.UTF8.GetBytes("abc")), chosen);
        Reject(() => WpsUpdater.Verify(new MemoryStream(Encoding.UTF8.GetBytes("abd")), chosen), "hash");
        Reject(() => WpsUpdater.Verify(new MemoryStream(Encoding.UTF8.GetBytes("ab")), chosen), "hash");
        WpsUpdater.VerifyIdentity(package, Setup.CurrentVersion);
        Reject(() => WpsUpdater.VerifyIdentity(package, "0.0.0"), "identity");
        Reject(() => WpsUpdater.VerifyIdentity(Assembly.GetExecutingAssembly().Location, Setup.CurrentVersion), "identity");
        var windows = new[] { true, false, true, false, false };
        int index = 0, sleeps = 0, heartbeat = 0;
        WpsUpdater.WaitForExit(() => windows[index++], () => sleeps++, () => heartbeat++);
        Expect(index == windows.Length && sleeps == 4 && heartbeat == 1, "wait until two consecutive idle samples");
        Console.WriteLine("PASS offline: release, source, digest, identity, version and exit checks");
    }

    static int Main(string[] args)
    {
        try
        {
            Offline(args[0]);
            if (args.Length == 3)
            {
                WpsUpdater.Asset asset;
                byte[] bytes = WpsUpdater.Fetch(args[1], out asset);
                WpsUpdater.Verify(new MemoryStream(bytes), asset);
                using (var file = new FileStream(args[2], FileMode.CreateNew, FileAccess.Write))
                    file.Write(bytes, 0, bytes.Length);
                WpsUpdater.VerifyIdentity(args[2], args[1]);
                Console.WriteLine("PASS live: {0} {1} bytes {2}. Not executed.", asset.name, bytes.Length, asset.digest);
            }
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
