using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using System.Xml;

[assembly: AssemblyVersion("1.7.0.0")]
[assembly: AssemblyTitle("查哥工具箱 WPS版")]

static class Setup
{
    const string Title = "查哥工具箱 WPS版";
    const string Id = "ChageWpsToolbox";
    internal const string UpdateHelper = "ChageWpsUpdate.exe";
    internal static readonly string Profile = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "kingsoft", "wps", "jsaddons");
    internal static readonly string UpdateData = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), Id);
    internal static readonly string CurrentVersion = Assembly.GetExecutingAssembly().GetName().Version.ToString(3);

    [STAThread]
    static int Main(string[] args)
    {
        if (args.Length == 2 && args[0] == "--download-update") return WpsUpdater.Run(args[1]);
        bool upgrade = args.Length == 2 && args[0] == "--update-from";
        bool quiet = upgrade || (args.Length == 1 && (args[0] == "--install" || args[0] == "--uninstall"));
        if (!quiet && (args.Length != 0 || String.Equals(Path.GetFileName(Assembly.GetExecutingAssembly().Location),
                UpdateHelper, StringComparison.OrdinalIgnoreCase))) return 2;
        try
        {
            string config = Path.Combine(Profile, "publish.xml");
            using (var mutex = new Mutex(false, @"Local\ChageWpsToolboxSetup"))
            {
                if (!mutex.WaitOne(0))
                    throw new InvalidOperationException("安装程序已打开。");
                try
                {
                    var settings = ReadSettings(config);
                    // 下载期间用户可能已手工升级或卸载，不能用排队的旧任务覆盖。
                    if (upgrade && (!IsInstalled(settings, args[1]) ||
                            !WpsUpdater.IsNewer(CurrentVersion, args[1]))) return 3;
                    bool installed = OwnEntries(settings).Any();
                    bool uninstall = quiet && args[0] == "--uninstall";
                    if (!quiet)
                    {
                        string question = installed
                            ? "已登记查哥工具箱 WPS版。\n\n点“是”安装或更新，点“否”移除功能区入口。"
                            : "是否为当前 Windows 用户安装查哥工具箱 WPS版？";
                        var answer = MessageBox.Show(question, Title,
                            installed ? MessageBoxButtons.YesNoCancel : MessageBoxButtons.OKCancel,
                            MessageBoxIcon.Question);
                        if (answer == DialogResult.Cancel) return 0;
                        uninstall = answer == DialogResult.No;
                    }
                    EnsureWpsClosed();
                    if (!uninstall)
                    {
                        Directory.CreateDirectory(UpdateData);
                        InstallFiles(Profile, settings);
                    }
                    else foreach (var entry in OwnEntries(settings)) entry.ParentNode.RemoveChild(entry);
                    if (upgrade) EnsureWpsClosed();
                    if (!uninstall || installed) WriteSettings(settings, config);
                    if (!quiet)
                        MessageBox.Show(uninstall ? "已移除工具箱入口。"
                            : "安装完成。重新打开 WPS 表格，在功能区选择“查哥工具箱”。",
                            Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return 0;
                }
                finally { mutex.ReleaseMutex(); }
            }
        }
        catch (Exception error)
        {
            if (quiet) Console.Error.WriteLine(error.Message);
            else MessageBox.Show(error.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return 1;
        }
    }

    static void EnsureWpsClosed()
    {
        if (WpsOpen()) throw new InvalidOperationException("请先保存并关闭 WPS Office 窗口，再运行安装程序。");
    }

    internal static bool WpsOpen()
    {
        int sessionId;
        using (var self = Process.GetCurrentProcess()) sessionId = self.SessionId;
        foreach (var name in new[] { "wps", "et", "wpp" })
        {
            bool found = false;
            foreach (var process in Process.GetProcessesByName(name))
            using (process)
            {
                try
                {
                    if (process.SessionId == sessionId && process.MainWindowHandle != IntPtr.Zero)
                        found = true;
                }
                catch (InvalidOperationException) { /* 枚举期间进程刚好退出。 */ }
            }
            if (found) return true;
        }
        return false;
    }

    internal static bool IsCurrentInstall()
    {
        return IsInstalled(ReadSettings(Path.Combine(Profile, "publish.xml")), CurrentVersion);
    }

    static bool IsInstalled(XmlDocument settings, string version)
    {
        var entries = OwnEntries(settings);
        if (entries.Length != 1 || entries[0].Name != "jsplugin") return false;
        var entry = (XmlElement)entries[0];
        return entry.GetAttribute("type") == "et" && entry.GetAttribute("version") == version &&
            entry.GetAttribute("url") == Id + "_" + version &&
            (entry.GetAttribute("enable") == "true" || entry.GetAttribute("enable") == "enable_dev");
    }

    static XmlDocument ReadSettings(string path)
    {
        var doc = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
        if (File.Exists(path)) doc.Load(path);
        else doc.LoadXml("<jsplugins/>");
        if (doc.DocumentElement.Name != "jsplugins")
            throw new InvalidOperationException("WPS 的加载项登记文件格式有误。");
        return doc;
    }

    static XmlNode[] OwnEntries(XmlDocument doc)
    {
        return doc.DocumentElement.ChildNodes.Cast<XmlNode>().Where(node =>
            (node.Name == "jsplugin" || node.Name == "jspluginonline") &&
            node.Attributes["name"] != null &&
            string.Equals(node.Attributes["name"].Value, Id, StringComparison.OrdinalIgnoreCase)).ToArray();
    }

    static void InstallFiles(string profile, XmlDocument settings)
    {
        Directory.CreateDirectory(profile);
        string version = CurrentVersion;
        using (var zip = Assembly.GetExecutingAssembly().GetManifestResourceStream("ChageWpsToolbox.zip"))
        {
            string folder = Id + "_" + version;
            string output = Path.Combine(profile, folder);
            string stage = output + "_" + Guid.NewGuid().ToString("N");
            Directory.CreateDirectory(stage);
            using (var archive = new ZipArchive(zip, ZipArchiveMode.Read))
                archive.ExtractToDirectory(stage);
            if (!File.Exists(Path.Combine(stage, "ribbon.xml")))
                throw new InvalidOperationException("安装包缺少功能区配置。");
            // 同一版本的安装程序兼任更新助手。随版本存放，升级时不覆盖正在运行的程序。
            File.Copy(Assembly.GetExecutingAssembly().Location, Path.Combine(stage, UpdateHelper));
            string backup = null;
            if (Directory.Exists(output))
            {
                backup = output + ".backup-" + Guid.NewGuid().ToString("N");
                Directory.Move(output, backup);
            }
            try { Directory.Move(stage, output); }
            catch
            {
                if (backup != null && !Directory.Exists(output)) Directory.Move(backup, output);
                throw;
            }
            foreach (var previous in OwnEntries(settings)) previous.ParentNode.RemoveChild(previous);
            var entry = settings.CreateElement("jsplugin");
            entry.SetAttribute("name", Id);
            entry.SetAttribute("type", "et");
            entry.SetAttribute("url", folder);
            entry.SetAttribute("version", version);
            entry.SetAttribute("enable", "true");
            entry.SetAttribute("install", "null");
            entry.SetAttribute("customDomain", "");
            settings.DocumentElement.AppendChild(entry);
        }
    }

    static void WriteSettings(XmlDocument settings, string path)
    {
        string temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        settings.Save(temporary);
        if (File.Exists(path)) File.Replace(temporary, path, null);
        else File.Move(temporary, path);
    }
}
