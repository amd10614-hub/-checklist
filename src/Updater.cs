using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Text;
using System.Threading;
using System.Windows.Forms;

// ======================= 自動更新 =======================
// GitHub 上的 version.txt 格式：
//   第 1 行：最新版本號 (例 1.1)
//   第 2 行：release 資料夾內的 exe 檔名 (例 Checklist填表工具.exe)
//   第 3 行起：更新說明
static class Updater
{
    public const string BaseUrl = "https://raw.githubusercontent.com/amd10614-hub/-checklist/main/";
    public const string VersionUrl = BaseUrl + "version.txt";
    public const string ReleaseUrl = BaseUrl + "release/";

    public class Info { public string Version, File, Notes; }

    static WebClient Client()
    {
        try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; } catch { } // TLS 1.2
        var wc = new WebClient { Encoding = Encoding.UTF8 };
        wc.CachePolicy = new System.Net.Cache.RequestCachePolicy(System.Net.Cache.RequestCacheLevel.NoCacheNoStore);
        wc.Headers[HttpRequestHeader.CacheControl] = "no-cache";
        wc.Headers[HttpRequestHeader.UserAgent] = "ChecklistFiller/" + Program.Version;
        try { wc.Proxy = WebRequest.GetSystemWebProxy(); wc.Proxy.Credentials = CredentialCache.DefaultCredentials; } catch { }
        return wc;
    }

    public static Info Fetch()
    {
        using (var wc = Client())
        {
            string s = wc.DownloadString(VersionUrl + "?t=" + DateTime.UtcNow.Ticks);
            var lines = s.Replace("\r", "").Split('\n');
            var info = new Info { Version = lines[0].Trim(), File = lines.Length > 1 && lines[1].Trim() != "" ? lines[1].Trim() : "Checklist填表工具.exe" };
            var sb = new StringBuilder(); for (int i = 2; i < lines.Length; i++) sb.AppendLine(lines[i]);
            info.Notes = sb.ToString().Trim();
            return info;
        }
    }

    public static bool IsNewer(string remote, string local)
    {
        Version a, b;
        if (System.Version.TryParse(Norm(remote), out a) && System.Version.TryParse(Norm(local), out b)) return a > b;
        return false;
    }
    static string Norm(string v) { v = (v ?? "").Trim().TrimStart('v', 'V'); return v.Contains(".") ? v : v + ".0"; }

    // 下載新版 → 把執行中的 exe 改名為 .old → 新版放到原檔名 → 重新啟動
    public static void Apply(Info info, Action<string> log)
    {
        string exe = Application.ExecutablePath;
        string dir = Path.GetDirectoryName(exe);
        string tmp = exe + ".download", old = exe + ".old";
        log("下載新版 v" + info.Version + " …");
        using (var wc = Client()) wc.DownloadFile(ReleaseUrl + Uri.EscapeDataString(info.File) + "?t=" + DateTime.UtcNow.Ticks, tmp);
        var head = new byte[2];
        using (var fs = File.OpenRead(tmp)) fs.Read(head, 0, 2);
        if (new FileInfo(tmp).Length < 20000 || head[0] != 'M' || head[1] != 'Z') { File.Delete(tmp); throw new Exception("下載的檔案不正確"); }
        if (File.Exists(old)) { try { File.Delete(old); } catch { } }
        File.Move(exe, old);           // Windows 允許改名執行中的 exe
        try { File.Move(tmp, exe); }
        catch { File.Move(old, exe); throw; }
        Process.Start(new ProcessStartInfo(exe) { WorkingDirectory = dir, UseShellExecute = true });
        Application.Exit();
    }

    // 啟動時清掉上一版留下的 .old / .download
    public static void Cleanup()
    {
        string exe = Application.ExecutablePath;
        new Thread(() =>
        {
            for (int i = 0; i < 20; i++)
            {
                bool done = true;
                foreach (var f in new[] { exe + ".old", exe + ".download" })
                    if (File.Exists(f)) { try { File.Delete(f); } catch { done = false; } }
                if (done) return; Thread.Sleep(500);
            }
        }) { IsBackground = true }.Start();
    }
}
