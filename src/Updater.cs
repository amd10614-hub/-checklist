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
    class StaleException : Exception { public StaleException(string m) : base(m) { } }

    // 下載逾時拉長到 10 分鐘 (exe 約 17 MB，公司網路/Proxy 較慢時預設 100 秒會失敗)
    class LongWebClient : WebClient
    {
        protected override WebRequest GetWebRequest(Uri address)
        {
            var r = base.GetWebRequest(address);
            if (r != null) r.Timeout = 10 * 60 * 1000;
            var h = r as HttpWebRequest; if (h != null) h.ReadWriteTimeout = 10 * 60 * 1000;
            return r;
        }
    }
    static WebClient Client()
    {
        try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; } catch { } // TLS 1.2
        var wc = new LongWebClient { Encoding = Encoding.UTF8 };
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
    // 暫存檔名每次都不同，舊的 .old 被鎖住 (防毒掃描、舊程式還沒關) 也不會卡住
    public static void Apply(Info info, Action<string> log)
    {
        string exe = Application.ExecutablePath;
        string dir = Path.GetDirectoryName(exe);
        string stamp = DateTime.Now.ToString("yyyyMMddHHmmss");
        string tmp = exe + "." + stamp + ".download", old = exe + "." + stamp + ".old";
        log("下載新版 v" + info.Version + " …");
        Exception last = null;
        for (int attempt = 1; attempt <= 3; attempt++)
        {
            try
            {
                using (var wc = Client()) wc.DownloadFile(ReleaseUrl + Uri.EscapeDataString(info.File) + "?t=" + DateTime.UtcNow.Ticks, tmp);
                var head = new byte[2];
                using (var fs = File.OpenRead(tmp)) fs.Read(head, 0, 2);
                if (new FileInfo(tmp).Length < 20000 || head[0] != 'M' || head[1] != 'Z') throw new Exception("下載的檔案不完整");
                // 確認下載到的真的是新版 (避免伺服器快取到舊檔而一直重複更新)
                Version got = null;
                try { got = System.Reflection.AssemblyName.GetAssemblyName(tmp).Version; } catch { }
                Version want; System.Version.TryParse(Norm(info.Version), out want);
                if (got != null && want != null && new Version(got.Major, got.Minor) < new Version(want.Major, want.Minor))
                { try { File.Delete(tmp); } catch { } throw new StaleException("伺服器上的檔案還是舊版 (v" + got.Major + "." + got.Minor + ")，可能是 GitHub 快取，請 5 分鐘後再試"); }
                last = null; break;
            }
            catch (StaleException) { throw; }
            catch (Exception ex) { last = ex; log("下載失敗 (第 " + attempt + " 次)：" + ex.Message); try { File.Delete(tmp); } catch { } Thread.Sleep(1500); }
        }
        if (last != null) throw new Exception("下載失敗：" + last.Message);
        try { File.Move(exe, old); }   // Windows 允許改名執行中的 exe
        catch (Exception ex)
        {
            // 資料夾沒有寫入權限等：新版另存在旁邊，請使用者自己換
            string side = Path.Combine(dir, Path.GetFileNameWithoutExtension(exe) + "_v" + info.Version + ".exe");
            try { if (File.Exists(side)) File.Delete(side); File.Move(tmp, side); } catch { }
            throw new Exception("無法替換目前的程式 (" + ex.Message + ")。\n新版已存成：" + side + "\n請關閉程式後用它取代舊檔。");
        }
        try { File.Move(tmp, exe); }
        catch { try { File.Move(old, exe); } catch { } throw; }
        Process.Start(new ProcessStartInfo(exe) { WorkingDirectory = dir, UseShellExecute = true });
        Application.Exit();
    }

    // 啟動時清掉上一版留下的 .old / .download (含舊版固定檔名的)
    public static void Cleanup()
    {
        string exe = Application.ExecutablePath;
        new Thread(() =>
        {
            for (int i = 0; i < 60; i++)
            {
                bool done = true;
                try
                {
                    string dir = Path.GetDirectoryName(exe), name = Path.GetFileName(exe);
                    foreach (var f in Directory.GetFiles(dir, name + ".*"))
                        if (f.EndsWith(".old", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".download", StringComparison.OrdinalIgnoreCase))
                            try { File.Delete(f); } catch { done = false; }
                }
                catch { }
                if (done) return; Thread.Sleep(1000);
            }
        }) { IsBackground = true }.Start();
    }
}
