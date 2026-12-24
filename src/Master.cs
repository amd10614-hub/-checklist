using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;

// 內建 Checklist 母版：templates/*.xlsx 由 tools/pack_templates.py 打包成 templates.pack (相同圖片只存一份)，編譯時嵌入
//   SG：SG_V2 (10/21 前)、SG_V3 (10/21 起)               MTF FA - TI Special Gas Hook up Checklist
//   BG：BG_V1 (7/23 前)、BG_V2 (7/23 起)                 MTF FA - TI Bulk Gas Hook up Checklist
//   NG：NG_V1 (7/23 前)、NG_V2 (7/23 起)                 MTF FA - TI Natural Gas Hook up Checklist
//   BA：BA_V2 (目前只有 V2，7/23 前也先用 V2)             MTF FA - TI Breathe Air Hook up Checklist
// 版本依 PRE HOOK UP 日期 (= 申請日期) 決定
static class Master
{
    public static readonly string[] Kinds = { "SG", "BG", "NG", "BA" };
    const string PackName = "templates.pack";

    // 版本切換日 (PRE HOOK UP 當天或之後用新版)
    static readonly DateTime BgV1 = new DateTime(2026, 6, 8), BgV2 = new DateTime(2026, 7, 23), SgV3 = new DateTime(2026, 10, 21);

    // 依類型與 PRE HOOK UP 日期選母版代號；沒有日期就用最新版
    public static string KeyFor(string kind, DateTime? preHookUp)
    {
        var d = preHookUp ?? DateTime.MaxValue;
        string key;
        if (kind == "SG") key = d >= SgV3 ? "SG_V3" : "SG_V2";
        else key = kind + (d >= BgV2 ? "_V2" : "_V1");
        if (!Keys().Contains(key))   // 沒有這個版本 (例 BA_V1) → 用同類型最新的
            key = Keys().Where(k => k.StartsWith(kind + "_")).OrderBy(k => k).LastOrDefault() ?? key;
        return key;
    }
    public static string VersionOf(string key) { int i = key.LastIndexOf('_'); return i >= 0 ? key.Substring(i + 1) : ""; }
    public static string DisplayName(string key) { return "Checklist母版_" + key + ".xlsx"; }

    static List<string[]> manifest;
    static List<string[]> Manifest()
    {
        if (manifest != null) return manifest;
        manifest = new List<string[]>();
        using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(PackName))
        {
            if (s == null) return manifest;
            using (var z = new ZipArchive(s, ZipArchiveMode.Read))
            using (var r = new StreamReader(z.GetEntry("manifest.txt").Open()))
            {
                string line;
                while ((line = r.ReadLine()) != null) { var p = line.Split('\t'); if (p.Length == 3) manifest.Add(p); }
            }
        }
        return manifest;
    }
    public static List<string> Keys() { return Manifest().Select(m => m[0]).Distinct().ToList(); }
    public static bool Available(string kind) { return Keys().Any(k => k.StartsWith(kind + "_")); }

    // 內建母版的識別碼 (pack 內容 MD5)，用來判斷母版有沒有換過
    static string sig;
    public static string Signature()
    {
        if (sig != null) return sig;
        using (var st = Assembly.GetExecutingAssembly().GetManifestResourceStream(PackName))
        {
            if (st == null) return sig = "";
            using (var md5 = System.Security.Cryptography.MD5.Create()) return sig = BitConverter.ToString(md5.ComputeHash(st)).Replace("-", "");
        }
    }

    // 解出到 %LOCALAPPDATA%\ChecklistFiller\Checklist母版_XX_Vn.xlsx (pack 換了就重新解出)
    public static string Extract(string key)
    {
        var entries = Manifest().Where(m => m[0] == key).ToList();
        if (entries.Count == 0) return null;
        string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ChecklistFiller");
        Directory.CreateDirectory(dir);
        string path = Path.Combine(dir, DisplayName(key)), stampFile = path + ".ver";
        if (File.Exists(path) && File.Exists(stampFile) && File.ReadAllText(stampFile) == Signature()) return path;
        if (File.Exists(path)) File.SetAttributes(path, FileAttributes.Normal);
        string tmp = path + ".tmp";
        using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(PackName))
        using (var pack = new ZipArchive(s, ZipArchiveMode.Read))
        using (var fs = File.Create(tmp))
        using (var outZip = new ZipArchive(fs, ZipArchiveMode.Create))
        {
            foreach (var e in entries)
            {
                var src = pack.GetEntry("blobs/" + e[2]);
                var dst = outZip.CreateEntry(e[1], CompressionLevel.Optimal);
                using (var a = src.Open()) using (var b = dst.Open()) a.CopyTo(b);
            }
        }
        if (File.Exists(path)) File.Delete(path);
        File.Move(tmp, path);
        File.WriteAllText(stampFile, Signature());
        File.SetAttributes(path, FileAttributes.ReadOnly);   // 母版唯讀，避免被改到
        return path;
    }

    public static bool IsMaster(string path)
    {
        if (string.IsNullOrEmpty(path)) return false;
        return Path.GetFileName(path).StartsWith("Checklist母版", StringComparison.OrdinalIgnoreCase) && path.IndexOf("ChecklistFiller", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    // 讀範本 Title 頁：A4 判斷 SG / BG / NG / BA，B9 是版本
    public static string KindOfFile(string path) { string v; return KindOfFile(path, out v); }
    public static string KindOfFile(string path, out string version)
    {
        version = "";
        try
        {
            var x = new XlsxReader(path);
            if (!x.SheetNames.Contains("Title")) return "SG";
            string title = null;
            foreach (var r in x.Rows("Title"))
            {
                string v;
                if (r.Key == 4 && r.Value.TryGetValue(0, out v)) title = v;
                if (r.Key == 9 && r.Value.TryGetValue(1, out v)) version = "V" + v.Trim();
                if (r.Key > 9) break;
            }
            return Layout.KindOfTitle(title);
        }
        catch { return "SG"; }
    }
}
