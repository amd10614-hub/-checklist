using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;

// 內建 Checklist 母版 (編譯時以 -resource 嵌入 templates/ 內的三份母版)
//   SG：Checklist_master.xlsx      (MTF FA - TI Special Gas Hook up Checklist)
//   BG：Checklist_master_BG.xlsx   (MTF FA - TI Bulk Gas Hook up Checklist)
//   NG：Checklist_master_NG.xlsx   (MTF FA - TI Natural Gas Hook up Checklist)
static class Master
{
    public static readonly string[] Kinds = { "SG", "BG", "NG" };
    static string ResName(string kind) { return kind == "BG" ? "Checklist_master_BG.xlsx" : kind == "NG" ? "Checklist_master_NG.xlsx" : "Checklist_master.xlsx"; }
    public static string DisplayName(string kind) { return kind == "BG" ? "Checklist母版_BG.xlsx" : kind == "NG" ? "Checklist母版_NG.xlsx" : "Checklist母版.xlsx"; }

    public static bool Available(string kind) { return Assembly.GetExecutingAssembly().GetManifestResourceInfo(ResName(kind)) != null; }

    // 解出到 %LOCALAPPDATA%\ChecklistFiller\ (程式版本不同就重新解出)
    public static string Extract(string kind)
    {
        var asm = Assembly.GetExecutingAssembly();
        using (var s = asm.GetManifestResourceStream(ResName(kind)))
        {
            if (s == null) return null;
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ChecklistFiller");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, DisplayName(kind));
            var stamp = asm.GetName().Version.ToString();
            string stampFile = path + ".ver";
            bool fresh = File.Exists(path) && new FileInfo(path).Length == s.Length && File.Exists(stampFile) && File.ReadAllText(stampFile) == stamp;
            if (!fresh)
            {
                if (File.Exists(path)) File.SetAttributes(path, FileAttributes.Normal);
                using (var f = File.Create(path)) s.CopyTo(f);
                File.WriteAllText(stampFile, stamp);
            }
            File.SetAttributes(path, FileAttributes.ReadOnly);   // 母版唯讀，避免被改到
            return path;
        }
    }
    // 內建母版的識別碼 (內容 MD5)，用來判斷母版有沒有換過
    static readonly Dictionary<string, string> sigs = new Dictionary<string, string>();
    public static string Signature(string kind)
    {
        string v; if (sigs.TryGetValue(kind, out v)) return v;
        using (var st = Assembly.GetExecutingAssembly().GetManifestResourceStream(ResName(kind)))
        {
            if (st == null) return sigs[kind] = "";
            using (var md5 = System.Security.Cryptography.MD5.Create()) return sigs[kind] = BitConverter.ToString(md5.ComputeHash(st)).Replace("-", "");
        }
    }

    public static bool IsMaster(string path)
    {
        if (string.IsNullOrEmpty(path)) return false;
        string n = Path.GetFileName(path);
        return n.StartsWith("Checklist母版", StringComparison.OrdinalIgnoreCase) && path.IndexOf("ChecklistFiller", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    // 讀範本 Title 頁 A4，判斷是 SG / BG / NG 表單
    public static string KindOfFile(string path)
    {
        try
        {
            var x = new XlsxReader(path);
            string title = null; if (!x.SheetNames.Contains("Title")) return "SG";
            foreach (var r in x.Rows("Title")) { string v; if (r.Key == 4 && r.Value.TryGetValue(0, out v)) { title = v; break; } if (r.Key > 4) break; }
            return Layout.KindOfTitle(title);
        }
        catch { return "SG"; }
    }
}
