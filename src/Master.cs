using System;
using System.IO;
using System.Reflection;

// 內建 Checklist 母版 (編譯時以 -resource 嵌入 templates/Checklist_master.xlsx)
static class Master
{
    const string ResName = "Checklist_master.xlsx";
    public const string DisplayName = "Checklist母版.xlsx";

    public static bool Available { get { return Assembly.GetExecutingAssembly().GetManifestResourceInfo(ResName) != null; } }

    // 解出到 %LOCALAPPDATA%\ChecklistFiller\Checklist母版.xlsx (每次啟動檢查大小，母版更新時會覆蓋)
    public static string Extract()
    {
        var asm = Assembly.GetExecutingAssembly();
        using (var s = asm.GetManifestResourceStream(ResName))
        {
            if (s == null) return null;
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ChecklistFiller");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, DisplayName);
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
    static string sig;
    public static string Signature()
    {
        if (sig != null) return sig;
        using (var st = Assembly.GetExecutingAssembly().GetManifestResourceStream(ResName))
        {
            if (st == null) return sig = "";
            using (var md5 = System.Security.Cryptography.MD5.Create()) sig = BitConverter.ToString(md5.ComputeHash(st)).Replace("-", "");
        }
        return sig;
    }

    public static bool IsMaster(string path)
    {
        if (string.IsNullOrEmpty(path)) return false;
        return string.Equals(Path.GetFileName(path), DisplayName, StringComparison.OrdinalIgnoreCase)
            && path.IndexOf("ChecklistFiller", StringComparison.OrdinalIgnoreCase) >= 0;
    }
}
