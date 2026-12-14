using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;

// ======================= 刪除此列 (透過已開啟的 Excel) =======================
// 在 Excel 選取 Checklist 的資料列 → 「刪除此列」整列刪除並補回到第 26 列；「清除資料」恢復成母版空白內容
static class ExcelCom
{
    static object Get(object o, string name, params object[] args) { return o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, args); }
    static void Set(object o, string name, params object[] args) { o.GetType().InvokeMember(name, BindingFlags.SetProperty, null, o, args); }
    static object Call(object o, string name, params object[] args) { return o.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, o, args); }

    public class Target { public object App, Sheet; public string Book, SheetName; public int First, Last, DataFirst, DataLast; }

    // 抓目前 Excel 的選取範圍
    public static Target GetSelection()
    {
        object app;
        try { app = Marshal.GetActiveObject("Excel.Application"); }
        catch { throw new Exception("找不到已開啟的 Excel。\n請先用 Excel 開啟要修改的 Checklist，並選取要處理的列。"); }
        object book = Get(app, "ActiveWorkbook");
        if (book == null) throw new Exception("Excel 沒有開啟中的活頁簿");
        object sheet = Get(app, "ActiveSheet");
        string sname = Convert.ToString(Get(sheet, "Name"));
        if (sname.IndexOf("supervisor", StringComparison.OrdinalIgnoreCase) < 0)
            throw new Exception("目前的工作表是「" + sname + "」。\n請切換到「check list  for supervisor」工作表再選取要清除的列。");
        object sel = Get(app, "Selection");
        int row = Convert.ToInt32(Get(sel, "Row"));
        int cnt = Convert.ToInt32(Get(Get(sel, "Rows"), "Count"));
        // 資料列範圍：第 14 列到「填寫說明」前一列
        int last = 26;
        for (int r = 15; r < 400; r++)
        {
            string a = Convert.ToString(Get(Get(sheet, "Range", "A" + r), "Value2"));
            if (a != null && a.Contains("填寫說明")) { last = r - 1; break; }
        }
        var t = new Target { App = app, Sheet = sheet, SheetName = sname, Book = Convert.ToString(Get(book, "Name")), DataFirst = ChecklistWriter.FirstRow, DataLast = last };
        t.First = Math.Max(row, t.DataFirst); t.Last = Math.Min(row + cnt - 1, t.DataLast);
        if (t.First > t.Last) throw new Exception("選取的是第 " + row + (cnt > 1 ? "～" + (row + cnt - 1) : "") + " 列，不在氣體資料列內 (第 " + t.DataFirst + "～" + t.DataLast + " 列)。");
        return t;
    }

    public const int MinLastRow = 26;   // 母版表格到第 26 列

    // 刪除此列：整列刪除 (Excel 的「刪除列」)，下面的列自動往上移；
    // 刪完若表格最後一列少於第 26 列，複製最後一列插入在下面，並清成母版空白內容，補回到第 26 列
    public static int DeleteRows(Target t, Dictionary<int, string> blank, int lastCol)
    {
        int k = t.Last - t.First + 1;
        int dataRows = t.DataLast - t.DataFirst + 1;
        try { Set(t.App, "ScreenUpdating", false); } catch { }
        try
        {
            if (k >= dataRows)
            {
                // 全部選取：保留第一列 (清成空白)，其餘刪除
                if (t.Last > t.First) Call(Get(Get(t.Sheet, "Range", (t.First + 1) + ":" + t.Last), "EntireRow"), "Delete", -4162);
                ClearRange(t, t.First, t.First, blank, lastCol);
            }
            else Call(Get(Get(t.Sheet, "Range", t.First + ":" + t.Last), "EntireRow"), "Delete", -4162);   // xlShiftUp
            int last = Math.Max(t.DataFirst, t.DataLast - k);
            int add = MinLastRow - last;
            if (add > 0)
            {
                Call(Get(Get(t.Sheet, "Range", last + ":" + last), "EntireRow"), "Copy");
                Call(Get(Get(t.Sheet, "Range", (last + 1) + ":" + (last + add)), "EntireRow"), "Insert", -4121);   // xlShiftDown，插入複製的列
                try { Set(t.App, "CutCopyMode", false); } catch { }
                ClearRange(t, last + 1, last + add, blank, lastCol);
            }
            return Math.Max(0, add);
        }
        finally { try { Set(t.App, "ScreenUpdating", true); } catch { } }
    }

    // 清除資料：選取的列恢復成母版空白內容 (不刪列、不移動)
    public static void ClearRows(Target t, Dictionary<int, string> blank, int lastCol)
    {
        try { Set(t.App, "ScreenUpdating", false); } catch { }
        try { ClearRange(t, t.First, t.Last, blank, lastCol); }
        finally { try { Set(t.App, "ScreenUpdating", true); } catch { } }
    }

    static void ClearRange(Target t, int from, int to, Dictionary<int, string> blank, int lastCol)
    {
        for (int r = from; r <= to; r++)
            for (int c = 0; c <= lastCol; c++)
            {
                object cell = Get(t.Sheet, "Range", Col(c) + r);
                object target = cell, valueCell = cell;
                if (Convert.ToBoolean(Get(cell, "MergeCells")))
                {
                    object area = Get(cell, "MergeArea");
                    object first = Get(area, "Cells", 1, 1);
                    if (Convert.ToString(Get(first, "Address")) != Convert.ToString(Get(cell, "Address"))) continue;   // 只處理合併儲存格的左上角
                    target = area;       // 清除：要對整個合併範圍操作
                    valueCell = first;   // 填值：只寫左上角
                }
                string v; blank.TryGetValue(c, out v);
                if (string.IsNullOrEmpty(v)) Call(target, "ClearContents");
                else Set(valueCell, "Value2", v);
            }
    }

    public static string Col(int i) { string s = ""; i++; while (i > 0) { int m = (i - 1) % 26; s = (char)('A' + m) + s; i = (i - 1) / 26; } return s; }

    // 從 Checklist 範本讀出空白資料列 (表格最後一列) 的內容
    public static Dictionary<int, string> BlankRow(string template, out int lastCol)
    {
        var x = new XlsxReader(template);
        string sheet = x.SheetNames.First(n => n.IndexOf("supervisor", StringComparison.OrdinalIgnoreCase) >= 0);
        var rows = new Dictionary<int, Dictionary<int, string>>(); int instr = -1;
        foreach (var r in x.Rows(sheet))
        {
            if (r.Key < ChecklistWriter.FirstRow) continue;
            rows[r.Key] = r.Value;
            string a; if (r.Value.TryGetValue(0, out a) && a.Contains("填寫說明")) { instr = r.Key; break; }
        }
        int tpl = instr > 0 ? instr - 2 : ChecklistWriter.FirstRow + 11;   // 母版第 25 列
        Dictionary<int, string> res; if (!rows.TryGetValue(tpl, out res)) res = new Dictionary<int, string>();
        // 範本空白列的資料欄位本來就是空的；保險起見把會被程式填入的欄位清空
        foreach (int c in new[] { 0, 3, 9, 19, 21, 22, 23, 24 }) res.Remove(c);
        lastCol = 44;   // A..AS
        foreach (var k in rows.Values.SelectMany(v => v.Keys)) lastCol = Math.Min(60, Math.Max(lastCol, k));
        return res;
    }
}
