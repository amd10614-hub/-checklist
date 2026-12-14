using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;

// ======================= 刪除此列 (透過已開啟的 Excel) =======================
// 在 Excel 選取 Checklist 的資料列 → 按「刪除此列」→ 整列刪除，下面往上移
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
        catch { throw new Exception("找不到已開啟的 Excel。\n請先用 Excel 開啟要修改的 Checklist，並選取要刪除的列。"); }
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

    // 整列刪除 (Excel 的「刪除列」)，下面的列自動往上移，合併儲存格、格式、圖片位置都由 Excel 處理
    public static void DeleteRows(Target t)
    {
        object rng = Get(Get(t.Sheet, "Range", t.First + ":" + t.Last), "EntireRow");
        Call(rng, "Delete", -4162);   // xlShiftUp
    }

    // blank：欄 index (0=A) → 母版空白列的內容
    public static void ClearRows(Target t, Dictionary<int, string> blank, int lastCol)
    {
        try { Set(t.App, "ScreenUpdating", false); } catch { }
        try
        {
            // 下方的列往上移，補上被清除的位置；最後 k 列恢復成母版空白列
            // 只搬「值」，不用複製貼上，格子的合併、格式都維持原樣
            int k = t.Last - t.First + 1;
            if (t.Last < t.DataLast)
            {
                // 每列的合併結構相同：先找出哪些欄是可寫入的格子 (一般格或合併格的左上角)
                var writable = new List<int>();
                for (int c = 0; c <= lastCol; c++)
                {
                    object cell = Get(t.Sheet, "Range", Col(c) + t.DataFirst);
                    if (Convert.ToBoolean(Get(cell, "MergeCells")))
                    {
                        object first = Get(Get(cell, "MergeArea"), "Cells", 1, 1);
                        if (Convert.ToString(Get(first, "Address")) != Convert.ToString(Get(cell, "Address"))) continue;
                    }
                    writable.Add(c);
                }
                object block = Get(Get(t.Sheet, "Range", "A" + (t.Last + 1) + ":" + Col(lastCol) + t.DataLast), "Value2");
                var vals = block as object[,];
                int rows = t.DataLast - t.Last;
                for (int i = 0; i < rows; i++)
                {
                    int dstRow = t.First + i;
                    foreach (int c in writable)
                    {
                        object v = vals != null ? vals[vals.GetLowerBound(0) + i, vals.GetLowerBound(1) + c] : null;
                        object cell = Get(t.Sheet, "Range", Col(c) + dstRow);
                        if (v == null || (v is string && (string)v == "")) { if (!Convert.ToBoolean(Get(cell, "MergeCells"))) Call(cell, "ClearContents"); else Call(Get(cell, "MergeArea"), "ClearContents"); }
                        else Set(cell, "Value2", v);
                    }
                }
            }
            for (int r = t.DataLast - k + 1; r <= t.DataLast; r++)
                for (int c = 0; c <= lastCol; c++)
                {
                    object cell = Get(t.Sheet, "Range", Col(c) + r);
                    object target = cell, valueCell = cell;
                    if (Convert.ToBoolean(Get(cell, "MergeCells")))
                    {
                        object area = Get(cell, "MergeArea");
                        object first = Get(area, "Cells", 1, 1);
                        if (Convert.ToString(Get(first, "Address")) != Convert.ToString(Get(cell, "Address"))) continue;   // 只處理合併儲存格的左上角
                        target = area;   // 清除：要對整個合併範圍操作，不然 Excel 會拒絕
                        valueCell = first;   // 填值：只寫左上角
                    }
                    string v; blank.TryGetValue(c, out v);
                    if (string.IsNullOrEmpty(v)) Call(target, "ClearContents");
                    else Set(valueCell, "Value2", v);
                }
        }
        finally { try { Set(t.App, "ScreenUpdating", true); } catch { } }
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
