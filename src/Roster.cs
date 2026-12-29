using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security;
using System.Text;
using System.Windows.Forms;

// 焊機 / 設備負責人名單：大家共用，存在 S 槽的兩個 Excel
//   勿刪-Checklist焊機名單.xlsx      (工作表：后里、銅鑼；欄：廠商、型號、狀態)
//   勿刪-Checklist設備聯絡資訊.xlsx  (工作表：后里、銅鑼；欄：製程區、機台類型、名字、電話、狀態)
//   製程區 = AREA/DEPT 會出現的字 (DRY ETCH、WET、DIFFUSION…)，主頁靠它挑人；機台類型 = MESA、VIGUS、AMAT… 只是分類
// 新增 / 刪除 / 隱藏都直接改這兩個檔；也可以直接用 Excel 開來改 (狀態填「隱藏」就不列出)
// S 槽連不到時用本機備份 (%LOCALAPPDATA%\ChecklistFiller)，可以看不能改
class RosterEntry
{
    public string Area = "", Group = "", Name = "", Value = "";   // 焊機：Name=廠商 Value=型號；設備：Area=製程區 Group=機台類型 Name=名字 Value=電話
    public bool Hidden;
    public string Display { get { return Value == "" ? Name : Name + "/" + Value; } }
    public string Key { get { return Area + "\t" + Group + "\t" + Name; } }
}

static class Roster
{
    public const string Welder = "焊機", Contact = "設備";
    public static readonly string[] Sites = { "后里", "銅鑼" };
    public const string DefaultSharedDir = @"S:\2200-專案事業處\00-共用\台中專區\工程共用\后里美光材證\資訊";
    public static string SharedDir { get { return Environment.GetEnvironmentVariable("CHECKLIST_SHARED") ?? DefaultSharedDir; } }   // 環境變數只給測試用
    static string LocalDir { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ChecklistFiller"); } }
    static string FileName(string kind) { return kind == Welder ? "勿刪-Checklist焊機名單.xlsx" : "勿刪-Checklist設備聯絡資訊.xlsx"; }
    static string OldFileName(string kind) { return kind == Welder ? "Checklist焊機名單.xlsx" : "Checklist設備聯絡資訊.xlsx"; }   // v8.5～8.6 的檔名
    public static string SharedFile(string kind) { return Path.Combine(SharedDir, FileName(kind)); }
    static string LocalFile(string kind) { return Path.Combine(LocalDir, FileName(kind)); }
    public static bool SharedOk { get { try { return Directory.Exists(SharedDir); } catch { return false; } } }
    static string[] Header(string kind) { return kind == Welder ? new[] { "廠商", "型號", "狀態" } : new[] { "製程區", "機台類型", "名字", "電話", "狀態" }; }
    // 舊資料 (只有機台類型) 補製程區
    public static string AreaOf(string type)
    {
        switch ((type ?? "").Trim().ToUpperInvariant())
        {
            case "MESA": case "天空": case "VIGUS": return "DRY ETCH";
            case "酸槽": return "WET";
            case "CVD": return "CVD";
            case "爐管": case "大爐管": return "DIFFUSION";
            case "PVD": return "PVD";
            case "IMP": return "IMP";
            case "主辦": return "主辦";
        }
        return "";
    }

    // ---- 內建預設 (只有后里有) ----
    static readonly string[][] DefaultWelders =
    {
        new[] { "梵丞", "M10365" }, new[] { "迅建", "M12021" }, new[] { "喬昇", "D3115、D3919" }, new[] { "茂勝", "CAJIA、D2574" },
        new[] { "嘉亞", "M9081" }, new[] { "天允", "M12109" }, new[] { "不簡丹", "M9893、M10251" },
    };
    static List<RosterEntry> Defaults(string kind, string site)
    {
        var list = new List<RosterEntry>();
        if (site != "后里") return list;
        if (kind == Welder) { foreach (var w in DefaultWelders) list.Add(new RosterEntry { Name = w[0], Value = w[1] }); return list; }
        try
        {
            using (var st = typeof(Roster).Assembly.GetManifestResourceStream("contacts.tsv"))
            using (var rd = new StreamReader(st, Encoding.UTF8))
            {
                string line;
                while ((line = rd.ReadLine()) != null)
                {
                    if (line.StartsWith("#") || line.Trim() == "") continue;
                    var p = line.Split('\t');
                    if (p.Length >= 2) list.Add(new RosterEntry { Area = AreaOf(p[0]), Group = p[0].Trim(), Name = p[1].Trim(), Value = p.Length > 2 ? p[2].Trim() : "" });
                }
            }
        }
        catch { }
        return list;
    }

    // ---- 讀：S 槽 → 本機備份 → 內建預設 ----
    static Dictionary<string, List<RosterEntry>> ReadAll(string path, string kind)
    {
        var all = new Dictionary<string, List<RosterEntry>>();
        var x = new XlsxReader(path);
        foreach (var sh in x.SheetNames)
        {
            var list = new List<RosterEntry>();
            bool first = true, newFmt = false;
            foreach (var row in x.Rows(sh))
            {
                Func<int, string> c = i => { string v; return row.Value.TryGetValue(i, out v) ? (v ?? "").Trim() : ""; };
                if (first) { first = false; newFmt = c(1) == "機台類型"; continue; }   // 表頭 (舊格式沒有「機台類型」欄)
                var e = kind == Welder
                    ? new RosterEntry { Name = c(0), Value = c(1), Hidden = c(2) == "隱藏" }
                    : newFmt ? new RosterEntry { Area = c(0), Group = c(1), Name = c(2), Value = c(3), Hidden = c(4) == "隱藏" }
                             : new RosterEntry { Area = AreaOf(c(0)), Group = c(0), Name = c(1), Value = c(2), Hidden = c(3) == "隱藏" };
                if (e.Name != "") list.Add(e);
            }
            all[sh] = list;
        }
        return all;
    }
    static Dictionary<string, List<RosterEntry>> LoadAll(string kind)
    {
        string sf = SharedFile(kind), lf = LocalFile(kind);
        try
        {
            if (File.Exists(sf))
            {
                var all = ReadAll(sf, kind);
                try { Directory.CreateDirectory(LocalDir); File.Copy(sf, lf, true); } catch { }
                return all;
            }
        }
        catch { }
        try { if (File.Exists(lf)) return ReadAll(lf, kind); } catch { }
        var d = new Dictionary<string, List<RosterEntry>>();
        foreach (var s in Sites) d[s] = Defaults(kind, s);
        return d;
    }
    public static List<RosterEntry> Load(string kind, string site)
    {
        var all = LoadAll(kind);
        List<RosterEntry> l; return all.TryGetValue(site, out l) ? l : new List<RosterEntry>();
    }

    // S 槽還沒有名單檔 → 用現有資料建立 (程式啟動時呼叫)
    public static void EnsureShared(Action<string> log)
    {
        if (!SharedOk) return;
        foreach (var kind in new[] { Welder, Contact })
        {
            // 舊檔名 → 改成「勿刪-」開頭
            string old = Path.Combine(SharedDir, OldFileName(kind));
            if (!File.Exists(SharedFile(kind)) && File.Exists(old))
                try { File.Move(old, SharedFile(kind)); log("共用名單改名：" + SharedFile(kind)); } catch (Exception ex) { log("⚠ 共用名單改名失敗：" + ex.Message); }
            bool exists = File.Exists(SharedFile(kind));
            if (exists && (kind == Welder || HasTypeColumn(SharedFile(kind)))) continue;
            try { Write(kind, LoadAll(kind)); log((exists ? "已把共用名單改成新格式 (加上製程區)：" : "已在 S 槽建立共用名單：") + SharedFile(kind)); }
            catch (Exception ex) { log("⚠ 建立共用名單失敗：" + ex.Message); }
        }
    }

    static bool HasTypeColumn(string path)
    {
        try { var x = new XlsxReader(path); foreach (var sh in x.SheetNames) foreach (var r in x.Rows(sh)) { string v; return r.Value.TryGetValue(1, out v) && v == "機台類型"; } }
        catch { }
        return true;
    }

    // ---- 改：先讀最新的共用檔，只套用這次的改動再寫回 (別人同時改的不會被蓋掉) ----
    public static List<RosterEntry> Update(string kind, string site, Action<List<RosterEntry>> change)
    {
        if (!SharedOk) throw new IOException("連不到共用資料夾 " + SharedDir + "，暫時不能修改名單");
        var all = LoadAll(kind);
        if (!all.ContainsKey(site)) all[site] = new List<RosterEntry>();
        change(all[site]);
        Write(kind, all);
        return all[site];
    }
    static void Write(string kind, Dictionary<string, List<RosterEntry>> all)
    {
        var sheets = new List<KeyValuePair<string, List<string[]>>>();
        foreach (var s in Sites.Concat(all.Keys.Where(k => !Sites.Contains(k))))
        {
            List<RosterEntry> l; if (!all.TryGetValue(s, out l)) l = new List<RosterEntry>();
            var rows = new List<string[]> { Header(kind) };
            foreach (var e in l)
                rows.Add(kind == Welder ? new[] { e.Name, e.Value, e.Hidden ? "隱藏" : "顯示" } : new[] { e.Area, e.Group, e.Name, e.Value, e.Hidden ? "隱藏" : "顯示" });
            sheets.Add(new KeyValuePair<string, List<string[]>>(s, rows));
        }
        string sf = SharedFile(kind), tmp = sf + "." + Environment.UserName + ".tmp";
        SimpleXlsx.Write(tmp, sheets, kind == Welder ? new double[] { 16, 26, 8 } : new double[] { 14, 12, 14, 24, 8 });
        for (int i = 0; ; i++)
        {
            try { if (File.Exists(sf)) File.Replace(tmp, sf, null); else File.Move(tmp, sf); break; }
            catch (Exception ex)
            {
                if (!(ex is IOException || ex is UnauthorizedAccessException)) throw;
                if (i >= 5) { try { File.Delete(tmp); } catch { } throw new IOException("名單檔可能正被別人用 Excel 開著，請關閉後再試：" + sf); }
                System.Threading.Thread.Sleep(400);
            }
        }
        try { Directory.CreateDirectory(LocalDir); File.Copy(sf, LocalFile(kind), true); } catch { }
    }
}

// 最簡單的 xlsx 產生器 (表頭粗體淺藍底、狀態「隱藏」那列灰字)
static class SimpleXlsx
{
    static string Esc(string s) { return SecurityElement.Escape(s ?? ""); }
    static string Col(int i) { string s = ""; i++; while (i > 0) { int m = (i - 1) % 26; s = (char)('A' + m) + s; i = (i - 1) / 26; } return s; }
    public static void Write(string path, List<KeyValuePair<string, List<string[]>>> sheets, double[] widths)
    {
        if (File.Exists(path)) File.Delete(path);
        using (var z = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            Action<string, string> put = (n, t) => { var e = z.CreateEntry(n); using (var w = new StreamWriter(e.Open(), new UTF8Encoding(false))) w.Write(t); };
            var ct = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            for (int i = 0; i < sheets.Count; i++) ct.Append("<Override PartName=\"/xl/worksheets/sheet" + (i + 1) + ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
            ct.Append("</Types>");
            put("[Content_Types].xml", ct.ToString());
            put("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            var wb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>");
            var rel = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int i = 0; i < sheets.Count; i++)
            {
                wb.Append("<sheet name=\"" + Esc(sheets[i].Key) + "\" sheetId=\"" + (i + 1) + "\" r:id=\"rId" + (i + 1) + "\"/>");
                rel.Append("<Relationship Id=\"rId" + (i + 1) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet" + (i + 1) + ".xml\"/>");
            }
            rel.Append("<Relationship Id=\"rId" + (sheets.Count + 1) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
            wb.Append("</sheets></workbook>");
            put("xl/workbook.xml", wb.ToString());
            put("xl/_rels/workbook.xml.rels", rel.ToString());
            put("xl/styles.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<fonts count=\"3\"><font><sz val=\"12\"/><name val=\"微軟正黑體\"/><family val=\"2\"/></font><font><b/><sz val=\"12\"/><color rgb=\"FF384E78\"/><name val=\"微軟正黑體\"/><family val=\"2\"/></font><font><sz val=\"12\"/><color rgb=\"FFA6A6A6\"/><name val=\"微軟正黑體\"/><family val=\"2\"/></font></fonts>" +
                "<fills count=\"3\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFE3E8F0\"/><bgColor indexed=\"64\"/></patternFill></fill></fills>" +
                "<borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style=\"thin\"><color rgb=\"FFC2C4B6\"/></bottom><diagonal/></border></borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                "<cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\"/><xf numFmtId=\"0\" fontId=\"2\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/></cellXfs>" +
                "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
            for (int i = 0; i < sheets.Count; i++)
            {
                var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/></sheetView></sheetViews><cols>");
                for (int c = 0; c < widths.Length; c++) sb.Append("<col min=\"" + (c + 1) + "\" max=\"" + (c + 1) + "\" width=\"" + widths[c].ToString(System.Globalization.CultureInfo.InvariantCulture) + "\" customWidth=\"1\"/>");
                sb.Append("</cols><sheetData>");
                var rows = sheets[i].Value;
                for (int r = 0; r < rows.Count; r++)
                {
                    bool hidden = r > 0 && rows[r].Length > 0 && rows[r][rows[r].Length - 1] == "隱藏";
                    string st = r == 0 ? " s=\"1\"" : hidden ? " s=\"2\"" : "";
                    sb.Append("<row r=\"" + (r + 1) + "\">");
                    for (int c = 0; c < rows[r].Length; c++)
                        sb.Append("<c r=\"" + Col(c) + (r + 1) + "\" t=\"inlineStr\"" + st + "><is><t xml:space=\"preserve\">" + Esc(rows[r][c]) + "</t></is></c>");
                    sb.Append("</row>");
                }
                sb.Append("</sheetData></worksheet>");
                put("xl/worksheets/sheet" + (i + 1) + ".xml", sb.ToString());
            }
        }
    }
}

// 可勾選的清單 (自己畫、圓角框：勾選列淺藍、滑過更淺、勾選框深藍，跟介面配色一致)
class CheckList : Control
{
    public readonly List<string[]> Rows = new List<string[]>();
    public readonly List<object> Tags = new List<object>();
    public readonly List<bool> Dim = new List<bool>();   // 灰字 (隱藏的項目)
    public readonly HashSet<int> Checked = new HashSet<int>();
    public event EventHandler CheckedChanged;
    public string[] Headers = new string[0];
    public float[] Widths = new float[0];               // 欄寬比例
    int top, hover = -1;
    int RowH { get { return Ui.S(30); } }
    int HeadH { get { return Ui.S(34); } }
    public CheckList() { SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true); Cursor = Cursors.Hand; }
    public void Clear() { Rows.Clear(); Tags.Clear(); Dim.Clear(); Checked.Clear(); top = 0; Invalidate(); if (CheckedChanged != null) CheckedChanged(this, EventArgs.Empty); }
    public void Add(string[] cells, object tag, bool dim) { Rows.Add(cells); Tags.Add(tag); Dim.Add(dim); Invalidate(); }
    public IEnumerable<object> CheckedTags { get { return Checked.OrderBy(i => i).Select(i => Tags[i]); } }
    int VisibleRows { get { return Math.Max(1, (Height - HeadH - Ui.S(6)) / RowH); } }
    protected override void OnResize(EventArgs e) { base.OnResize(e); top = Math.Max(0, Math.Min(top, Rows.Count - VisibleRows)); Invalidate(); }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; g.Clear(Ui.ParentBg(this)); g.SmoothingMode = SmoothingMode.AntiAlias;
        var box = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
        using (var path = Ui.Round(box, 10 * Ui.F))
        {
            using (var b = new SolidBrush(Color.White)) g.FillPath(b, path);
            // 表頭 (淺藍、上方圓角)
            g.SetClip(path); using (var b = new SolidBrush(Color.FromArgb(227, 232, 240))) g.FillRectangle(b, 0, 0, Width, HeadH); g.ResetClip();
            using (var p = new Pen(Ui.Gray2)) g.DrawPath(p, path);
        }
        int cbW = Ui.S(36), avail = Width - cbW - Ui.S(12);
        float tot = Widths.Sum(); if (tot <= 0) tot = 1;
        float x = cbW;
        using (var bold = new Font(Font, FontStyle.Bold))
            for (int c = 0; c < Headers.Length; c++)
            {
                float w = avail * Widths[c] / tot;
                TextRenderer.DrawText(g, Headers[c], bold, new Rectangle((int)x, 0, (int)w, HeadH), Ui.Blue3, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPrefix);
                x += w;
            }
        DrawBox(g, new Rectangle(Ui.S(11), (HeadH - Ui.S(16)) / 2, Ui.S(16), Ui.S(16)), Rows.Count > 0 && Checked.Count == Rows.Count, Checked.Count > 0 && Checked.Count < Rows.Count);
        for (int k = 0; k < VisibleRows && top + k < Rows.Count; k++)
        {
            int i = top + k; var r = new Rectangle(Ui.S(5), HeadH + Ui.S(3) + k * RowH, Width - Ui.S(16), RowH - 2);
            bool chk = Checked.Contains(i);
            if (chk || i == hover)
                using (var path = Ui.Round(r, 6 * Ui.F)) using (var b = new SolidBrush(chk ? Color.FromArgb(222, 229, 240) : Color.FromArgb(243, 245, 249))) g.FillPath(b, path);
            DrawBox(g, new Rectangle(Ui.S(11), r.Y + (r.Height - Ui.S(16)) / 2, Ui.S(16), Ui.S(16)), chk, false);
            x = cbW;
            for (int c = 0; c < Headers.Length && c < Rows[i].Length; c++)
            {
                float w = avail * Widths[c] / tot;
                bool status = c == Headers.Length - 1;
                Color col = status ? (Rows[i][c] == "隱藏" ? Ui.Yellow3 : Ui.Green2) : Dim[i] ? Ui.Gray2 : Ui.Ink;
                TextRenderer.DrawText(g, Rows[i][c], Font, new Rectangle((int)x, r.Y, (int)w - Ui.S(4), r.Height), col,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                x += w;
            }
        }
        if (Rows.Count == 0)
            TextRenderer.DrawText(g, "(目前沒有資料，可以在下面新增)", Font, new Rectangle(0, HeadH, Width, Ui.S(60)), Ui.Gray3, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        if (Rows.Count > VisibleRows)
        {
            float area = Height - HeadH - Ui.S(12), h = Math.Max(Ui.S(24), area * VisibleRows / Rows.Count);
            float y = HeadH + Ui.S(6) + (area - h) * top / Math.Max(1, Rows.Count - VisibleRows);
            using (var path = Ui.Round(new RectangleF(Width - Ui.S(9), y, Ui.S(4), h), 2 * Ui.F)) using (var b = new SolidBrush(Ui.Gray2)) g.FillPath(b, path);
        }
    }
    static void DrawBox(Graphics g, Rectangle r, bool on, bool partial)
    {
        using (var path = Ui.Round(r, 4 * Ui.F))
        {
            if (on || partial) using (var b = new SolidBrush(Ui.Blue3)) g.FillPath(b, path);
            else { using (var b = new SolidBrush(Color.White)) g.FillPath(b, path); using (var p = new Pen(Ui.Gray3, 1.2f * Ui.F)) g.DrawPath(p, path); }
        }
        using (var p = new Pen(Color.White, 2f * Ui.F) { StartCap = LineCap.Round, EndCap = LineCap.Round })
        {
            if (on) g.DrawLines(p, new[] { new PointF(r.X + r.Width * 0.24f, r.Y + r.Height * 0.52f), new PointF(r.X + r.Width * 0.43f, r.Y + r.Height * 0.72f), new PointF(r.X + r.Width * 0.78f, r.Y + r.Height * 0.3f) });
            else if (partial) g.DrawLine(p, r.X + r.Width * 0.25f, r.Y + r.Height / 2f, r.X + r.Width * 0.75f, r.Y + r.Height / 2f);
        }
    }
    int RowAt(Point p) { if (p.Y < HeadH) return -2; int k = (p.Y - HeadH - Ui.S(3)) / RowH; return k < 0 || k >= VisibleRows || top + k >= Rows.Count ? -1 : top + k; }
    protected override void OnMouseMove(MouseEventArgs e) { int h = RowAt(e.Location); if (h != hover) { hover = h; Invalidate(); } }
    protected override void OnMouseLeave(EventArgs e) { hover = -1; Invalidate(); }
    protected override void OnMouseDown(MouseEventArgs e)
    {
        Focus();
        int h = RowAt(e.Location);
        if (h == -2) { if (Checked.Count == Rows.Count) Checked.Clear(); else for (int i = 0; i < Rows.Count; i++) Checked.Add(i); }
        else if (h >= 0) { if (!Checked.Remove(h)) Checked.Add(h); }
        Invalidate();
        if (h != -1 && CheckedChanged != null) CheckedChanged(this, EventArgs.Empty);
    }
    protected override void OnMouseWheel(MouseEventArgs e) { top = Math.Max(0, Math.Min(Rows.Count - VisibleRows, top - Math.Sign(e.Delta) * 3)); Invalidate(); }
}

// 「更新焊機」「更新設備」視窗
class RosterForm : Form
{
    readonly string kind, site;
    List<RosterEntry> list;
    readonly CheckList lv = new CheckList { Dock = DockStyle.Fill };
    readonly RoundCombo cbGroup = new RoundCombo(null, true) { Dock = DockStyle.Fill };   // 設備：製程區 (篩選 + 新增用)
    readonly RoundCombo cbType = new RoundCombo(null, true) { Dock = DockStyle.Fill };    // 設備：機台類型 (新增用)
    readonly RoundText tbName = new RoundText(), tbValue = new RoundText();
    const string All = "(全部)";
    public bool Changed;
    bool filling;
    FlatButton bAdd; Label addTitle;
    RosterEntry editing;   // 只勾一筆時 = 這筆 (「新增」變「修改」)

    public RosterForm(string kind, string site, Form owner)
    {
        this.kind = kind; this.site = site; list = Roster.Load(kind, site);
        bool isC = kind == Roster.Contact, ok = Roster.SharedOk;
        Text = (isC ? "更新設備負責人" : "更新焊機") + " － " + site + (ok ? "　(共用名單)" : "　(連不到 S 槽，只能看不能改)");
        Font = owner.Font; Icon = owner.Icon; BackColor = Ui.Bg; StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.Sizable; MinimizeBox = false; MaximizeBox = true; ShowInTaskbar = false;
        AutoScaleMode = AutoScaleMode.None;
        ClientSize = new Size(Ui.S(isC ? 820 : 600), Ui.S(600)); MinimumSize = new Size(Ui.S(isC ? 720 : 560), Ui.S(460));

        // 整個視窗用表格排版：大小改變時自動伸縮
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Padding = new Padding(Ui.S(14)), BackColor = Ui.Bg };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, isC ? Ui.S(46) : 0));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, Ui.S(54)));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, Ui.S(100)));
        Controls.Add(root);

        // 製程區 (設備才有)：可選現有的，也可以直接打新的
        if (isC)
        {
            var row = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, Margin = new Padding(0, 0, 0, Ui.S(8)) };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Ui.S(220)));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            row.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            row.Controls.Add(new Label { Text = "製程區 (AREA/DEPT)", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Ui.Ink, Margin = new Padding(0, 0, Ui.S(10), 0) }, 0, 0);
            cbGroup.Margin = new Padding(0);
            row.Controls.Add(cbGroup, 1, 0);
            row.Controls.Add(new Label { Text = "= AREA/DEPT 會出現的字 (DRY ETCH、WET…)；沒有的直接打字新增", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Ui.Sub, Margin = new Padding(Ui.S(10), 0, 0, 0) }, 2, 0);
            root.Controls.Add(row, 0, 0);
            RefreshGroups(All);
            cbGroup.SelectedIndexChanged += (s, e) => { if (!filling) { Fill(); RefreshTypes(); } };
        }

        // 清單
        lv.Margin = new Padding(0);
        if (isC) { lv.Headers = new[] { "製程區", "機台類型", "名字", "電話", "狀態" }; lv.Widths = new[] { 1.3f, 1.1f, 1.3f, 2.0f, 0.8f }; }
        else { lv.Headers = new[] { "廠商", "型號", "狀態" }; lv.Widths = new[] { 1.4f, 2.6f, 0.8f }; }
        root.Controls.Add(lv, 0, 1);

        // 勾選 → 隱藏 / 顯示 / 刪除
        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Padding = new Padding(0, Ui.S(10), 0, 0), Margin = new Padding(0) };
        Func<string, Color, Color, FlatButton> mk = (t, c1, c2) => new FlatButton { Text = t, Base = c1, Hover = c2, Size = new Size(Ui.S(104), Ui.S(34)), Font = new Font(Ui.FontName, 10f, FontStyle.Bold), Margin = new Padding(0, 0, Ui.S(10), 0), Enabled = ok };
        var bHide = mk("隱藏", Ui.Gray3, Color.FromArgb(52, 61, 64));
        var bShow = mk("顯示", Ui.Green2, Ui.Green3);
        var bDel = mk("刪除", Ui.Red1, Ui.Red2);
        bHide.Click += (s, e) => SetHidden(true);
        bShow.Click += (s, e) => SetHidden(false);
        bDel.Click += (s, e) => Delete();
        bar.Controls.AddRange(new Control[] { bHide, bShow, bDel });
        bar.Controls.Add(new Label { Text = "點一下列就能勾選，點表頭的框可全選；只勾一筆可以在下面修改", AutoSize = true, ForeColor = Ui.Sub, Margin = new Padding(Ui.S(4), Ui.S(9), 0, 0) });
        root.Controls.Add(bar, 0, 2);

        // 新增 (圓角白框) + 完成
        var add = new RoundPanel { Dock = DockStyle.Fill, Radius = 10, Fill = Color.White, Border = Ui.Gray2, Margin = new Padding(0, Ui.S(4), 0, 0), Padding = new Padding(Ui.S(2)) };
        int off = isC ? 2 : 0;   // 設備多「機台類型」兩欄
        var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 6 + off, RowCount = 2, BackColor = Color.White, Padding = new Padding(Ui.S(12), Ui.S(6), Ui.S(12), Ui.S(8)) };
        if (isC) { grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30)); }
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        grid.RowStyles.Add(new RowStyle(SizeType.Absolute, Ui.S(26)));
        grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var title = addTitle = new Label { Text = AddTitle(), AutoSize = true, ForeColor = Ui.Sub, Anchor = AnchorStyles.Left };
        grid.Controls.Add(title, 0, 0); grid.SetColumnSpan(title, 6 + off);
        if (isC)
        {
            grid.Controls.Add(new Label { Text = "機台類型", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Ui.Ink, Margin = new Padding(0, 0, Ui.S(6), 0) }, 0, 1);
            cbType.Margin = new Padding(0, Ui.S(4), Ui.S(12), Ui.S(4)); grid.Controls.Add(cbType, 1, 1);
        }
        grid.Controls.Add(new Label { Text = isC ? "名字" : "廠商", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Ui.Ink, Margin = new Padding(0, 0, Ui.S(6), 0) }, off + 0, 1);
        tbName.Dock = DockStyle.Fill; tbName.Margin = new Padding(0, Ui.S(4), Ui.S(12), Ui.S(4)); grid.Controls.Add(tbName, off + 1, 1);
        grid.Controls.Add(new Label { Text = isC ? "電話" : "型號", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Ui.Ink, Margin = new Padding(0, 0, Ui.S(6), 0) }, off + 2, 1);
        tbValue.Dock = DockStyle.Fill; tbValue.Margin = new Padding(0, Ui.S(4), Ui.S(12), Ui.S(4)); grid.Controls.Add(tbValue, off + 3, 1);
        bAdd = new FlatButton { Text = "新增", Base = Ui.Blue2, Hover = Ui.Blue3, Size = new Size(Ui.S(80), Ui.S(34)), Font = new Font(Ui.FontName, 10f, FontStyle.Bold), Anchor = AnchorStyles.Right, Margin = new Padding(0, 0, Ui.S(8), 0), Enabled = ok };
        var bDone = new FlatButton { Text = "完成", Base = Ui.Green2, Hover = Ui.Green3, Size = new Size(Ui.S(80), Ui.S(34)), Font = new Font(Ui.FontName, 10f, FontStyle.Bold), Anchor = AnchorStyles.Right, Margin = new Padding(0) };
        bAdd.Click += (s, e) => { if (editing != null) Edit(); else Add(); };
        lv.CheckedChanged += (s, e) => OnPick();
        bDone.Click += (s, e) => Close();
        grid.Controls.Add(bAdd, off + 4, 1);
        grid.Controls.Add(bDone, off + 5, 1);
        if (isC) RefreshTypes();
        add.Controls.Add(grid);
        root.Controls.Add(add, 0, 3);
        tbValue.Box.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { if (editing != null) Edit(); else Add(); e.SuppressKeyPress = true; } };
        KeyPreview = true; KeyDown += (s, e) => { if (e.KeyCode == Keys.Escape) Close(); };
        Shown += (s, e) => { ActiveControl = lv; };   // 一打開不要反白製程區的字

        Fill();
    }

    string AddTitle()
    {
        bool isC = kind == Roster.Contact;
        return editing != null ? "修改這一筆 (改好按「修改」)" : "新增" + (isC ? "人員 (加到上面選的製程區)" : "焊機");
    }
    // 只勾一筆 → 把它的內容帶到下面的欄位，「新增」變「修改」；其他情況回到新增
    void OnPick()
    {
        bool isC = kind == Roster.Contact;
        var sel = lv.CheckedTags.Cast<RosterEntry>().ToList();
        var was = editing;
        editing = sel.Count == 1 ? sel[0] : null;
        if (editing != null)
        {
            if (isC) { filling = true; cbGroup.Text = editing.Area; filling = false; RefreshTypes(); cbType.Text = editing.Group; }
            tbName.Text = editing.Name; tbValue.Text = editing.Value;
        }
        else if (was != null)
        {
            if (isC) { cbType.Text = ""; }
            tbName.Text = tbValue.Text = "";
        }
        if (bAdd != null) { bAdd.Text = editing != null ? "修改" : "新增"; bAdd.Base = editing != null ? Ui.Yellow2 : Ui.Blue2; bAdd.Hover = editing != null ? Ui.Yellow3 : Ui.Blue3; bAdd.Invalidate(); }
        if (addTitle != null) addTitle.Text = AddTitle();
    }
    void Edit()
    {
        bool isC = kind == Roster.Contact;
        var old = editing;
        string n = tbName.Text.Trim(), v = tbValue.Text.Trim(), a = isC ? CurGroup : "", t = isC ? cbType.Text.Trim() : "";
        if (n == "") { MessageBox.Show(this, "請填" + (isC ? "名字" : "廠商") + "。", Text); return; }
        if (isC && (a == "" || t == "")) { MessageBox.Show(this, "製程區和機台類型都要填。", Text); return; }
        Func<string, string, string> line = (label, x) => label + "：" + (x == "" ? "(空白)" : x);
        string before = isC ? string.Join("\n", line("製程區", old.Area), line("機台類型", old.Group), line("名字", old.Name), line("電話", old.Value))
                            : string.Join("\n", line("廠商", old.Name), line("型號", old.Value));
        string after = isC ? string.Join("\n", line("製程區", a), line("機台類型", t), line("名字", n), line("電話", v))
                           : string.Join("\n", line("廠商", n), line("型號", v));
        if (before == after) { MessageBox.Show(this, "內容沒有變動。", Text); return; }
        if (MessageBox.Show(this, "確定要修改這一筆？(大家的名單都會跟著改)\n\n【修改前】\n" + before + "\n\n【修改後】\n" + after, Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        string key = old.Key;
        if (!Save(l =>
        {
            var e = l.FirstOrDefault(x => x.Key == key);
            if (e == null) throw new InvalidOperationException("這筆資料已經被別人刪掉或改掉了，請重新開啟視窗。");
            e.Area = a; e.Group = t; e.Name = n; e.Value = v;
        })) return;
        if (isC) RefreshGroups(All);
        Fill();
    }

    void RefreshGroups(string keep)
    {
        filling = true;
        var groups = list.Select(e => e.Area).Where(g => g != "").Distinct().ToList();
        cbGroup.Items.Clear(); cbGroup.Items.Add(All); foreach (var g in groups) cbGroup.Items.Add(g);
        cbGroup.Text = keep;
        filling = false;
    }
    // 機台類型選單：列出目前製程區底下已有的類型
    void RefreshTypes()
    {
        string a = CurGroup, keep = cbType.Text;
        cbType.Items.Clear();
        foreach (var t in list.Where(e => a == "" || e.Area == a).Select(e => e.Group).Where(t => t != "").Distinct()) cbType.Items.Add(t);
        cbType.Text = cbType.Items.Contains(keep) ? keep : "";
    }
    string CurGroup { get { var g = cbGroup.Text.Trim(); return g == All ? "" : g; } }

    void Fill()
    {
        bool isC = kind == Roster.Contact;
        string g = isC ? CurGroup : "";
        if (isC && g != "" && !list.Any(e => e.Area == g)) g = "";   // 打的是新製程區 → 先列全部
        lv.Clear();
        foreach (var e in list)
        {
            if (isC && g != "" && e.Area != g) continue;
            var st = e.Hidden ? "隱藏" : "顯示";
            lv.Add(isC ? new[] { e.Area, e.Group, e.Name, e.Value, st } : new[] { e.Name, e.Value, st }, e, e.Hidden);
        }
    }

    List<RosterEntry> Picked(string what)
    {
        var sel = lv.CheckedTags.Cast<RosterEntry>().ToList();
        if (sel.Count == 0) MessageBox.Show(this, "請先勾選要" + what + "的項目。", Text);
        return sel;
    }
    void SetHidden(bool hide)
    {
        var sel = Picked(hide ? "隱藏" : "顯示"); if (sel.Count == 0) return;
        var keys = new HashSet<string>(sel.Select(e => e.Key));
        if (Save(l => { foreach (var e in l) if (keys.Contains(e.Key)) e.Hidden = hide; })) Fill();
    }
    void Delete()
    {
        var sel = Picked("刪除"); if (sel.Count == 0) return;
        if (MessageBox.Show(this, "確定刪除這 " + sel.Count + " 筆？\n" + string.Join("、", sel.Select(e => e.Name).Take(10)) + (sel.Count > 10 ? "…" : "") + "\n\n刪除後大家的名單都會少掉；只是暫時不用的話可以改用「隱藏」。", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
        var keys = new HashSet<string>(sel.Select(e => e.Key));
        if (Save(l => l.RemoveAll(e => keys.Contains(e.Key))))
        {
            if (kind == Roster.Contact) RefreshGroups(cbGroup.Text);
            Fill();
        }
    }
    void Add()
    {
        bool isC = kind == Roster.Contact;
        string n = tbName.Text.Trim(), v = tbValue.Text.Trim(), a = isC ? CurGroup : "", t = isC ? cbType.Text.Trim() : "";
        if (n == "") { MessageBox.Show(this, "請填" + (isC ? "名字" : "廠商") + "。", Text); return; }
        if (isC && a == "") { MessageBox.Show(this, "請先在上面選或打一個製程區 (AREA/DEPT)。", Text); return; }
        if (isC && t == "") { MessageBox.Show(this, "請選或打機台類型 (例：MESA、AMAT)。", Text); return; }
        if (!Save(l =>
        {
            var dup = l.FirstOrDefault(e => e.Area == a && e.Group == t && e.Name == n);
            if (dup != null) { dup.Value = v; dup.Hidden = false; }
            else l.Add(new RosterEntry { Area = a, Group = t, Name = n, Value = v });
        })) return;
        tbName.Text = tbValue.Text = "";
        if (isC) { RefreshGroups(a); RefreshTypes(); cbType.Text = t; }
        Fill(); tbName.Box.Focus();
    }
    bool Save(Action<List<RosterEntry>> change)
    {
        try { list = Roster.Update(kind, site, change); Changed = true; return true; }
        catch (Exception ex) { MessageBox.Show(this, "存檔失敗：" + ex.Message, Text); return false; }
    }
}
