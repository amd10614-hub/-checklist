using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("Checklist 填表工具")]
[assembly: System.Reflection.AssemblyProduct("Checklist 填表工具")]
[assembly: System.Reflection.AssemblyVersion("8.8.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("8.8.0.0")]

static class Program
{
    public const string Version = "8.8";
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();

    [STAThread]
    static int Main(string[] args)
    {
        if (args.Length > 0 && args[0] == "--cli") return Cli(args);
        try { if (Environment.OSVersion.Version.Major >= 6) SetProcessDPIAware(); } catch { }
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new MainForm(args));
        return 0;
    }

    // 測試用：--cli 單線圖.pdf checklist.xlsx 管控表.xlsx 輸出.xlsx [設備負責人]
    static int Cli(string[] a)
    {
        try { Console.OutputEncoding = Encoding.UTF8; } catch { }
        MethodTable.LoadBuiltin();
        var di = DrawingParser.Parse(a[1]);
        if (Environment.GetEnvironmentVariable("DUMP") == "1")
        {
            string area = di.Area;
            if (area == "" && a.Length > 3 && a[3] != "") { var cr = ControlTable.Lookup(a[3], new[] { di.ToolCode, di.ToolAlias, di.FileCode }, di.Micap, s => { }); if (cr != null) area = cr.Area; }
            Console.WriteLine("  AREA=" + area + " → " + string.Join(", ", MainForm.ContactList(area)));
        }
        if (Environment.GetEnvironmentVariable("DUMP") == "1")
            foreach (var g in di.Lines) Console.WriteLine("  | " + g.Gas + " | " + g.TakeOff + " | " + g.Dest + " | " + g.Component + " | " + g.Floor + " | P=" + g.Pressure + " F=" + g.Flow + " | " + g.Spec);
        var data = Engine.Build(di, a.Length > 3 ? a[3] : null, a.Length > 5 ? a[5] : "", Console.WriteLine);
        // 範本是 NG / BA → 只留該類氣體 (測試 BG 圖拆出的 NG/BA 表)
        string tk;
        string kk = Master.KindOfFile(a[2], out tk);
        if (kk == "NG" || kk == "BA")
        {
            data.Lines = data.Lines.Where(l => kk == "NG" ? Engine.IsNG(l.Gas) : Engine.IsBA(l.Gas)).ToList();
            data.Kind = kk; data.GasTitle = Engine.GasTitle(kk); data.Project = Engine.ProjectName(data.Tool, kk);
        }
        var siteEnv = Environment.GetEnvironmentVariable("SITE"); if (!string.IsNullOrEmpty(siteEnv)) ControlTable.Site = siteEnv;
        data.WelderSerial = Environment.GetEnvironmentVariable("WELDER") ?? "";   // 測試用：焊機序號
        var tod = Environment.GetEnvironmentVariable("TURNON");    // 測試用：Turn on 日期 (BG 手填)
        DateTime todv; if (!string.IsNullOrEmpty(tod) && DateTime.TryParse(tod, out todv)) data.TurnOnDate = todv;
        var pd = Environment.GetEnvironmentVariable("PRESSDATE");   // 測試用：保壓日期
        DateTime pdv; if (!string.IsNullOrEmpty(pd) && DateTime.TryParse(pd, out pdv)) data.PressureDate = pdv;
        ChecklistWriter.Write(a[2], a[4], data, Console.WriteLine);
        Console.WriteLine("OK -> " + a[4]);
        return 0;
    }
}

// 共用流程 (GUI 與 CLI 同一套規則)
static class Engine
{
    public static string GasTitle(string kind) { return kind == "BG" ? "Bulk Gas" : kind == "NG" ? "Natural Gas" : kind == "BA" ? "Breathe Air" : "Special Gas"; }
    public static string ProjectName(string tool, string kind) { return tool + "_" + GasTitle(kind) + "_Hookup"; }
    // NG (Natural Gas) 要從 BG 拉出來另外一份 Checklist
    public static bool IsNG(string gas) { var n = MethodTable.Norm(gas); return n == "NG" || n == "NATURALGAS"; }
    // BA (Breathe Air) 也要從 BG 拉出來另外一份 Checklist
    public static bool IsBA(string gas) { var n = MethodTable.Norm(gas); return n == "BA" || n == "BREATHEAIR"; }
    public static string An2(string kind) { return kind == "SG" ? "4HR" : "2HR"; }
    public static string Heat(GasLine g) { return MethodTable.IsHeat(MethodTable.Lookup(g.Gas)) || g.SpecHasHeat ? "Y" : "NA"; }

    // 同一個 port (Take-off No.) 有多條管線時只保留第一條；NA 不合併
    public static List<GasLine> DedupePorts(List<GasLine> lines, Action<string> log)
    {
        var res = new List<GasLine>(); var seen = new Dictionary<string, GasLine>();
        foreach (var g in lines)
        {
            string k = Regex.Replace((g.TakeOff ?? "").ToUpperInvariant(), @"\s+", "");
            if (k == "" || k == "NA" || k == "待排點") { res.Add(g); continue; }
            GasLine first;
            if (seen.TryGetValue(k, out first)) { log("同一 port " + g.TakeOff + "：只填第一行 (" + first.Gas + " → " + first.Component + ")，略過 " + g.Gas + " → " + g.Component); continue; }
            seen[k] = g; res.Add(g);
        }
        return res;
    }

    public static ChecklistData Build(DrawingInfo di, string controlPath, string toExt, Action<string> log)
    {
        var d = new ChecklistData { Tool = di.ToolCode, ToExt = toExt, An2Source = An2(di.Kind), Column = di.Column };
        foreach (var g in DedupePorts(di.Lines, log)) { g.Heating = Heat(g); d.Lines.Add(g); }
        if (!string.IsNullOrEmpty(controlPath))
        {
            var r = ControlTable.Lookup(controlPath, new[] { di.ToolCode, di.ToolAlias, di.FileCode }, di.Micap, log);
            if (r != null)
            {
                log(r.Detail);
                if (!string.IsNullOrEmpty(r.EqId) && r.EqId != d.Tool) { log("機台碼改用管控表 EQ ID：" + r.EqId); d.Tool = r.EqId; }
                d.ApplyDate = r.ApplyDate; d.InspectDate = r.InspectDate; 
            }
            else log("管控表找不到此機台");
        }
        d.Project = ProjectName(d.Tool, di.Kind);
        d.GasTitle = GasTitle(di.Kind); d.Kind = di.Kind;
        return d;
    }
}

// 檔名自然排序：數字照大小比 (2 → 2.1 → 2.2 → 2.10 → 3 → 3.1)，不看副檔名
class NaturalFileComparer : IComparer<string>
{
    static readonly Regex rx = new Regex(@"\d+|\D+");
    public int Compare(string a, string b)
    {
        string x = Path.GetFileNameWithoutExtension(a ?? ""), y = Path.GetFileNameWithoutExtension(b ?? "");
        var ma = rx.Matches(x); var mb = rx.Matches(y);
        for (int i = 0; i < Math.Min(ma.Count, mb.Count); i++)
        {
            string p = ma[i].Value, q = mb[i].Value;
            bool dp = char.IsDigit(p[0]), dq = char.IsDigit(q[0]);
            int c;
            if (dp && dq)
            {
                string pt = p.TrimStart(new[] { '0' }), qt = q.TrimStart(new[] { '0' });
                c = pt.Length != qt.Length ? pt.Length.CompareTo(qt.Length) : string.CompareOrdinal(pt, qt);
            }
            else c = string.Compare(p, q, StringComparison.OrdinalIgnoreCase);
            if (c != 0) return c;
        }
        int d = ma.Count.CompareTo(mb.Count);
        return d != 0 ? d : string.Compare(a, b, StringComparison.OrdinalIgnoreCase);
    }
}

// ======================= UI 元件 =======================
static class Ui
{
    public static float F = 1f;                       // DPI 倍率
    public static int S(float v) { return (int)Math.Round(v * F); }
    // ---- 色票 ----
    public static readonly Color Gray1 = Color.FromArgb(218, 218, 218), Gray2 = Color.FromArgb(194, 196, 182), Gray3 = Color.FromArgb(69, 80, 84);      // 灰 #DADADA #C2C4B6 #455054
    public static readonly Color Blue1 = Color.FromArgb(171, 182, 203), Blue2 = Color.FromArgb(93, 117, 153), Blue3 = Color.FromArgb(56, 78, 120);      // 藍 #ABB6CB #5D7599 #384E78
    public static readonly Color Green1 = Color.FromArgb(238, 240, 218), Green2 = Color.FromArgb(108, 149, 133), Green3 = Color.FromArgb(55, 97, 60);   // 綠 #EEF0DA #6C9585 #37613C
    public static readonly Color Yellow1 = Color.FromArgb(246, 241, 220), Yellow2 = Color.FromArgb(230, 157, 69), Yellow3 = Color.FromArgb(158, 98, 0);   // 黃 #F6F1DC #E69D45 #9E6200
    public static readonly Color Red1 = Color.FromArgb(194, 117, 115), Red2 = Color.FromArgb(95, 44, 61);                      // 紅 #C27573 #5F2C3D
    public static readonly Color Bg = Color.FromArgb(244, 244, 241);
    public static readonly Color Accent = Blue3;
    public static readonly Color Line = Gray1;
    public static readonly Color Ink = Color.FromArgb(33, 40, 43);
    public static readonly Color Sub = Gray3;
    public static readonly Color Ok = Green2;
    public const string FontName = "Microsoft JhengHei UI";
    public static GraphicsPath Round(RectangleF r, float rad)
    {
        var p = new GraphicsPath(); float d = Math.Min(rad * 2, Math.Min(r.Width, r.Height));
        if (d <= 1) { p.AddRectangle(r); return p; }
        p.AddArc(r.X, r.Y, d, d, 180, 90); p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90); p.AddArc(r.X, r.Bottom - d, d, d, 90, 90); p.CloseFigure(); return p;
    }
    public static Color ParentBg(Control c) { var p = c.Parent; while (p != null && (p.BackColor == Color.Transparent || p.BackColor.A < 255)) p = p.Parent; return p != null ? p.BackColor : Bg; }
}

// 圓角面板：子控制項放在 Padding 內側，四角留給圓角
class RoundPanel : Panel
{
    public Color Fill = Color.White, Border = Ui.Line; public float Radius = 12, BorderWidth = 1f; public bool Dashed;
    public RoundPanel()
    {
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    }
    protected override void OnPaintBackground(PaintEventArgs e) { }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; g.Clear(Ui.ParentBg(this)); g.SmoothingMode = SmoothingMode.AntiAlias;
        float bw = BorderWidth * Ui.F;
        var r = new RectangleF(bw / 2 + 0.5f, bw / 2 + 0.5f, Width - bw - 1.5f, Height - bw - 1.5f);
        using (var path = Ui.Round(r, Radius * Ui.F))
        {
            using (var b = new SolidBrush(Fill)) g.FillPath(b, path);
            if (Border.A > 0) using (var pen = new Pen(Border, bw)) { if (Dashed) pen.DashPattern = new float[] { 4, 3 }; g.DrawPath(pen, path); }
        }
        base.OnPaint(e);
    }
}

// 圓角輸入框
class RoundText : RoundPanel
{
    public readonly TextBox Box = new TextBox { BorderStyle = BorderStyle.None };
    // 提示字：格子空白時顯示灰字 (只顯示，不是格子的內容，不會寫進 Excel)
    readonly Label hint = new Label { AutoSize = false, ForeColor = Ui.Gray2, TextAlign = ContentAlignment.MiddleLeft, Visible = false, Cursor = Cursors.IBeam };
    public string Placeholder { get { return hint.Text; } set { hint.Text = value ?? ""; UpdateHint(); } }
    void UpdateHint() { hint.Visible = hint.Text != "" && Box.Text == "" && !Box.Focused; if (hint.Visible) hint.BringToFront(); }
    public RoundText(Color? fill = null)
    {
        Radius = 8; Fill = fill ?? Color.White; Box.BackColor = Fill; Box.ForeColor = Ui.Ink;
        Controls.Add(Box); Cursor = Cursors.IBeam;
        hint.BackColor = Fill; Controls.Add(hint);
        hint.Click += (s, e) => Box.Focus();
        Box.Enter += (s, e) => { Border = Ui.Blue2; BorderWidth = 1.6f; Invalidate(); UpdateHint(); };
        Box.Leave += (s, e) => { Border = Ui.Line; BorderWidth = 1f; Invalidate(); UpdateHint(); };
        Box.TextChanged += (s, e) => UpdateHint();
        Click += (s, e) => Box.Focus();
    }
    protected override void OnLayout(LayoutEventArgs e)
    {
        base.OnLayout(e);
        int px = Ui.S(9); Box.Width = Math.Max(10, Width - px * 2);
        Box.Location = new Point(px, Math.Max(1, (Height - Box.Height) / 2));
        hint.Font = Box.Font; hint.Bounds = Box.Bounds;
    }
    public override string Text { get { return Box.Text; } set { Box.Text = value; } }
}

// 圓角下拉選單 (自己畫，配色跟介面一致；editable = 可以自己打字)
class RoundCombo : RoundPanel
{
    public readonly List<string> Items = new List<string>();
    public event EventHandler SelectedIndexChanged;
    public event EventHandler DropDown;   // 打開清單前 (用來重新讀名單)
    readonly TextBox box = new TextBox { BorderStyle = BorderStyle.None };
    readonly bool editable;
    int sel = -1; bool hot;
    ToolStripDropDown pop;
    public RoundCombo(Color? fill = null, bool editable = false)
    {
        this.editable = editable;
        Radius = 8; Fill = fill ?? Color.White; box.BackColor = Fill; box.ForeColor = Ui.Ink;
        if (!editable) box.Visible = false;   // 只能選：文字自己畫，不出現游標 / 反白
        Controls.Add(box); Cursor = Cursors.Hand;
        box.Enter += (s, e) => { Border = Ui.Blue2; BorderWidth = 1.6f; Invalidate(); };
        box.Leave += (s, e) => { Border = Ui.Line; BorderWidth = 1f; Invalidate(); };
        box.MouseDown += (s, e) => { if (!editable) Toggle(); };
        box.KeyDown += (s, e) => { if (e.KeyCode == Keys.Down && (e.Alt || !editable)) { Toggle(); e.Handled = true; } };
        MouseDown += (s, e) => Toggle();
        MouseEnter += (s, e) => { hot = true; Invalidate(); };
        MouseLeave += (s, e) => { hot = false; Invalidate(); };
    }
    public override string Text { get { return box.Text; } set { box.Text = value ?? ""; sel = Items.IndexOf(box.Text); box.SelectionStart = box.Text.Length; box.SelectionLength = 0; Invalidate(); } }
    public int SelectedIndex
    {
        get { return sel; }
        set { sel = value; box.Text = value >= 0 && value < Items.Count ? Items[value] : (editable ? box.Text : ""); Invalidate(); if (SelectedIndexChanged != null) SelectedIndexChanged(this, EventArgs.Empty); }
    }
    protected override void OnLayout(LayoutEventArgs e)
    {
        base.OnLayout(e);
        int px = Ui.S(9); box.Width = Math.Max(10, Width - px * 2 - Ui.S(18));
        box.Location = new Point(px, Math.Max(1, (Height - box.Height) / 2));
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var g = e.Graphics; g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        if (!editable)
            TextRenderer.DrawText(g, box.Text, Font, new Rectangle(Ui.S(9), 0, Width - Ui.S(36), Height), Ui.Ink,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        // 右側箭頭 (細線 ⌄)
        float cx = Width - Ui.S(16), cy = Height / 2f, w = Ui.S(4);
        bool open = pop != null && pop.Visible;
        using (var pen = new Pen(hot || open ? Ui.Blue3 : Ui.Gray3, 1.6f * Ui.F) { StartCap = System.Drawing.Drawing2D.LineCap.Round, EndCap = System.Drawing.Drawing2D.LineCap.Round })
        {
            if (open) g.DrawLines(pen, new[] { new PointF(cx - w, cy + w / 2), new PointF(cx, cy - w / 2), new PointF(cx + w, cy + w / 2) });
            else g.DrawLines(pen, new[] { new PointF(cx - w, cy - w / 2), new PointF(cx, cy + w / 2), new PointF(cx + w, cy - w / 2) });
        }
    }
    void Toggle()
    {
        if (pop != null && pop.Visible) { pop.Close(); return; }
        if (DropDown != null) DropDown(this, EventArgs.Empty);
        if (Items.Count == 0) return;
        int rowH = Ui.S(30), shown = Math.Min(Items.Count, 9);
        var list = new ComboList(this, rowH) { Size = new Size(Width - 2, rowH * shown + Ui.S(8)) };
        var host = new ToolStripControlHost(list) { Margin = Padding.Empty, Padding = Padding.Empty, AutoSize = false, Size = list.Size };
        pop = new ToolStripDropDown { Padding = Padding.Empty, Margin = Padding.Empty, DropShadowEnabled = true, BackColor = Color.White };
        pop.Renderer = new FlatPopupRenderer();
        pop.Items.Add(host);
        pop.Closed += (s, e) => { Invalidate(); };
        pop.Show(this, new Point(1, Height + Ui.S(3)));
        list.Focus(); Invalidate();
    }
    internal void Pick(int i) { if (pop != null) pop.Close(); SelectedIndex = i; if (editable) { box.Focus(); box.SelectionStart = box.Text.Length; } }

    class FlatPopupRenderer : ToolStripProfessionalRenderer
    {
        protected override void OnRenderToolStripBorder(ToolStripRenderEventArgs e)
        {
            using (var p = new Pen(Ui.Gray2)) e.Graphics.DrawRectangle(p, 0, 0, e.AffectedBounds.Width - 1, e.AffectedBounds.Height - 1);
        }
    }
    // 下拉清單：滑過淺藍、選中深藍白字 (跟 SG / BG 切換鈕同色)
    class ComboList : Control
    {
        readonly RoundCombo owner; readonly int rowH; int hover = -1, top;
        public ComboList(RoundCombo o, int h)
        {
            owner = o; rowH = h; DoubleBuffered = true; BackColor = Color.White; Font = o.Font; Cursor = Cursors.Hand;
            top = Math.Max(0, Math.Min(o.sel - 4, o.Items.Count - 9));
            hover = o.sel;
        }
        int Visible9 { get { return Math.Max(1, (Height - Ui.S(8)) / rowH); } }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            int pad = Ui.S(4);
            for (int k = 0; k < Visible9 && top + k < owner.Items.Count; k++)
            {
                int i = top + k; var r = new Rectangle(pad, pad + k * rowH, Width - pad * 2, rowH - 2);
                bool isSel = i == owner.sel, isHot = i == hover;
                if (isSel || isHot)
                    using (var path = Ui.Round(r, 6 * Ui.F))
                    using (var b = new SolidBrush(isSel ? Ui.Blue3 : Color.FromArgb(234, 238, 245))) g.FillPath(b, path);
                TextRenderer.DrawText(g, owner.Items[i], Font, new Rectangle(r.X + Ui.S(8), r.Y, r.Width - Ui.S(10), r.Height), isSel ? Color.White : Ui.Ink,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
            if (owner.Items.Count > Visible9)   // 捲動條
            {
                float frac = (float)Visible9 / owner.Items.Count, h = Math.Max(Ui.S(20), (Height - pad * 2) * frac);
                float y = pad + (Height - pad * 2 - h) * top / Math.Max(1, owner.Items.Count - Visible9);
                using (var path = Ui.Round(new RectangleF(Width - Ui.S(5), y, Ui.S(3), h), 1.5f * Ui.F)) using (var b = new SolidBrush(Ui.Gray2)) g.FillPath(b, path);
            }
        }
        int RowAt(Point p) { int k = (p.Y - Ui.S(4)) / rowH; return k < 0 || k >= Visible9 || top + k >= owner.Items.Count ? -1 : top + k; }
        protected override void OnMouseMove(MouseEventArgs e) { int h = RowAt(e.Location); if (h != hover) { hover = h; Invalidate(); } }
        protected override void OnMouseLeave(EventArgs e) { hover = -1; Invalidate(); }
        protected override void OnMouseClick(MouseEventArgs e) { int h = RowAt(e.Location); if (h >= 0) owner.Pick(h); }
        protected override void OnMouseWheel(MouseEventArgs e) { top = Math.Max(0, Math.Min(owner.Items.Count - Visible9, top - Math.Sign(e.Delta) * 2)); Invalidate(); }
        protected override bool IsInputKey(Keys k) { return k == Keys.Up || k == Keys.Down || k == Keys.Enter || base.IsInputKey(k); }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Down) hover = Math.Min(owner.Items.Count - 1, hover + 1);
            else if (e.KeyCode == Keys.Up) hover = Math.Max(0, hover - 1);
            else if (e.KeyCode == Keys.Enter && hover >= 0) { owner.Pick(hover); return; }
            if (hover < top) top = hover; if (hover >= top + Visible9) top = hover - Visible9 + 1;
            Invalidate();
        }
    }
}

// SG / BG 切換鈕 (圓角分段)
class Segmented : Control
{
    public string[] Items = { "SG", "BG" }; int sel; public event EventHandler Changed;
    public Segmented()
    {
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
        Cursor = Cursors.Hand; Font = new Font(Ui.FontName, 10f, FontStyle.Bold);
    }
    public string Value
    {
        get { return Items[sel]; }
        set { int i = Array.IndexOf(Items, value); if (i >= 0 && i != sel) { sel = i; Invalidate(); if (Changed != null) Changed(this, EventArgs.Empty); } }
    }
    protected override void OnMouseDown(MouseEventArgs e) { Value = Items[Math.Min(Items.Length - 1, e.X * Items.Length / Math.Max(1, Width))]; }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; g.Clear(Ui.ParentBg(this)); g.SmoothingMode = SmoothingMode.AntiAlias;
        var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
        using (var p = Ui.Round(r, 8 * Ui.F)) { using (var b = new SolidBrush(Ui.Gray1)) g.FillPath(b, p); }
        float w = r.Width / Items.Length, pad = 3 * Ui.F;
        for (int i = 0; i < Items.Length; i++)
        {
            var cell = new RectangleF(r.X + w * i + pad, r.Y + pad, w - pad * 2, r.Height - pad * 2);
            if (i == sel) using (var p = Ui.Round(cell, 6 * Ui.F)) using (var b = new SolidBrush(Ui.Accent)) g.FillPath(b, p);
            TextRenderer.DrawText(g, Items[i], Font, Rectangle.Round(cell), i == sel ? Color.White : Ui.Gray3, i == sel ? Ui.Accent : Ui.Gray1,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
    }
}

class DropCard : Control
{
    public string Title, Hint, FilePath, Badge; public Color Accent = Ui.Accent;
    public bool IsDefault; public string DefaultNote = "";   // 預設檔 → 黃色
    public int TopRightInset;   // 右上角放了其他控制項 (例：廠區切換) 時，預設標籤往左讓位
    static readonly Color Warn = Ui.Yellow2;
    bool hover, dragOver;
    public event Action<string> FileChosen;
    public event Action<string[]> FilesChosen;   // 有訂閱時，一次傳入所有檔案
    public bool Multi; public string DisplayName;
    public string Filter = "所有檔案|*.*";
    static readonly Font TitleFont = new Font(Ui.FontName, 11.5f, FontStyle.Bold), BodyFont = new Font(Ui.FontName, 9.5f), BadgeFont = new Font(Ui.FontName, 10f, FontStyle.Bold);
    public DropCard()
    {
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
        Cursor = Cursors.Hand; AllowDrop = true;
    }
    public static int PreferredHeightFor() { return Ui.S(18) * 2 + TitleFont.Height + Ui.S(10) + BodyFont.Height * 2 + Ui.S(4); }
    protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnDragEnter(DragEventArgs e) { if (e.Data.GetDataPresent(DataFormats.FileDrop)) { e.Effect = DragDropEffects.Copy; dragOver = true; Invalidate(); } }
    protected override void OnDragLeave(EventArgs e) { dragOver = false; Invalidate(); }
    protected override void OnDragDrop(DragEventArgs e)
    {
        dragOver = false; Invalidate();
        var files = e.Data.GetData(DataFormats.FileDrop) as string[];
        if (files == null || files.Length == 0) return;
        if (FilesChosen != null) FilesChosen(files); else if (FileChosen != null) FileChosen(files[0]);
    }
    protected override void OnClick(EventArgs e)
    {
        using (var d = new OpenFileDialog { Filter = Filter, Multiselect = Multi })
            if (d.ShowDialog(FindForm()) == DialogResult.OK)
            { if (FilesChosen != null) FilesChosen(d.FileNames); else if (FileChosen != null) FileChosen(d.FileName); }
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; g.Clear(Ui.ParentBg(this)); g.SmoothingMode = SmoothingMode.AntiAlias;
        bool has = !string.IsNullOrEmpty(FilePath), def = has && IsDefault;
        Color fill = dragOver ? Ui.Blue1 : def ? Ui.Yellow1 : has ? Ui.Green1 : hover ? Color.FromArgb(246, 247, 250) : Color.White;
        Color border = dragOver ? Ui.Blue2 : def ? Ui.Yellow2 : has ? Ui.Green2 : hover ? Ui.Blue1 : Ui.Gray2;
        Color mark = def ? Warn : has ? Ui.Ok : Accent;
        float bw = (has || dragOver ? 1.8f : 1.4f) * Ui.F;
        var r = new RectangleF(bw / 2 + 0.5f, bw / 2 + 0.5f, Width - bw - 1.5f, Height - bw - 1.5f);
        using (var path = Ui.Round(r, 14 * Ui.F))
        {
            using (var b = new SolidBrush(fill)) g.FillPath(b, path);
            using (var pen = new Pen(border, bw)) { if (!has && !dragOver) pen.DashPattern = new float[] { 4, 3 }; g.DrawPath(pen, path); }
        }
        int pad = Ui.S(18);
        int dia = Math.Max(TitleFont.Height, Ui.S(24));
        var circle = new Rectangle(pad, pad, dia, dia);
        using (var b = new SolidBrush(mark)) g.FillEllipse(b, circle);
        TextRenderer.DrawText(g, has ? "✓" : Badge, BadgeFont, circle, Color.White, mark, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        int tagW = 0;
        if (def)
        {
            var tsz = TextRenderer.MeasureText("預設", BadgeFont); tagW = tsz.Width + Ui.S(14);
            var tag = new Rectangle(Width - pad - tagW - TopRightInset, pad + (dia - tsz.Height - Ui.S(4)) / 2, tagW, tsz.Height + Ui.S(4));
            using (var tp = Ui.Round(tag, tag.Height / 2f / Ui.F)) using (var b = new SolidBrush(Warn)) g.FillPath(b, tp);
            TextRenderer.DrawText(g, "預設", BadgeFont, tag, Color.White, Warn, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
        var tRect = new Rectangle(circle.Right + Ui.S(10), pad, Width - circle.Right - Ui.S(10) - pad - TopRightInset - (tagW > 0 ? tagW + Ui.S(6) : 0), dia);
        TextRenderer.DrawText(g, Title, TitleFont, tRect, Ui.Ink, fill, TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
        string l1, l2;
        if (def) { l1 = Path.GetFileName(FilePath); l2 = DefaultNote != "" ? DefaultNote : Path.GetDirectoryName(FilePath); }
        else if (has) { l1 = DisplayName ?? Path.GetFileName(FilePath); l2 = Path.GetDirectoryName(FilePath); }
        else { var parts = Hint.Split(new[] { '\n' }, 2); l1 = parts[0]; l2 = parts.Length > 1 ? parts[1] : ""; }
        int y = pad + dia + Ui.S(10), lh = BodyFont.Height;
        Color c1 = def ? Ui.Yellow3 : has ? Ui.Green3 : Ui.Gray3, c2 = def ? Ui.Yellow3 : has ? Ui.Green2 : Ui.Gray3;
        TextRenderer.DrawText(g, l1, has ? new Font(BodyFont, FontStyle.Bold) : BodyFont, new Rectangle(pad, y, Width - pad * 2, lh), c1, fill, TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
        TextRenderer.DrawText(g, l2, BodyFont, new Rectangle(pad, y + lh + Ui.S(2), Width - pad * 2, lh), c2, fill, TextFormatFlags.PathEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
    }
}

class FlatButton : Button
{
    public Color Base = Ui.Accent, Hover = Color.Empty;
    public FlatButton()
    {
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
        FlatStyle = FlatStyle.Flat; FlatAppearance.BorderSize = 0; ForeColor = Color.White; Cursor = Cursors.Hand;
        Font = new Font(Ui.FontName, 11f, FontStyle.Bold);
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; g.Clear(Ui.ParentBg(this)); g.SmoothingMode = SmoothingMode.AntiAlias;
        Color c = !Enabled ? Ui.Gray1 : ClientRectangle.Contains(PointToClient(Cursor.Position)) ? (Hover.IsEmpty ? ControlPaint.Dark(Base, 0.08f) : Hover) : Base;
        using (var p = Ui.Round(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), 10 * Ui.F)) using (var b = new SolidBrush(c)) g.FillPath(b, p);
        TextRenderer.DrawText(g, Text, Font, ClientRectangle, ForeColor, c, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    }
    protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); Invalidate(); }
    protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); Invalidate(); }
}

// ======================= 主畫面 =======================
class MainForm : Form
{
    DropCard cardPdf, cardCk, cardCtl; Segmented siteSel; bool loadingSettings;
    Segmented cbKind; RoundCombo cbWelder, tbTo; RoundText tbColumn, tbTool, tbProject, tbApply, tbInspect, tbAn2;
    DataGridView grid; TextBox tbLog; FlatButton btnWrite, btnOpen, btnFolder;
    Label lblCtl; LinkLabel lnkUpdate; Updater.Info pendingUpdate; bool updating;
    DrawingInfo drawing; string controlPath, lastOutput, excelPath; bool busy;
    readonly string settingsFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "ChecklistFiller", "settings.txt");
    static readonly Font UiFont = new Font(Ui.FontName, 10f);

    string[] startArgs;
    static int S(float v) { return Ui.S(v); }
    public MainForm(string[] args)
    {
        startArgs = args ?? new string[0];
        using (var g = CreateGraphics()) Ui.F = g.DpiX / 96f;
        Text = "Checklist 填表工具 v" + Program.Version;
        Font = UiFont; AutoScaleMode = AutoScaleMode.None;
        BackColor = Ui.Bg; ClientSize = new Size(S(1060), S(820)); MinimumSize = new Size(S(920), S(720));
        StartPosition = FormStartPosition.CenterScreen; AllowDrop = true; DoubleBuffered = true;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        int fieldH = Math.Max(S(34), UiFont.Height + S(14));
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 6, Padding = new Padding(S(20), S(12), S(20), S(14)), BackColor = Ui.Bg };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, S(50)));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, DropCard.PreferredHeightFor() + S(12)));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, (fieldH + S(10)) * 3 + S(36) + S(14) + S(12) + S(12) + S(10)));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 68));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 32));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, S(60)));
        Controls.Add(root);

        // ---- 標題 ----
        var head = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0) };
        var title = new Label { Text = "Checklist 填表工具", Font = new Font(Ui.FontName, 17f, FontStyle.Bold), ForeColor = Ui.Ink, AutoSize = true, Location = new Point(0, S(4)) };
        var sub = new Label { Text = "拖入單線圖 → 自動讀取管控表 → 輸出 Checklist", ForeColor = Ui.Sub, AutoSize = true };
        head.Controls.Add(title); head.Controls.Add(sub);
        lnkUpdate = new LinkLabel { Text = "v" + Program.Version + "  ·  檢查更新", AutoSize = true, LinkColor = Ui.Blue2, ActiveLinkColor = Ui.Blue3, LinkBehavior = LinkBehavior.HoverUnderline };
        lnkUpdate.LinkClicked += (s, e) => CheckUpdate(true);
        head.Controls.Add(lnkUpdate);
        var lnkFeedback = new LinkLabel { Text = "✉ 問題回饋", AutoSize = true, LinkColor = Ui.Green2, ActiveLinkColor = Ui.Green3, LinkBehavior = LinkBehavior.HoverUnderline };
        lnkFeedback.LinkClicked += (s, e) => ShowFeedback();
        head.Controls.Add(lnkFeedback);
        var lnkWelder = new LinkLabel { Text = "更新焊機", AutoSize = true, LinkColor = Ui.Blue2, ActiveLinkColor = Ui.Blue3, LinkBehavior = LinkBehavior.HoverUnderline };
        var lnkContact = new LinkLabel { Text = "更新設備", AutoSize = true, LinkColor = Ui.Blue2, ActiveLinkColor = Ui.Blue3, LinkBehavior = LinkBehavior.HoverUnderline };
        lnkWelder.LinkClicked += (s, e) => EditRoster(Roster.Welder);
        lnkContact.LinkClicked += (s, e) => EditRoster(Roster.Contact);
        head.Controls.Add(lnkWelder); head.Controls.Add(lnkContact);
        head.Layout += (s, e) =>
        {
            sub.Location = new Point(title.Right + S(14), title.Bottom - sub.Height - S(4));
            lnkUpdate.Location = new Point(head.Width - lnkUpdate.Width - S(2), title.Bottom - lnkUpdate.Height - S(4));
            lnkFeedback.Location = new Point(lnkUpdate.Left - lnkFeedback.Width - S(18), lnkUpdate.Top);
            lnkContact.Location = new Point(lnkFeedback.Left - lnkContact.Width - S(18), lnkUpdate.Top);
            lnkWelder.Location = new Point(lnkContact.Left - lnkWelder.Width - S(14), lnkUpdate.Top);
        };
        root.Controls.Add(head, 0, 0);

        // ---- 三張拖放卡 ----
        var cards = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, Margin = new Padding(0) };
        for (int i = 0; i < 3; i++) cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33f));
        cardPdf = new DropCard { Badge = "1", Title = "單線圖 (PDF / 繪圖Excel)", Hint = "拖入或點擊選擇\nSG / BG 單線圖 PDF，或繪圖用 Excel", Dock = DockStyle.Fill, Margin = new Padding(0, S(4), S(8), S(6)), Filter = "單線圖 PDF / 繪圖 Excel|*.pdf;*.xlsx;*.xlsm" };
        cardCk = new DropCard { Badge = "2", Title = "Checklist 範本", Hint = "沒有母版\n拖入空白 Checklist 設為預設檔", DefaultNote = "內建母版，拖入可更換", Dock = DockStyle.Fill, Margin = new Padding(S(4), S(4), S(4), S(6)), Filter = "Checklist|*.xlsx;*.xlsm" };
        cardCtl = new DropCard { Badge = "3", Title = "工程管控表", Hint = "找不到預設管控表，請拖入\n" + ControlTable.Dir, DefaultNote = "自動讀取最新版，拖入可改用其他檔案", Dock = DockStyle.Fill, Margin = new Padding(S(8), S(4), 0, S(6)), Filter = "工程管控表|*.xlsx;*.xlsm" };
        cardPdf.Multi = true;
        cardPdf.FilesChosen += fs => RouteFiles(fs);
        cardCk.FileChosen += f => SetChecklist(f);
        var ckMenu = new ContextMenuStrip();
        ckMenu.Items.Add("恢復內建母版 (目前類型)", null, (s, e) => UseMaster(true));
        ckMenu.Items.Add("另存母版到…", null, (s, e) =>
        {
            string key = Master.KeyFor(Kind, PreHookUp());
            string m = Master.Extract(key); if (m == null) return;
            using (var d = new SaveFileDialog { FileName = Master.DisplayName(key), Filter = "Excel|*.xlsx" })
                if (d.ShowDialog(this) == DialogResult.OK) { File.Copy(m, d.FileName, true); File.SetAttributes(d.FileName, FileAttributes.Normal); Log("母版已另存：" + d.FileName); }
        });
        cardCk.ContextMenuStrip = ckMenu;
        siteSel = new Segmented { Items = ControlTable.Sites, Font = new Font(Ui.FontName, 8.5f, FontStyle.Bold), Size = new Size(S(96), S(26)) };
        cardCtl.Controls.Add(siteSel);
        cardCtl.TopRightInset = siteSel.Width + S(8);
        cardCtl.Resize += (s, e) => siteSel.Location = new Point(cardCtl.Width - siteSel.Width - S(16), S(16));
        siteSel.Changed += (s, e) => OnSiteChanged();
        cardCtl.FileChosen += f => { ResetOutput(); controlPath = f; cardCtl.FilePath = f; cardCtl.IsDefault = false; cardCtl.Invalidate(); RunLookup(); };
        cards.Controls.Add(cardPdf, 0, 0); cards.Controls.Add(cardCk, 1, 0); cards.Controls.Add(cardCtl, 2, 0);
        root.Controls.Add(cards, 0, 1);

        // ---- 欄位 ----
        var box = new RoundPanel { Dock = DockStyle.Fill, Radius = 14, Margin = new Padding(0, S(4), 0, S(8)), Padding = new Padding(S(14), S(14), S(16), S(12)) };
        var fl = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 6, RowCount = 5, BackColor = Color.White };
        fl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(84))); fl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30));
        fl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(84))); fl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30));
        fl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(140))); fl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        for (int i = 0; i < 3; i++) fl.RowStyles.Add(new RowStyle(SizeType.Absolute, fieldH + S(10)));
        fl.RowStyles.Add(new RowStyle(SizeType.Absolute, S(36)));
        fl.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        cbKind = new Segmented { Dock = DockStyle.Fill };
        tbColumn = new RoundText(); tbTool = new RoundText(); tbProject = new RoundText(); tbApply = new RoundText(); tbInspect = new RoundText();
        tbAn2 = new RoundText { Text = "4HR" };
        tbTo = new RoundCombo(Ui.Yellow1, true);   // 設備負責人：依單線圖 AREA/DEPT 列出可選的人，也可以自己打
        tbApply.Box.ForeColor = tbInspect.Box.ForeColor = Ui.Ink;
        AddField(fl, 0, 0, "類型", cbKind); AddField(fl, 2, 0, "機台碼", tbTool); AddField(fl, 4, 0, "工程名稱 Project", tbProject);
        AddField(fl, 0, 1, "申請日期", tbApply); AddField(fl, 2, 1, "會勘日期", tbInspect); AddField(fl, 4, 1, "AN2 source", tbAn2);
        AddField(fl, 4, 2, "設備負責人/分機", tbTo);
        AddField(fl, 0, 2, "柱位", tbColumn);
        cbWelder = new RoundCombo(Ui.Yellow1);
        FillWelders();
        cbWelder.SelectedIndexChanged += (s, e) => { if (!loadingSettings) SaveSettings(); };
        AddField(fl, 2, 2, "焊機廠商", cbWelder);
        FillContacts(null);   // 還沒有單線圖 → 先列出全部人選
        // 每次打開選單都重新讀 S 槽的名單 Excel (別人或自己直接改 Excel 也會馬上看到)
        cbWelder.DropDown += (s, e) => FillWelders();
        tbTo.DropDown += (s, e) => FillContacts(drawing != null && drawing.Area != "" ? drawing.Area : (lastCtl != null ? lastCtl.Area : null), true);
        lblCtl = new Label { Dock = DockStyle.Fill, ForeColor = Ui.Sub, TextAlign = ContentAlignment.MiddleLeft, Font = new Font(Ui.FontName, 8.5f), Text = "申請日期 = PRE HOOK UP 會勘日　　會勘日期 = 主機台/附屬設備 會勘日　　焊機廠商 = 依廠商填焊機序號 (灰字)\n設備負責人 = 依單線圖 AREA/DEPT 列出設備人選 (填「設備/設備電話」)，也可以自己打", Margin = new Padding(S(6), 0, 0, 0) };
        fl.Controls.Add(lblCtl, 0, 3); fl.SetColumnSpan(lblCtl, 6);
        box.Controls.Add(fl);
        root.Controls.Add(box, 0, 2);
        cbKind.Changed += (s, e) => OnKindChanged();
        tbApply.Box.TextChanged += (s, e) => RefreshCkCard();   // PRE HOOK UP 日期決定母版版本
        tbTool.Box.TextChanged += (s, e) => { if (!busy) tbProject.Text = Engine.ProjectName(tbTool.Text.Trim(), Kind); };
        // 手動輸入機台碼後，直接到管控表抓日期
        string toolAtEnter = "";
        tbTool.Box.Enter += (s, e) => toolAtEnter = tbTool.Text;
        tbTool.Box.Leave += (s, e) => { if (tbTool.Text.Trim() != "" && tbTool.Text != toolAtEnter) { lastCtl = null; RunLookup(); } };
        tbTool.Box.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; toolAtEnter = tbTool.Text; lastCtl = null; RunLookup(); } };

        // ---- 表格 ----
        grid = new DataGridView
        {
            Dock = DockStyle.Fill, BackgroundColor = Color.White, BorderStyle = BorderStyle.None, AllowUserToAddRows = true, AllowUserToDeleteRows = true,
            RowHeadersWidth = S(30), AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, SelectionMode = DataGridViewSelectionMode.CellSelect,
            EnableHeadersVisualStyles = false, ColumnHeadersHeight = Math.Max(S(36), UiFont.Height + S(14)), ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            GridColor = Ui.Gray1, CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None, RowHeadersBorderStyle = DataGridViewHeaderBorderStyle.None
        };
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.White;
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Ui.Sub;
        grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.White;
        grid.ColumnHeadersDefaultCellStyle.Font = new Font(Ui.FontName, 9.5f, FontStyle.Bold);
        grid.RowHeadersDefaultCellStyle.BackColor = Color.White;
        grid.DefaultCellStyle.Font = new Font(Ui.FontName, 10f);
        grid.DefaultCellStyle.ForeColor = Ui.Ink;
        grid.DefaultCellStyle.SelectionBackColor = Ui.Blue1;
        grid.DefaultCellStyle.SelectionForeColor = Ui.Ink;
        grid.DefaultCellStyle.Padding = new Padding(S(4), 0, S(4), 0);
        grid.RowTemplate.Height = Math.Max(S(32), UiFont.Height + S(12));
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "gas", HeaderText = "氣體名稱 Gas Type", FillWeight = 16 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "take", HeaderText = "VMB stick Take-off No.", FillWeight = 22 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "comp", HeaderText = "Component", FillWeight = 16 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "floor", HeaderText = "樓層", FillWeight = 7 });
        var heat = new DataGridViewComboBoxColumn { Name = "heat", HeaderText = "加熱帶(Y/NA)", FillWeight = 10, FlatStyle = FlatStyle.Flat, DisplayStyle = DataGridViewComboBoxDisplayStyle.Nothing };
        heat.Items.AddRange("Y", "NA"); grid.Columns.Add(heat);
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "method", HeaderText = "氣體工法(參考)", FillWeight = 14, ReadOnly = true });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "press", HeaderText = "壓力", FillWeight = 13, ReadOnly = true });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "flow", HeaderText = "流量", FillWeight = 13, ReadOnly = true });
        foreach (DataGridViewColumn c in grid.Columns) if (c.ReadOnly) c.DefaultCellStyle.ForeColor = Ui.Gray3;
        grid.DataError += (s, e) => { e.ThrowException = false; };
        grid.CellEndEdit += (s, e) =>
        {
            if (e.ColumnIndex == 0 && e.RowIndex >= 0)
            {
                var r = grid.Rows[e.RowIndex]; string m = MethodTable.Lookup(Convert.ToString(r.Cells["gas"].Value));
                r.Cells["method"].Value = m ?? "(未列於工法表)";
                r.Cells["heat"].Value = MethodTable.IsHeat(m) ? "Y" : "NA";
            }
        };
        var gridBox = new RoundPanel { Dock = DockStyle.Fill, Radius = 14, Margin = new Padding(0, 0, 0, S(8)), Padding = new Padding(S(8), S(8), S(8), S(10)) };
        gridBox.Controls.Add(grid);
        root.Controls.Add(gridBox, 0, 3);

        tbLog = new TextBox { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, BackColor = Color.White, ForeColor = Ui.Gray3, BorderStyle = BorderStyle.None, Font = new Font(Ui.FontName, 9.5f) };
        var logBox = new RoundPanel { Dock = DockStyle.Fill, Radius = 14, Margin = new Padding(0), Padding = new Padding(S(14), S(10), S(8), S(10)) };
        logBox.Controls.Add(tbLog);
        root.Controls.Add(logBox, 0, 4);

        // ---- 按鈕 ----
        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(0, S(10), 0, 0), Margin = new Padding(0) };
        btnWrite = new FlatButton { Text = "輸出檔案", Base = Ui.Blue2, Hover = Ui.Blue3, Size = new Size(S(170), S(44)), Margin = new Padding(S(10), 0, 0, 0) };
        btnOpen = new FlatButton { Text = "開啟檔案", Size = new Size(S(128), S(44)), Base = Ui.Green2, Hover = Ui.Green3, Enabled = false, Margin = new Padding(S(10), 0, 0, 0) };
        btnFolder = new FlatButton { Text = "開啟資料夾", Size = new Size(S(128), S(44)), Base = Ui.Gray3, Hover = Color.FromArgb(52, 61, 64), Enabled = false, Margin = new Padding(S(10), 0, 0, 0) };
        btnWrite.Click += (s, e) => DoWrite();
        btnOpen.Click += (s, e) => { if (File.Exists(lastOutput)) System.Diagnostics.Process.Start(lastOutput); };
        btnFolder.Click += (s, e) => { if (File.Exists(lastOutput)) System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + lastOutput + "\""); };
        bar.Controls.Add(btnWrite); bar.Controls.Add(btnOpen); bar.Controls.Add(btnFolder);
        // 左下角：刪除此列 (紅) / 清除資料 (黃)，作用在已開啟的 Excel
        var btnClear = new FlatButton { Text = "刪除此列", Size = new Size(S(128), S(44)), Base = Ui.Red1, Hover = Ui.Red2, Margin = new Padding(0) };
        btnClear.Click += (s, e) => ExcelRowAction(true);
        var btnWipe = new FlatButton { Text = "清除資料", Size = new Size(S(128), S(44)), Base = Ui.Yellow2, Hover = Ui.Yellow3, Margin = new Padding(0) };
        btnWipe.Click += (s, e) => ExcelRowAction(false);
        var tip = new ToolTip();
        tip.SetToolTip(btnClear, "在 Excel 選取要刪除的列後按這裡：\n整列刪除，下面往上移；表格少於第 26 列時在下面補回空白列");
        tip.SetToolTip(btnWipe, "在 Excel 選取列後按這裡：\n該列恢復成母版的空白內容 (不刪列)");
        var left = new Panel { Dock = DockStyle.Left, Width = S(128) * 2 + S(10) + S(12), Margin = new Padding(0) };
        btnClear.Location = new Point(0, S(10)); btnWipe.Location = new Point(S(128) + S(10), S(10));
        left.Controls.Add(btnClear); left.Controls.Add(btnWipe);
        var barWrap = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0) };
        barWrap.Controls.Add(bar); barWrap.Controls.Add(left);
        root.Controls.Add(barWrap, 0, 5);

        // 整個視窗都可拖放
        DragEnter += (s, e) => { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy; };
        DragDrop += (s, e) => { var fs = e.Data.GetData(DataFormats.FileDrop) as string[]; if (fs != null) RouteFiles(fs); };
        foreach (Control c in new Control[] { grid, tbLog, box, fl, head, gridBox, logBox })
        {
            c.AllowDrop = true;
            c.DragEnter += (s, e) => { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy; };
            c.DragDrop += (s, e) => { var fs = e.Data.GetData(DataFormats.FileDrop) as string[]; if (fs != null) RouteFiles(fs); };
        }

        Load += (s, e) => Startup();
        FormClosing += (s, e) => SaveSettings();
    }

    string Kind { get { return cbKind.Value; } }

    // ---- 設備負責人：名單 (S 槽共用) 每人有「製程區」+「機台類型」；依 AREA/DEPT 含哪個製程區來挑 ----
    // 對不到任何製程區 (或沒有 AREA/DEPT) → 列出全部 (含主辦)
    static string Norm(string s) { return System.Text.RegularExpressions.Regex.Replace((s ?? "").ToUpperInvariant(), @"[\s_\-]", ""); }
    public static List<string> MatchedAreas(string area)
    {
        var all = Roster.Load(Roster.Contact, ControlTable.Site).Where(e => !e.Hidden).ToList();
        string a = Norm(area);
        if (a == "") return new List<string>();
        return all.Select(e => e.Area).Where(x => x != "" && x != "主辦" && a.Contains(Norm(x))).Distinct().ToList();
    }
    public static List<string> ContactList(string area)
    {
        var all = Roster.Load(Roster.Contact, ControlTable.Site).Where(e => !e.Hidden).ToList();
        var hit = MatchedAreas(area);
        return all.Where(e => hit.Count == 0 || hit.Contains(e.Area)).Select(e => e.Display).ToList();
    }
    // 「更新焊機」「更新設備」：編輯目前廠區的名單，關掉後主頁選單跟著更新
    void EditRoster(string kind)
    {
        using (var f = new RosterForm(kind, ControlTable.Site, this))
        {
            f.ShowDialog(this);
            if (!f.Changed) return;
            if (kind == Roster.Welder) FillWelders();
            else FillContacts(drawing != null && drawing.Area != "" ? drawing.Area : (lastCtl != null ? lastCtl.Area : null));
            Log("已更新 " + ControlTable.Site + " 的" + (kind == Roster.Welder ? "焊機" : "設備負責人") + "名單");
        }
    }

    void FillContacts(string area) { FillContacts(area, false); }
    void FillContacts(string area, bool quiet)
    {
        var hit = MatchedAreas(area);
        var list = ContactList(area);
        string cur = tbTo.Text;
        tbTo.Items.Clear();
        foreach (var x in list) tbTo.Items.Add(x);
        if (!list.Contains(cur)) tbTo.Text = "";
        if (quiet) return;
        if (list.Count == 0) { Log(ControlTable.Site + " 的設備人選名單是空的，可以用右上角「更新設備」新增，或直接輸入"); return; }
        if (!string.IsNullOrEmpty(area)) Log("AREA/DEPT：" + area + (hit.Count == 0 ? " (對不到製程區，列出全部人選)" : " → 製程區：" + string.Join("、", hit)));
    }

    // 焊機廠商 → 焊機序號：名單依廠區存在本機，「更新焊機」可新增 / 隱藏 (隱藏的不列出)
    static KeyValuePair<string, string>[] Welders { get { return Roster.Load(Roster.Welder, ControlTable.Site).Where(e => !e.Hidden).Select(e => new KeyValuePair<string, string>(e.Name, e.Value)).ToArray(); } }
    void FillWelders()
    {
        string cur = cbWelder.SelectedIndex > 0 && cbWelder.SelectedIndex - 1 < lastWelders.Length ? lastWelders[cbWelder.SelectedIndex - 1].Key : null;
        lastWelders = Welders;
        cbWelder.Items.Clear(); cbWelder.Items.Add("(不填)");
        foreach (var w in lastWelders) cbWelder.Items.Add(w.Key + "：" + w.Value);
        int wi = cur == null ? -1 : Array.FindIndex(lastWelders, w => w.Key == cur);
        bool l = loadingSettings; loadingSettings = true; cbWelder.SelectedIndex = wi < 0 ? 0 : wi + 1; loadingSettings = l;
    }
    KeyValuePair<string, string>[] lastWelders = new KeyValuePair<string, string>[0];
    string WelderSerial { get { int i = cbWelder.SelectedIndex; return i <= 0 ? "" : Welders[i - 1].Value; } }

    void AddField(TableLayoutPanel t, int col, int row, string label, Control c)
    {
        var l = new Label { Text = label, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleRight, ForeColor = Ui.Sub, Margin = new Padding(0, 0, S(8), 0) };
        c.Dock = DockStyle.Fill; c.Margin = new Padding(0, S(5), S(14), S(5));
        t.Controls.Add(l, col, row); t.Controls.Add(c, col + 1, row);
    }

    // ---- 問題回饋：寫進 S 槽共用回饋檔 (同一個檔案一直往下加，編號 1. 2. 3. …) ----
    // TODO：回饋檔位置待提供，填好後就會啟用
    public const string FeedbackFile = @"S:\9999-暫存區(每月1號全面刪除)\明澤\Checklist填表工具回饋.txt";   // 注意：暫存區每月 1 號清空
    void ShowFeedback()
    {
        using (var f = new Form { Text = "問題回饋", StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog, MinimizeBox = false, MaximizeBox = false, ClientSize = new Size(S(520), S(380)), BackColor = Ui.Bg, Font = Font })
        {
            var lb = new Label { Text = "遇到什麼問題 / 想要什麼功能？(寫越具體越好，例：哪台機台、哪一欄填錯)", AutoSize = false, Location = new Point(S(14), S(12)), Size = new Size(S(492), S(36)), ForeColor = Ui.Ink };
            var tb = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical, Location = new Point(S(14), S(50)), Size = new Size(S(492), S(200)), AcceptsReturn = true };
            var ck = new CheckBox { Text = "附上目前畫面資料 (機台碼、類型、日期、最後幾行紀錄)", Checked = true, AutoSize = true, Location = new Point(S(14), S(260)), ForeColor = Ui.Sub };
            var note = new Label { Text = "按「送出」會寫進 S 槽的共用回饋檔 (不用登入)，之後統一整理處理。", AutoSize = false, Location = new Point(S(14), S(284)), Size = new Size(S(492), S(48)), ForeColor = Ui.Sub };
            var ok = new Button { Text = "送出", Location = new Point(S(330), S(340)), Size = new Size(S(84), S(30)), DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "取消", Location = new Point(S(422), S(340)), Size = new Size(S(84), S(30)), DialogResult = DialogResult.Cancel };
            f.Controls.AddRange(new Control[] { lb, tb, ck, note, ok, cancel });
            f.CancelButton = cancel;
            if (f.ShowDialog(this) != DialogResult.OK || tb.Text.Trim() == "") return;
            var body = new StringBuilder();
            foreach (var l in tb.Text.Trim().Replace("\r", "").Split('\n')) body.AppendLine("    " + l);
            if (ck.Checked)
            {
                body.AppendLine("    〔" + Kind + "｜機台碼 " + tbTool.Text + "｜申請 " + tbApply.Text + "｜會勘 " + tbInspect.Text + "｜" + ControlTable.Site + "〕");
                var lines = tbLog.Lines.Where(x => x.Trim() != "").ToArray();
                foreach (var l in lines.Skip(Math.Max(0, lines.Length - 5))) body.AppendLine("    > " + l);
            }
            string head = DateTime.Now.ToString("yyyy/MM/dd HH:mm") + "｜v" + Program.Version + "｜" + Environment.UserName;
            if (FeedbackFile == "")
            {
                try { Clipboard.SetText(head + Environment.NewLine + body); } catch { }
                MessageBox.Show(this, "回饋檔的位置還沒設定，內容已複製到剪貼簿，請先貼給負責人。", Text);
                return;
            }
            try
            {
                int no = AppendFeedback(FeedbackFile, head, body.ToString());
                Log("已送出問題回饋 (第 " + no + " 筆)：" + FeedbackFile);
                MessageBox.Show(this, "已送出，這是第 " + no + " 筆回饋，謝謝！", Text);
            }
            catch (Exception ex)
            {
                try { Clipboard.SetText(head + Environment.NewLine + body); } catch { }
                MessageBox.Show(this, "寫入回饋檔失敗：" + ex.Message + "\n內容已複製到剪貼簿。", Text);
            }
        }
    }
    // 回饋檔：編號接著最後一筆往下 (1. 2. 3. …)；別人正在寫時重試幾次
    static int AppendFeedback(string path, string head, string body)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        for (int attempt = 0; ; attempt++)
        {
            try
            {
                using (var fs = new FileStream(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.Read))
                {
                    string old; using (var rd = new StreamReader(fs, Encoding.UTF8, true, 4096, true)) old = rd.ReadToEnd();
                    int no = 1;
                    foreach (Match m in Regex.Matches(old, @"(?m)^(\d+)\. ")) no = Math.Max(no, int.Parse(m.Groups[1].Value) + 1);
                    string text = (old.Length > 0 && !old.EndsWith("\n") ? Environment.NewLine : "") + no + ". " + head + Environment.NewLine + body + Environment.NewLine;
                    fs.Seek(0, SeekOrigin.End);
                    if (fs.Length == 0) { var bom = Encoding.UTF8.GetPreamble(); fs.Write(bom, 0, bom.Length); }
                    var bytes = new UTF8Encoding(false).GetBytes(text.Replace("\r\n", "\n").Replace("\n", "\r\n"));
                    fs.Write(bytes, 0, bytes.Length);
                    return no;
                }
            }
            catch (IOException) { if (attempt >= 5) throw; System.Threading.Thread.Sleep(400); }
        }
    }

    void Log(string s) { tbLog.AppendText(DateTime.Now.ToString("HH:mm:ss") + "  " + s + Environment.NewLine); }

    // ---- 自動更新 ----
    void CheckUpdate(bool manual)
    {
        if (updating) return;
        if (pendingUpdate != null) { AskUpdate(pendingUpdate); return; }
        if (manual) { lnkUpdate.Text = "檢查更新中…"; RelayoutLink(); }
        new System.Threading.Thread(() =>
        {
            Updater.Info info = null; string err = null;
            try { info = Updater.Fetch(); } catch (Exception ex) { err = ex.Message; }
            try
            {
                BeginInvoke((MethodInvoker)(() =>
                {
                    if (info != null && Updater.IsNewer(info.Version, Program.Version))
                    {
                        pendingUpdate = info;
                        lnkUpdate.Text = "▲ 有新版 v" + info.Version + "，點此更新"; lnkUpdate.LinkColor = Ui.Yellow2; RelayoutLink();
                        Log("發現新版本 v" + info.Version + (string.IsNullOrEmpty(info.Notes) ? "" : "：" + info.Notes.Replace("\n", " / ")));
                        AskUpdate(info);
                    }
                    else
                    {
                        lnkUpdate.Text = "v" + Program.Version + "  ·  檢查更新"; RelayoutLink();
                        if (manual) { if (err != null) { Log("⚠ 檢查更新失敗：" + err); MessageBox.Show(this, "無法連線到更新伺服器：\n" + err, Text); } else { Log("已是最新版本 v" + Program.Version); MessageBox.Show(this, "已是最新版本 v" + Program.Version, Text); } }
                    }
                }));
            }
            catch { }
        }) { IsBackground = true }.Start();
    }
    void RelayoutLink() { lnkUpdate.Parent.PerformLayout(); }
    void AskUpdate(Updater.Info info)
    {
        string msg = "發現新版本 v" + info.Version + "（目前 v" + Program.Version + "）" + (string.IsNullOrEmpty(info.Notes) ? "" : "\n\n" + info.Notes) + "\n\n要立即更新並重新啟動嗎？";
        if (MessageBox.Show(this, msg, "自動更新", MessageBoxButtons.YesNo, MessageBoxIcon.Information) != DialogResult.Yes) return;
        updating = true; Cursor = Cursors.WaitCursor;
        try { SaveSettings(); Updater.Apply(info, Log); }
        catch (Exception ex)
        {
            updating = false; Cursor = Cursors.Default;
            Log("✖ 更新失敗：" + ex.Message);
            MessageBox.Show(this, "更新失敗：" + ex.Message + "\n\n可手動下載：\n" + Updater.ReleaseUrl + info.File, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    void Startup()
    {
        Updater.Cleanup();
        MethodTable.LoadBuiltin();
        try
        {
            string exeDir = Path.GetDirectoryName(Application.ExecutablePath);
            var mf = Directory.GetFiles(exeDir, "*氣體工法*.xls*").FirstOrDefault(f => !Path.GetFileName(f).StartsWith("~$"));
            if (mf != null) MethodTable.LoadXlsx(mf);
        }
        catch (Exception ex) { Log("讀取氣體工法表失敗，改用內建：" + ex.Message); }
        Log("氣體工法表：" + MethodTable.Source + " (" + MethodTable.Map.Count + " 種氣體)");
        LoadSettings();
        System.Threading.ThreadPool.QueueUserWorkItem(_ => Roster.EnsureShared(m => { try { BeginInvoke((MethodInvoker)(() => Log(m))); } catch { } }));   // S 槽還沒有共用名單就建立
        FindDefaultControlAsync();
        ShowWhatsNew();
        CheckUpdate(false);
        // 拖檔案到 exe 圖示上開啟
        RouteFiles(startArgs.Where(File.Exists).ToArray());
    }

    // 每種表單 (SG / BG / NG) 各自的自訂範本；沒有就用內建母版
    readonly Dictionary<string, string> customTpl = new Dictionary<string, string>();
    // PRE HOOK UP 日期 = 申請日期欄
    DateTime? PreHookUp() { bool bad; return ParseDate(tbApply.Text, out bad); }
    string TemplateFor(string kind) { return TemplateFor(kind, PreHookUp()); }
    string TemplateFor(string kind, DateTime? pre)
    {
        string c; if (customTpl.TryGetValue(kind, out c) && !string.IsNullOrEmpty(c) && File.Exists(c)) return c;
        return Master.Extract(Master.KeyFor(kind, pre));
    }
    static string KindName(string k) { return k == "BG" ? "Bulk Gas" : k == "NG" ? "Natural Gas" : k == "BA" ? "Breathe Air" : "Special Gas"; }
    void RefreshCkCard()
    {
        try
        {
            string k = Kind, c; bool custom = customTpl.TryGetValue(k, out c) && !string.IsNullOrEmpty(c) && File.Exists(c);
            var pre = PreHookUp();
            cardCk.Title = "Checklist 範本 (" + k + ")";
            cardCk.FilePath = TemplateFor(k, pre); cardCk.IsDefault = !string.IsNullOrEmpty(cardCk.FilePath);
            cardCk.DisplayName = custom ? null : "內建 " + KindName(k) + " 母版 " + Master.VersionOf(Master.KeyFor(k, pre));
            cardCk.DefaultNote = custom ? "自訂範本，拖入可更換 (右鍵可恢復母版)"
                : (pre == null ? "依 PRE HOOK UP 日期選版本 (目前無日期→最新版)" : "依 PRE HOOK UP " + pre.Value.ToString("yyyy/MM/dd") + " 選版本");
            cardCk.Invalidate();
            // SG：V1 / V2 母版的 AN2 source 是 24HR，V3 是 4HR (只改預設值，手動改過的不動)
            if (k == "SG" && (tbAn2.Text == "4HR" || tbAn2.Text == "24HR" || tbAn2.Text == ""))
            {
                string ver; Master.KindOfFile(cardCk.FilePath, out ver); int vn;
                tbAn2.Text = int.TryParse((ver ?? "").TrimStart('V', 'v'), out vn) && vn < 3 ? "24HR" : "4HR";
            }
        }
        catch (Exception ex) { Log("✖ 母版載入失敗：" + ex.Message); }
    }

    // ---- 更新後顯示「這版更新了什麼」(內容來自編譯時嵌入的 version.txt) ----
    string lastRunVersion;
    void ShowWhatsNew()
    {
        if (lastRunVersion == null || lastRunVersion == Program.Version) { if (lastRunVersion == null) SaveSettings(); return; }   // 第一次使用不顯示
        string notes = "";
        try
        {
            using (var st = System.Reflection.Assembly.GetExecutingAssembly().GetManifestResourceStream("version.txt"))
            using (var r = new StreamReader(st, Encoding.UTF8))
            {
                var lines = r.ReadToEnd().Replace("\r", "").Split('\n'.ToString().ToCharArray()).Skip(2).Where(l => l.Trim() != "").Select(l => "• " + l.Trim());
                notes = string.Join("\n", lines);
            }
        }
        catch { }
        Log("已更新到 v" + Program.Version + " (原本 " + (lastRunVersion == "舊版" ? "舊版" : "v" + lastRunVersion) + ")" + (notes == "" ? "" : "：" + notes.Replace("\n", " ")));
        lastRunVersion = Program.Version; SaveSettings();
        BeginInvoke((MethodInvoker)(() => MessageBox.Show(this, "已更新到 v" + Program.Version + "\n\n這版更新了：\n" + (notes == "" ? "(無說明)" : notes), "更新完成", MessageBoxButtons.OK, MessageBoxIcon.Information)));
    }

    void LoadSettings()
    {
        try
        {
            var vals = new Dictionary<string, string>();
            if (File.Exists(settingsFile))
                foreach (var line in File.ReadAllLines(settingsFile, Encoding.UTF8))
                {
                    int i = line.IndexOf('='); if (i < 0) continue;
                    vals[line.Substring(0, i)] = line.Substring(i + 1);
                }
            string v;
            if (vals.TryGetValue("to", out v)) tbTo.Text = v;
            if (vals.TryGetValue("welder", out v)) { int wi = Array.FindIndex(Welders, w => w.Key == v); loadingSettings = true; cbWelder.SelectedIndex = wi < 0 ? 0 : wi + 1; loadingSettings = false; }
            if (vals.TryGetValue("site", out v) && ControlTable.Sites.Contains(v)) { ControlTable.Site = v; loadingSettings = true; siteSel.Value = v; loadingSettings = false; }
            if (vals.TryGetValue("lastver", out v)) lastRunVersion = v;
            else if (File.Exists(settingsFile)) lastRunVersion = "舊版";   // v4.3 以前沒有記錄版本
            // 舊版設定 (checklist= / master=) 視為 SG
            if (vals.TryGetValue("checklist", out v) && !vals.ContainsKey("checklist_SG")) vals["checklist_SG"] = v;
            if (vals.TryGetValue("master", out v) && !vals.ContainsKey("master_SG")) vals["master_SG"] = v;
            foreach (var k in Master.Kinds)
            {
                string custom, sig;
                vals.TryGetValue("checklist_" + k, out custom); vals.TryGetValue("master_pack", out sig);
                if (string.IsNullOrEmpty(custom) || !File.Exists(custom) || Master.IsMaster(custom)) continue;
                // 程式內建的母版換新了 → 自訂範本作廢，改用新母版
                if (Master.Available(k) && sig != Master.Signature())
                    Log("⚠ 內建 " + k + " 母版已更新，改用新母版 (原本的自訂範本：" + Path.GetFileName(custom) + "；要用它請再拖入一次)");
                else { customTpl[k] = custom; Log(k + " Checklist 使用自訂範本：" + Path.GetFileName(custom) + "　※ 右鍵卡片可恢復母版"); }
            }
        }
        catch { }
        RefreshCkCard();
    }

    // 目前類型改回內建母版
    void UseMaster(bool save)
    {
        customTpl.Remove(Kind);
        RefreshCkCard();
        Log(Kind + " Checklist：改用內建母版");
        if (save) SaveSettings();
    }
    void SaveSettings()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(settingsFile));
            var lines = new List<string> { "to=" + tbTo.Text.Replace("\n", " ").Replace("\r", "") };
            foreach (var k in Master.Kinds)
            {
                string c; customTpl.TryGetValue(k, out c);
                lines.Add("checklist_" + k + "=" + (c ?? ""));
            }
            lines.Add("master_pack=" + Master.Signature());
            lines.Add("site=" + ControlTable.Site);
            lines.Add("welder=" + (cbWelder.SelectedIndex <= 0 ? "" : Welders[cbWelder.SelectedIndex - 1].Key));
            lines.Add("lastver=" + Program.Version);
            File.WriteAllLines(settingsFile, lines, Encoding.UTF8);
        }
        catch { }
    }

    // 換了單線圖 / 範本 / 管控表 → 「開啟檔案」「開啟資料夾」回到還沒輸出的狀態
    void ResetOutput()
    {
        lastOutput = null;
        btnOpen.Enabled = btnFolder.Enabled = false; btnOpen.Invalidate(); btnFolder.Invalidate();
    }

    void RouteFile(string f)
    {
        ResetOutput();
        string ext = Path.GetExtension(f).ToLowerInvariant();
        if (ext == ".pdf") { LoadDrawing(f); return; }
        if (ext != ".xlsx" && ext != ".xlsm") { Log("不支援的檔案：" + Path.GetFileName(f)); return; }
        try
        {
            if (Path.GetFileName(f).Contains("氣體工法")) { MethodTable.LoadXlsx(f); Log("氣體工法表：" + MethodTable.Source + " (" + MethodTable.Map.Count + " 種)"); RefreshHeat(); return; }
            var x = new XlsxReader(f);
            if (x.SheetNames.Any(n => n.ToLowerInvariant().Contains("supervisor"))) { SetChecklist(f); return; }
            if (TumsExcel.IsTums(x)) { LoadExcelDrawing(f, null); return; }
            if (x.SheetNames.Any(n => n.ToUpperInvariant().Contains("HOOK UP") || n.Contains("FSR"))) { controlPath = f; cardCtl.FilePath = f; cardCtl.IsDefault = false; cardCtl.Invalidate(); RunLookup(); return; }
            Log("無法判斷檔案用途：" + Path.GetFileName(f));
        }
        catch (Exception ex) { Log("讀取失敗：" + ex.Message); }
    }

    // 拖入 Checklist：依 Title 頁判斷是 SG / BG / NG 表單，設為該類型的自訂範本
    void SetChecklist(string f)
    {
        ResetOutput();
        string k = Master.KindOfFile(f);
        customTpl[k] = f;
        Log("已設定 " + k + " (" + KindName(k) + ") 的 Checklist 範本：" + Path.GetFileName(f));
        RefreshCkCard(); SaveSettings();
    }

    // 一次拖入多個檔案：非 PDF 先處理，所有 PDF 合併成同一份單線圖
    void RouteFiles(string[] files)
    {
        ResetOutput();
        var pdfs = files.Where(f => f.ToLowerInvariant().EndsWith(".pdf")).ToList();
        foreach (var f in files.Where(f => !f.ToLowerInvariant().EndsWith(".pdf"))) RouteFile(f);
        if (pdfs.Count == 1) LoadDrawing(pdfs[0]);
        else if (pdfs.Count > 1) LoadDrawings(pdfs);
    }

    void LoadDrawings(List<string> files)
    {
        Cursor = Cursors.WaitCursor;
        try
        {
            excelPath = null;
            files = files.OrderBy(f => f, new NaturalFileComparer()).ToList();
            var parts = new List<DrawingInfo>();
            foreach (var f in files)
            {
                try { var d = DrawingParser.Parse(f); parts.Add(d); Log("　· " + Path.GetFileName(f) + "：" + d.Kind + "，" + (d.ToolCode == "" ? "?" : d.ToolCode) + "，" + d.Lines.Count + " 條"); }
                catch (Exception ex) { Log("✖ " + Path.GetFileName(f) + " 讀取失敗：" + ex.Message); }
            }
            if (parts.Count == 0) return;
            int sg = parts.Count(p => p.Kind == "SG"), bg = parts.Count(p => p.Kind == "BG");
            string kind = sg >= bg ? "SG" : "BG";
            if (sg > 0 && bg > 0) Log("同時拖入 SG " + sg + " 份、BG " + bg + " 份：先顯示 " + kind + "，切換「類型」可改看另一種");
            pdfParts = parts; pdfFiles = files;
            ShowMergedPdf(kind);
        }
        finally { Cursor = Cursors.Default; }
    }

    List<DrawingInfo> pdfParts; List<string> pdfFiles;
    void ShowMergedPdf(string kind)
    {
        var sel = pdfParts.Where(p => p.Kind == kind).ToList(); if (sel.Count == 0) sel = pdfParts;
        var files = pdfFiles.Where((f, i) => sel.Contains(pdfParts[i])).ToList();
        var m = DrawingParser.Merge(sel, Log); m.Kind = kind;
        cardPdf.DisplayName = Path.GetFileName(files[0]) + (pdfFiles.Count > 1 ? " 等 " + pdfFiles.Count + " 個檔案" : "");
        ShowDrawing(m, files[0], true);
    }

    void LoadDrawing(string f)
    {
        cardPdf.DisplayName = null; pdfParts = null;
        if (!f.ToLowerInvariant().EndsWith(".pdf")) { RouteFile(f); return; }
        Cursor = Cursors.WaitCursor;
        try { excelPath = null; ShowDrawing(DrawingParser.Parse(f), f); }
        catch (Exception ex) { busy = false; Log("✖ 單線圖讀取失敗：" + ex.Message); }
        finally { Cursor = Cursors.Default; }
    }

    void LoadExcelDrawing(string f, string kind)
    {
        pdfParts = null;
        Cursor = Cursors.WaitCursor;
        try
        {
            if (kind == null)
            {
                // 預設：SG 分頁有資料就用 SG
                var sg = TumsExcel.Load(f, "SG"); kind = sg.Lines.Count > 0 ? "SG" : "BG";
                if (kind == "SG") { excelPath = f; ShowDrawing(sg, f); return; }
            }
            excelPath = f; ShowDrawing(TumsExcel.Load(f, kind), f);
        }
        catch (Exception ex) { busy = false; Log("✖ 繪圖 Excel 讀取失敗：" + ex.Message); }
        finally { Cursor = Cursors.Default; }
    }

    void ShowDrawing(DrawingInfo d, string f, bool keepName = false)
    {
        if (!keepName) cardPdf.DisplayName = null;
        drawing = d; lastCtl = null;
        cardPdf.FilePath = f; cardPdf.Invalidate();
        busy = true;
        cbKind.Value = drawing.Kind;
        tbTool.Text = drawing.ToolCode;
        tbProject.Text = Engine.ProjectName(drawing.ToolCode, drawing.Kind);
        tbAn2.Text = Engine.An2(drawing.Kind);
        tbApply.Text = ""; tbInspect.Text = ""; tbInspect.Placeholder = ""; tbColumn.Text = drawing.Column;
        FillContacts(drawing.Area);
        busy = false;
        drawing.Lines = Engine.DedupePorts(drawing.Lines, Log);
        grid.Rows.Clear();
        foreach (var g in drawing.Lines)
        {
            string m = MethodTable.Lookup(g.Gas);
            int ri = grid.Rows.Add(g.Gas, g.TakeOff, g.Component, g.Floor, Engine.Heat(g), m ?? "(未列於工法表)", g.Pressure, g.Flow);
            // POU / 管材 放到滑鼠提示
            string tip = (g.Dest + (g.Spec.Length > 0 ? "\n" + g.Spec : "")).Trim();
            grid.Rows[ri].Cells["press"].ToolTipText = tip; grid.Rows[ri].Cells["flow"].ToolTipText = tip;
            grid.Rows[ri].Tag = g;   // 保留圖面原始資料 (管徑、管材等)
        }
        Log("讀取：" + Path.GetFileName(f) + "  →  " + drawing.Kind + "，機台碼 = " + drawing.ToolCode
            + (drawing.ToolAlias != "" ? " (原 " + drawing.ToolAlias + ")" : "") + (drawing.Micap != "" ? "，MiCAP " + drawing.Micap : "") + "，共 " + drawing.Lines.Count + " 條管線");
        foreach (var n in drawing.Notes) Log((n.StartsWith("PDF：") || n.StartsWith("繪圖 Excel") ? "" : "⚠ ") + n);
        if (drawing.Lines.Count == 0) Log("⚠ 找不到管線 (可改拖入繪圖用 Excel，或手動在表格中輸入)");
        RunLookup();
    }

    void OnKindChanged()
    {
        RefreshCkCard();
        if (busy) return;
        if (excelPath != null && drawing != null && drawing.Kind != Kind) { LoadExcelDrawing(excelPath, Kind); return; }
        if (pdfParts != null && drawing != null && drawing.Kind != Kind && pdfParts.Any(p => p.Kind == Kind)) { ShowMergedPdf(Kind); return; }
        tbAn2.Text = Engine.An2(Kind);
        tbProject.Text = Engine.ProjectName(tbTool.Text.Trim(), Kind);
    }

    void RefreshHeat()
    {
        foreach (DataGridViewRow r in grid.Rows)
        {
            if (r.IsNewRow) continue; string m = MethodTable.Lookup(Convert.ToString(r.Cells["gas"].Value));
            r.Cells["method"].Value = m ?? "(未列於工法表)";
            bool specHeat = r.Tag is GasLine && ((GasLine)r.Tag).SpecHasHeat;
            r.Cells["heat"].Value = MethodTable.IsHeat(m) || specHeat ? "Y" : "NA";
        }
    }

    ControlResult lastCtl;
    static string Fmt(DateTime? d) { return d == null ? "" : d.Value.ToString("yyyy/MM/dd"); }

    void UpdateCtlHint()
    {
        cardCtl.Hint = ControlTable.Dir == "" ? "找不到預設管控表，請拖入\n" + ControlTable.Site + " 的管控表位置尚未設定"
                                              : "找不到預設管控表，請拖入\n" + ControlTable.Dir;
        cardCtl.Invalidate();
    }
    // 切換廠區 (后里 / 銅鑼)：改讀該廠區資料夾裡最新的管控表
    void OnSiteChanged()
    {
        ControlTable.Site = siteSel.Value;
        UpdateCtlHint();
        FillWelders();
        FillContacts(drawing != null && drawing.Area != "" ? drawing.Area : (lastCtl != null ? lastCtl.Area : null));
        if (loadingSettings) return;
        lastCtl = null;
        if (cardCtl.IsDefault || string.IsNullOrEmpty(controlPath)) { controlPath = null; cardCtl.FilePath = null; cardCtl.IsDefault = false; cardCtl.Invalidate(); }
        SaveSettings();
        if (ControlTable.Dir == "") { Log("⚠ " + ControlTable.Site + " 管控表的位置還沒設定，請先拖入管控表"); return; }
        Log("切換到 " + ControlTable.Site + "：讀取 " + ControlTable.Dir);
        FindDefaultControlAsync();
    }

    void ShowDefaultControl(string f)
    {
        if (f == null || (!string.IsNullOrEmpty(controlPath) && !cardCtl.IsDefault)) return;
        controlPath = f; cardCtl.FilePath = f; cardCtl.IsDefault = true; cardCtl.Invalidate();
    }
    // 啟動時在背景找預設管控表 (網路磁碟可能較慢)
    void FindDefaultControlAsync()
    {
        new System.Threading.Thread(() =>
        {
            string site = ControlTable.Site, dir = ControlTable.Dir;
            string f = null; try { if (dir != "") f = ControlTable.FindLatest(dir); } catch { }
            try { BeginInvoke((MethodInvoker)(() => { if (site != ControlTable.Site) return; if (f != null) { ShowDefaultControl(f); if (lastCtl == null && (drawing != null || tbTool.Text.Trim() != "")) RunLookup(); Log("預設管控表：" + Path.GetFileName(f)); } else Log("⚠ 找不到 " + ControlTable.Dir + " 內的「工程管控表」，請拖入管控表"); })); } catch { }
        }) { IsBackground = true }.Start();
    }

    string ResolveControl()
    {
        if (!string.IsNullOrEmpty(controlPath) && File.Exists(controlPath)) return controlPath;
        if (ControlTable.Dir == "") { Log("⚠ " + ControlTable.Site + " 管控表的位置還沒設定，請拖入管控表"); return null; }
        try
        {
            var f = ControlTable.FindLatest(ControlTable.Dir);
            if (f != null) { ShowDefaultControl(f); Log("自動讀取管控表：" + Path.GetFileName(f)); return f; }
            Log("⚠ 找不到預設資料夾內的「工程管控表」，請拖入管控表");
        }
        catch (Exception ex) { Log("⚠ 無法存取 " + ControlTable.Dir + "：" + ex.Message); }
        return null;
    }

    void RunLookup()
    {
        if (drawing == null && tbTool.Text.Trim() == "") return;
        string p = ResolveControl(); if (p == null) return;
        Cursor = Cursors.WaitCursor;
        try
        {
            var r = drawing == null ? ControlTable.Lookup(p, new[] { tbTool.Text.Trim() }, null, Log) : ControlTable.Lookup(p, new[] { tbTool.Text.Trim(), drawing.ToolCode, drawing.ToolAlias, drawing.FileCode }, drawing.Micap, Log);
            lastCtl = r;
            if (r == null) { Log("⚠ 管控表「美光HOOK UP (裝機)」「美光FSR」都找不到 " + tbTool.Text + "，日期請手動輸入"); return; }
            Log("管控表 [" + r.Sheet + "] 第 " + r.Row + " 列：" + r.Detail);
            if (!string.IsNullOrEmpty(r.EqId) && !string.Equals(r.EqId, tbTool.Text.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                Log("機台碼改用管控表 EQ ID：" + r.EqId + " (圖面為 " + tbTool.Text + ")");
                tbTool.Text = r.EqId;
            }
            tbApply.Text = Fmt(r.ApplyDate);
            tbInspect.Text = Fmt(r.InspectDate);
            tbInspect.Placeholder = r.InspectDate == null ? "管控表尚未填寫" : "";
            // 單線圖沒有 AREA/DEPT (或是畫成線條讀不到) → 改用管控表 TYPE 欄挑設備負責人
            if ((drawing == null || drawing.Area == "") && r.Area != "") { Log("單線圖讀不到 AREA/DEPT，改用管控表 TYPE：" + r.Area); FillContacts(r.Area); }
            Log("申請日期 = PRE HOOK UP 會勘日：" + (r.ApplyDate == null ? "(空白)" : Fmt(r.ApplyDate)) + "；會勘日期 = " + r.InspectSource + "：" + (r.InspectDate == null ? "(空白)" : Fmt(r.InspectDate)));
            if (r.ApplyDate == null || r.InspectDate == null) Log("⚠ 管控表日期空白 → 請手動輸入");
        }
        catch (Exception ex) { Log("✖ 管控表讀取失敗：" + ex.Message); }
        finally { Cursor = Cursors.Default; }
    }

    static DateTime? ParseDate(string s, out bool bad)
    {
        bad = false; s = (s ?? "").Trim(); if (s == "") return null;
        DateTime d;
        if (DateTime.TryParseExact(s, new[] { "yyyy/M/d", "yyyy-M-d", "yyyy.M.d", "yyyyMMdd" }, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out d)) return d;
        if (DateTime.TryParse(s, out d)) return d.Date;
        bad = true; return null;
    }

    void ExcelRowAction(bool delete)
    {
        string name = delete ? "刪除此列" : "清除資料";
        try
        {
            var t = ExcelCom.GetSelection();
            string key = Master.Keys().Contains(t.Kind + "_" + t.Version) ? t.Kind + "_" + t.Version : Master.KeyFor(t.Kind, null);
            string c0; string tpl = customTpl.TryGetValue(t.Kind, out c0) && File.Exists(c0) ? c0 : Master.Extract(key);
            if (string.IsNullOrEmpty(tpl) || !File.Exists(tpl)) { MessageBox.Show(this, "找不到 " + t.Kind + " Checklist 範本，無法取得原本的空白內容", Text); return; }
            string rows = t.First == t.Last ? "第 " + t.First + " 列" : "第 " + t.First + "～" + t.Last + " 列";
            string q = delete
                ? "要刪除 Excel「" + t.Book + "」的 " + rows + " 嗎？\n(整列刪除，下面的列往上移；表格少於母版列數時會在下面補回空白列)"
                : "要清除 Excel「" + t.Book + "」" + rows + " 的資料嗎？\n(恢復成母版的空白內容，不刪列、不移動)";
            if (MessageBox.Show(this, q + "\n\n※ 此動作無法用 Ctrl+Z 復原；做錯的話，關閉 Excel 時選「不儲存」即可", name, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            int lastCol, tplLast; var blank = ExcelCom.BlankRow(tpl, t.Layout, out lastCol, out tplLast); t.TemplateLast = tplLast;
            Cursor = Cursors.WaitCursor;
            if (delete)
            {
                int add = ExcelCom.DeleteRows(t, blank, lastCol);
                Log("✔ 已刪除 Excel「" + t.Book + "」" + rows + (add > 0 ? "，並在下面補回 " + add + " 列空白列" : "") + "，記得在 Excel 存檔");
            }
            else
            {
                ExcelCom.ClearRows(t, blank, lastCol);
                Log("✔ 已清除 Excel「" + t.Book + "」" + rows + " 的資料，記得在 Excel 存檔");
            }
        }
        catch (Exception ex)
        {
            var msg = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException.Message : ex.Message;
            Log("✖ " + name + "失敗：" + msg.Replace("\n", " "));
            MessageBox.Show(this, msg, name, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally { Cursor = Cursors.Default; }
    }

    void DoWrite()
    {
        grid.EndEdit();
        if (drawing == null && grid.Rows.Count <= 1) { Log("✖ 請先拖入單線圖"); MessageBox.Show(this, "請先拖入單線圖", Text); return; }
        if (lastCtl == null && tbApply.Text == "" && tbInspect.Text == "") RunLookup();
        bool b1, b2, b3;
        var data = new ChecklistData
        {
            Project = tbProject.Text.Trim(), Tool = tbTool.Text.Trim(), Column = tbColumn.Text.Trim(), ToExt = tbTo.Text.Trim(), An2Source = tbAn2.Text.Trim(),
            ApplyDate = ParseDate(tbApply.Text, out b1), InspectDate = ParseDate(tbInspect.Text, out b2)
        };
        b3 = false;
        bool b4 = false;   // 保壓日期、Turn on 日期取消 (2026/12/28)
        data.WelderSerial = WelderSerial;   // 只有 BG 會用到
        if (b1 || b2 || b3 || b4) { MessageBox.Show(this, "日期格式錯誤，請用 yyyy/MM/dd", Text); return; }
        foreach (DataGridViewRow r in grid.Rows)
        {
            if (r.IsNewRow) continue;
            string gas = Convert.ToString(r.Cells["gas"].Value).Trim();
            if (gas == "") continue;
            var src = r.Tag as GasLine;
            data.Lines.Add(new GasLine
            {
                Size = src != null ? src.Size : "", Material = src != null ? src.Material : "", Flow = src != null ? src.Flow : "", Pressure = src != null ? src.Pressure : "",
                Gas = gas, TakeOff = Convert.ToString(r.Cells["take"].Value).Trim(), Component = Convert.ToString(r.Cells["comp"].Value).Trim(), Floor = DrawingParser.NormFloor(Convert.ToString(r.Cells["floor"].Value)),
                Heating = Convert.ToString(r.Cells["heat"].Value) == "Y" ? "Y" : "NA"
            });
        }
        if (data.Lines.Count == 0) { Log("✖ 沒有可寫入的管線"); return; }
        if (string.IsNullOrEmpty(data.ToExt)) Log("⚠ 設備負責人/分機 未填");

        // 檔名：機台碼-SG/BG/NG-Checklist.xlsx，存在單線圖同一資料夾 (沒有單線圖時存在 Checklist 範本旁)
        // TODO(待修正)：存檔位置待確認，見 TODO.md
        string dir = !string.IsNullOrEmpty(cardPdf.FilePath) && File.Exists(cardPdf.FilePath) ? Path.GetDirectoryName(cardPdf.FilePath)
            : Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
        string tool = Regex.Replace(data.Tool, @"[^\p{L}\p{N}._\-]", "_"); if (tool == "") tool = "未命名";

        // BG 圖裡的 NG、BA 各自另外輸出一份 Checklist (Natural Gas / Breathe Air)
        var jobs = new List<KeyValuePair<string, ChecklistData>>();
        var ng = Kind == "BG" ? data.Lines.Where(l => Engine.IsNG(l.Gas)).ToList() : new List<GasLine>();
        var ba = Kind == "BG" ? data.Lines.Where(l => Engine.IsBA(l.Gas)).ToList() : new List<GasLine>();
        var main = data.Lines.Except(ng).Except(ba).ToList();
        if (main.Count > 0) { data.Lines = main; data.Kind = Kind; data.GasTitle = Engine.GasTitle(Kind); jobs.Add(new KeyValuePair<string, ChecklistData>(Kind, data)); }
        foreach (var sub in new[] { new { K = "NG", L = ng }, new { K = "BA", L = ba } })
        {
            if (sub.L.Count == 0) continue;
            jobs.Add(new KeyValuePair<string, ChecklistData>(sub.K, new ChecklistData
            {
                Project = Engine.ProjectName(data.Tool, sub.K), Tool = data.Tool, ToExt = data.ToExt, An2Source = data.An2Source, Column = data.Column,
                ApplyDate = data.ApplyDate, InspectDate = data.InspectDate, TurnOnDate = data.TurnOnDate, SgTurnOnDate = data.SgTurnOnDate, PressureDate = data.PressureDate, WelderSerial = data.WelderSerial, GasTitle = Engine.GasTitle(sub.K), Lines = sub.L, Kind = sub.K
            }));
            Log("BG 圖中有 " + sub.K + " " + sub.L.Count + " 條 → 另外輸出 " + sub.K + " (" + KindName(sub.K) + ") Checklist");
        }
        var outs = jobs.Select(j => Path.Combine(dir, tool + "-" + j.Key + "-Checklist.xlsx")).ToList();
        var tpls = jobs.Select(j => TemplateFor(j.Key, data.ApplyDate)).ToList();
        foreach (var j in jobs) if (!customTpl.ContainsKey(j.Key)) Log(j.Key + " 使用母版 " + Master.VersionOf(Master.KeyFor(j.Key, data.ApplyDate)) + (data.ApplyDate == null ? " (沒有 PRE HOOK UP 日期，用最新版)" : " (PRE HOOK UP " + data.ApplyDate.Value.ToString("yyyy/MM/dd") + ")"));
        for (int i = 0; i < jobs.Count; i++)
            if (string.IsNullOrEmpty(tpls[i]) || !File.Exists(tpls[i])) { MessageBox.Show(this, "找不到 " + jobs[i].Key + " Checklist 範本", Text); return; }
        foreach (var outp in outs)
        {
            if (tpls.Any(t => string.Equals(outp, t, StringComparison.OrdinalIgnoreCase))) { MessageBox.Show(this, "輸出檔名與 Checklist 範本相同，請改用別的範本檔名", Text); return; }
            if (File.Exists(outp))
            {
                try { using (File.Open(outp, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { } }
                catch (IOException) { MessageBox.Show(this, Path.GetFileName(outp) + " 正在被開啟 (例如 Excel)，請先關閉再輸出", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                Log("覆蓋舊檔：" + Path.GetFileName(outp));
            }
        }
        Cursor = Cursors.WaitCursor;
        try
        {
            for (int i = 0; i < jobs.Count; i++)
            {
                ChecklistWriter.Write(tpls[i], outs[i], jobs[i].Value, Log);
                Log("✔ 已輸出：" + outs[i]);
            }
            lastOutput = outs[0]; btnOpen.Enabled = btnFolder.Enabled = true; btnOpen.Invalidate(); btnFolder.Invalidate();
            if (jobs.Count > 1) MessageBox.Show(this, "已輸出 " + jobs.Count + " 份：\n" + string.Join("\n", outs.Select(Path.GetFileName)), Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            SaveSettings();
        }
        catch (Exception ex)
        {
            Log("✖ 輸出失敗：" + ex.Message);
            MessageBox.Show(this, "輸出失敗：" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally { Cursor = Cursors.Default; }
    }
}
