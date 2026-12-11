using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("Checklist 填表工具")]
[assembly: System.Reflection.AssemblyProduct("Checklist 填表工具")]
[assembly: System.Reflection.AssemblyVersion("1.2.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("1.2.0.0")]

static class Program
{
    public const string Version = "1.2";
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
        var data = Engine.Build(di, a.Length > 3 ? a[3] : null, a.Length > 5 ? a[5] : "", Console.WriteLine);
        ChecklistWriter.Write(a[2], a[4], data, Console.WriteLine);
        Console.WriteLine("OK -> " + a[4]);
        return 0;
    }
}

// 共用流程 (GUI 與 CLI 同一套規則)
static class Engine
{
    public static string ProjectName(string tool, string kind) { return tool + (kind == "BG" ? "_Bult Gas_Hookup" : "_Special Gas_Hookup"); }
    public static string An2(string kind) { return kind == "BG" ? "2HR" : "24HR"; }
    public static string Heat(GasLine g) { return MethodTable.IsHeat(MethodTable.Lookup(g.Gas)) || g.SpecHasHeat ? "Y" : "NA"; }

    public static ChecklistData Build(DrawingInfo di, string controlPath, string toExt, Action<string> log)
    {
        var d = new ChecklistData { Tool = di.ToolCode, ToExt = toExt, An2Source = An2(di.Kind) };
        foreach (var g in di.Lines) { g.Heating = Heat(g); d.Lines.Add(g); }
        if (!string.IsNullOrEmpty(controlPath))
        {
            var r = ControlTable.Lookup(controlPath, new[] { di.ToolCode, di.ToolAlias, di.FileCode }, di.Micap, log);
            if (r != null)
            {
                log(r.Detail);
                if (!string.IsNullOrEmpty(r.EqId) && r.EqId != d.Tool) { log("機台碼改用管控表 EQ ID：" + r.EqId); d.Tool = r.EqId; }
                d.ApplyDate = r.PreHookDone; d.InspectDate = di.Kind == "BG" ? r.BgDone : r.SgDone;
            }
            else log("管控表找不到此機台");
        }
        d.Project = ProjectName(d.Tool, di.Kind);
        return d;
    }
}

// ======================= UI 元件 =======================
class DropCard : Control
{
    public string Title, Hint, FilePath, Badge; public string[] Exts; public Color Accent = Color.FromArgb(47, 111, 237);
    bool hover, dragOver;
    public event Action<string> FileChosen;
    public string Filter = "所有檔案|*.*";
    public DropCard()
    {
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
        BackColor = Color.Transparent; Cursor = Cursors.Hand; AllowDrop = true;
    }
    protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnDragEnter(DragEventArgs e) { if (e.Data.GetDataPresent(DataFormats.FileDrop)) { e.Effect = DragDropEffects.Copy; dragOver = true; Invalidate(); } }
    protected override void OnDragLeave(EventArgs e) { dragOver = false; Invalidate(); }
    protected override void OnDragDrop(DragEventArgs e)
    {
        dragOver = false; Invalidate();
        var files = e.Data.GetData(DataFormats.FileDrop) as string[];
        if (files != null && files.Length > 0 && FileChosen != null) FileChosen(files[0]);
    }
    protected override void OnClick(EventArgs e)
    {
        using (var d = new OpenFileDialog { Filter = Filter })
            if (d.ShowDialog(FindForm()) == DialogResult.OK && FileChosen != null) FileChosen(d.FileName);
    }
    public static GraphicsPath Round(RectangleF r, float rad)
    {
        var p = new GraphicsPath(); float d = rad * 2;
        p.AddArc(r.X, r.Y, d, d, 180, 90); p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90); p.AddArc(r.X, r.Bottom - d, d, d, 90, 90); p.CloseFigure(); return p;
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
        float s = g.DpiX / 96f;
        var r = new RectangleF(1, 1, Width - 3, Height - 3);
        bool has = !string.IsNullOrEmpty(FilePath);
        Color fill = dragOver ? Color.FromArgb(232, 240, 255) : has ? Color.FromArgb(240, 249, 243) : hover ? Color.FromArgb(247, 249, 253) : Color.White;
        Color border = dragOver ? Accent : has ? Color.FromArgb(46, 160, 90) : hover ? Color.FromArgb(150, 170, 210) : Color.FromArgb(200, 208, 220);
        using (var path = Round(r, 12 * s))
        {
            using (var b = new SolidBrush(fill)) g.FillPath(b, path);
            using (var pen = new Pen(border, 1.6f * s)) { if (!has) pen.DashStyle = DashStyle.Dash; g.DrawPath(pen, path); }
        }
        float pad = 14 * s;
        // 圓形編號
        var circle = new RectangleF(pad, pad, 26 * s, 26 * s);
        using (var b = new SolidBrush(has ? Color.FromArgb(46, 160, 90) : Accent)) g.FillEllipse(b, circle);
        using (var f = new Font("Microsoft JhengHei UI", 10f, FontStyle.Bold))
        using (var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            g.DrawString(has ? "✓" : Badge, f, Brushes.White, circle, sf);
        using (var f = new Font("Microsoft JhengHei UI", 11.5f, FontStyle.Bold))
        using (var b = new SolidBrush(Color.FromArgb(30, 40, 60)))
            g.DrawString(Title, f, b, pad + 34 * s, pad + 1 * s);
        var tr = new RectangleF(pad, pad + 36 * s, Width - pad * 2, Height - pad * 2 - 36 * s);
        using (var f = new Font("Microsoft JhengHei UI", 9f))
        using (var b = new SolidBrush(has ? Color.FromArgb(30, 90, 50) : Color.FromArgb(110, 120, 140)))
        using (var sf = new StringFormat { Trimming = StringTrimming.EllipsisPath })
            g.DrawString(has ? Path.GetFileName(FilePath) + "\n" + Path.GetDirectoryName(FilePath) : Hint, f, b, tr, sf);
    }
}

class FlatButton : Button
{
    public Color Base = Color.FromArgb(47, 111, 237);
    public FlatButton()
    {
        FlatStyle = FlatStyle.Flat; FlatAppearance.BorderSize = 0; ForeColor = Color.White; Cursor = Cursors.Hand;
        Font = new Font("Microsoft JhengHei UI", 11f, FontStyle.Bold);
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.Clear(Parent != null ? Parent.BackColor : BackColor);
        float s = g.DpiX / 96f;
        Color c = !Enabled ? Color.FromArgb(180, 188, 200) : ClientRectangle.Contains(PointToClient(Cursor.Position)) ? ControlPaint.Dark(Base, 0.05f) : Base;
        using (var p = DropCard.Round(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), 8 * s)) using (var b = new SolidBrush(c)) g.FillPath(b, p);
        TextRenderer.DrawText(g, Text, Font, ClientRectangle, ForeColor, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    }
    protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); Invalidate(); }
    protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); Invalidate(); }
}

// ======================= 主畫面 =======================
class MainForm : Form
{
    DropCard cardPdf, cardCk, cardCtl;
    ComboBox cbKind; TextBox tbTool, tbProject, tbApply, tbInspect, tbAn2, tbTo;
    DataGridView grid; TextBox tbLog; FlatButton btnWrite, btnOpen, btnFolder;
    Label lblCtl; LinkLabel lnkUpdate; Updater.Info pendingUpdate; bool updating;
    DrawingInfo drawing; string controlPath, lastOutput, excelPath; bool busy;
    readonly string settingsFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "ChecklistFiller", "settings.txt");
    static readonly Font UiFont = new Font("Microsoft JhengHei UI", 10f);

    string[] startArgs;
    public MainForm(string[] args)
    {
        startArgs = args ?? new string[0];
        Text = "Checklist 填表工具 v" + Program.Version;
        Font = UiFont; AutoScaleMode = AutoScaleMode.Dpi; AutoScaleDimensions = new SizeF(96, 96);
        BackColor = Color.FromArgb(244, 246, 250); ClientSize = new Size(1040, 800); MinimumSize = new Size(900, 700);
        StartPosition = FormStartPosition.CenterScreen; AllowDrop = true;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 6, Padding = new Padding(18, 12, 18, 14) };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 52));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 118));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 132));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 62));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 38));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 56));
        Controls.Add(root);

        // ---- 標題 ----
        var head = new Panel { Dock = DockStyle.Fill };
        head.Controls.Add(new Label { Text = "Checklist 填表工具", Font = new Font("Microsoft JhengHei UI", 17f, FontStyle.Bold), ForeColor = Color.FromArgb(25, 35, 60), AutoSize = true, Location = new Point(0, 4) });
        head.Controls.Add(new Label { Text = "拖入 單線圖 + Checklist → 自動讀取管控表 → 寫入", ForeColor = Color.FromArgb(110, 120, 140), AutoSize = true, Location = new Point(250, 16) });
        lnkUpdate = new LinkLabel { Text = "v" + Program.Version + "  ·  檢查更新", AutoSize = true, Anchor = AnchorStyles.Top | AnchorStyles.Right, LinkColor = Color.FromArgb(47, 111, 237), ActiveLinkColor = Color.FromArgb(30, 80, 200), LinkBehavior = LinkBehavior.HoverUnderline };
        lnkUpdate.LinkClicked += (s, e) => CheckUpdate(true);
        head.Controls.Add(lnkUpdate);
        head.Resize += (s, e) => lnkUpdate.Location = new Point(head.Width - lnkUpdate.Width - 2, 16);
        root.Controls.Add(head, 0, 0);

        // ---- 三張拖放卡 ----
        var cards = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, Margin = new Padding(0) };
        for (int i = 0; i < 3; i++) cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33f));
        cardPdf = new DropCard { Badge = "1", Title = "單線圖 (PDF / 繪圖Excel)", Hint = "拖入或點擊選擇\nSG / BG 單線圖 PDF，或繪圖用 Excel", Dock = DockStyle.Fill, Margin = new Padding(0, 4, 10, 4), Filter = "單線圖 PDF / 繪圖 Excel|*.pdf;*.xlsx;*.xlsm" };
        cardCk = new DropCard { Badge = "2", Title = "Checklist (xlsx)", Hint = "拖入或點擊選擇空白 Checklist\n(會記住上次使用的範本)", Dock = DockStyle.Fill, Margin = new Padding(5, 4, 5, 4), Filter = "Checklist|*.xlsx;*.xlsm" };
        cardCtl = new DropCard { Badge = "3", Title = "工程管控表 (選填)", Hint = "未拖入時自動讀取：\n" + ControlTable.DefaultDir, Dock = DockStyle.Fill, Margin = new Padding(10, 4, 0, 4), Filter = "工程管控表|*.xlsx;*.xlsm" };
        cardPdf.FileChosen += f => LoadDrawing(f);
        cardCk.FileChosen += f => SetChecklist(f);
        cardCtl.FileChosen += f => { controlPath = f; cardCtl.FilePath = f; cardCtl.Invalidate(); RunLookup(); };
        cards.Controls.Add(cardPdf, 0, 0); cards.Controls.Add(cardCk, 1, 0); cards.Controls.Add(cardCtl, 2, 0);
        root.Controls.Add(cards, 0, 1);

        // ---- 欄位 ----
        var box = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Margin = new Padding(0, 6, 0, 6), Padding = new Padding(12, 8, 12, 6) };
        var fl = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 6, RowCount = 3 };
        fl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92)); fl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33));
        fl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92)); fl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33));
        fl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150)); fl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 34));
        for (int i = 0; i < 3; i++) fl.RowStyles.Add(new RowStyle(SizeType.Percent, 33.3f));
        cbKind = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        cbKind.Items.AddRange(new object[] { "SG", "BG" }); cbKind.SelectedIndex = 0;
        tbTool = new TextBox { Dock = DockStyle.Fill }; tbProject = new TextBox { Dock = DockStyle.Fill };
        tbApply = new TextBox { Dock = DockStyle.Fill }; tbInspect = new TextBox { Dock = DockStyle.Fill };
        tbAn2 = new TextBox { Dock = DockStyle.Fill, Text = "24HR" };
        tbTo = new TextBox { Dock = DockStyle.Fill, BackColor = Color.FromArgb(255, 252, 230) };
        AddField(fl, 0, 0, "類型", cbKind); AddField(fl, 2, 0, "機台碼", tbTool); AddField(fl, 4, 0, "工程名稱 Project", tbProject);
        AddField(fl, 0, 1, "申請日期", tbApply); AddField(fl, 2, 1, "會勘日期", tbInspect); AddField(fl, 4, 1, "AN2 source", tbAn2);
        AddField(fl, 0, 2, "", new Label()); AddField(fl, 2, 2, "", new Label()); AddField(fl, 4, 2, "設備負責人/分機", tbTo);
        lblCtl = new Label { Dock = DockStyle.Fill, ForeColor = Color.FromArgb(110, 120, 140), TextAlign = ContentAlignment.MiddleLeft, Text = "申請日期 = PRE HOOK UP 實際完工日；會勘日期 = HOOK-UP S/G (或 B/G) 實際完工日" };
        fl.Controls.Add(lblCtl, 0, 2); fl.SetColumnSpan(lblCtl, 4);
        box.Controls.Add(fl);
        root.Controls.Add(box, 0, 2);
        cbKind.SelectedIndexChanged += (s, e) => OnKindChanged();
        tbTool.TextChanged += (s, e) => { if (!busy) tbProject.Text = Engine.ProjectName(tbTool.Text.Trim(), Kind); };
        // 手動輸入機台碼後，直接到管控表抓日期
        string toolAtEnter = "";
        tbTool.Enter += (s, e) => toolAtEnter = tbTool.Text;
        tbTool.Leave += (s, e) => { if (tbTool.Text.Trim() != "" && tbTool.Text != toolAtEnter) { lastCtl = null; RunLookup(); } };
        tbTool.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; toolAtEnter = tbTool.Text; lastCtl = null; RunLookup(); } };

        // ---- 表格 ----
        grid = new DataGridView
        {
            Dock = DockStyle.Fill, BackgroundColor = Color.White, BorderStyle = BorderStyle.None, AllowUserToAddRows = true, AllowUserToDeleteRows = true,
            RowHeadersWidth = 28, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, SelectionMode = DataGridViewSelectionMode.CellSelect,
            EnableHeadersVisualStyles = false, ColumnHeadersHeight = 34, ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            GridColor = Color.FromArgb(225, 230, 238), Margin = new Padding(0, 0, 0, 6)
        };
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(232, 238, 248);
        grid.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft JhengHei UI", 9.5f, FontStyle.Bold);
        grid.RowTemplate.Height = 28;
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "gas", HeaderText = "氣體名稱 Gas Type", FillWeight = 16 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "take", HeaderText = "VMB stick Take-off No.", FillWeight = 22 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "comp", HeaderText = "Component", FillWeight = 16 });
        var heat = new DataGridViewComboBoxColumn { Name = "heat", HeaderText = "加熱帶(Y/NA)", FillWeight = 10, FlatStyle = FlatStyle.Flat };
        heat.Items.AddRange("Y", "NA"); grid.Columns.Add(heat);
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "method", HeaderText = "氣體工法(參考)", FillWeight = 14, ReadOnly = true });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "dest", HeaderText = "圖面 POU / 管材", FillWeight = 26, ReadOnly = true });
        foreach (DataGridViewColumn c in grid.Columns) if (c.ReadOnly) c.DefaultCellStyle.ForeColor = Color.FromArgb(120, 128, 145);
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
        root.Controls.Add(grid, 0, 3);

        tbLog = new TextBox { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, BackColor = Color.FromArgb(250, 251, 253), BorderStyle = BorderStyle.FixedSingle, Font = new Font("Microsoft JhengHei UI", 9f) };
        root.Controls.Add(tbLog, 0, 4);

        // ---- 按鈕 ----
        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(0, 8, 0, 0) };
        btnWrite = new FlatButton { Text = "寫入", Size = new Size(160, 42) };
        btnOpen = new FlatButton { Text = "開啟檔案", Size = new Size(120, 42), Base = Color.FromArgb(46, 160, 90), Enabled = false };
        btnFolder = new FlatButton { Text = "開啟資料夾", Size = new Size(120, 42), Base = Color.FromArgb(108, 117, 135), Enabled = false };
        btnWrite.Click += (s, e) => DoWrite();
        btnOpen.Click += (s, e) => { if (File.Exists(lastOutput)) System.Diagnostics.Process.Start(lastOutput); };
        btnFolder.Click += (s, e) => { if (File.Exists(lastOutput)) System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + lastOutput + "\""); };
        bar.Controls.Add(btnWrite); bar.Controls.Add(btnOpen); bar.Controls.Add(btnFolder);
        root.Controls.Add(bar, 0, 5);

        // 整個視窗都可拖放
        DragEnter += (s, e) => { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy; };
        DragDrop += (s, e) => { var fs = e.Data.GetData(DataFormats.FileDrop) as string[]; if (fs != null) foreach (var f in fs) RouteFile(f); };
        foreach (Control c in new Control[] { grid, tbLog, box, head })
        {
            c.AllowDrop = true;
            c.DragEnter += (s, e) => { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy; };
            c.DragDrop += (s, e) => { var fs = e.Data.GetData(DataFormats.FileDrop) as string[]; if (fs != null) foreach (var f in fs) RouteFile(f); };
        }

        Load += (s, e) => Startup();
        FormClosing += (s, e) => SaveSettings();
    }

    string Kind { get { return cbKind.SelectedItem as string ?? "SG"; } }

    void AddField(TableLayoutPanel t, int col, int row, string label, Control c)
    {
        var l = new Label { Text = label, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleRight, ForeColor = Color.FromArgb(70, 80, 100), Margin = new Padding(0, 0, 6, 0) };
        c.Margin = new Padding(0, 5, 14, 5);
        t.Controls.Add(l, col, row); t.Controls.Add(c, col + 1, row);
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
                        lnkUpdate.Text = "▲ 有新版 v" + info.Version + "，點此更新"; lnkUpdate.LinkColor = Color.FromArgb(220, 110, 0); RelayoutLink();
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
    void RelayoutLink() { lnkUpdate.Location = new Point(lnkUpdate.Parent.Width - lnkUpdate.Width - 2, 16); }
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
        CheckUpdate(false);
        // 拖檔案到 exe 圖示上開啟
        foreach (var a in startArgs.Where(File.Exists).OrderBy(a => a.ToLowerInvariant().EndsWith(".pdf") ? 1 : 0)) RouteFile(a);
    }

    void LoadSettings()
    {
        try
        {
            if (!File.Exists(settingsFile)) return;
            foreach (var line in File.ReadAllLines(settingsFile, Encoding.UTF8))
            {
                int i = line.IndexOf('='); if (i < 0) continue; string k = line.Substring(0, i), v = line.Substring(i + 1);
                if (k == "to") tbTo.Text = v;
                if (k == "checklist" && File.Exists(v)) { cardCk.FilePath = v; cardCk.Invalidate(); Log("沿用上次 Checklist 範本：" + Path.GetFileName(v)); }
            }
        }
        catch { }
    }
    void SaveSettings()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(settingsFile));
            File.WriteAllLines(settingsFile, new[] { "to=" + tbTo.Text.Replace("\n", " ").Replace("\r", ""), "checklist=" + (cardCk.FilePath ?? "") }, Encoding.UTF8);
        }
        catch { }
    }

    void RouteFile(string f)
    {
        string ext = Path.GetExtension(f).ToLowerInvariant();
        if (ext == ".pdf") { LoadDrawing(f); return; }
        if (ext != ".xlsx" && ext != ".xlsm") { Log("不支援的檔案：" + Path.GetFileName(f)); return; }
        try
        {
            if (Path.GetFileName(f).Contains("氣體工法")) { MethodTable.LoadXlsx(f); Log("氣體工法表：" + MethodTable.Source + " (" + MethodTable.Map.Count + " 種)"); RefreshHeat(); return; }
            var x = new XlsxReader(f);
            if (x.SheetNames.Any(n => n.ToLowerInvariant().Contains("supervisor"))) { SetChecklist(f); return; }
            if (TumsExcel.IsTums(x)) { LoadExcelDrawing(f, null); return; }
            if (x.SheetNames.Any(n => n.ToUpperInvariant().Contains("HOOK UP") || n.Contains("FSR"))) { controlPath = f; cardCtl.FilePath = f; cardCtl.Invalidate(); RunLookup(); return; }
            Log("無法判斷檔案用途：" + Path.GetFileName(f));
        }
        catch (Exception ex) { Log("讀取失敗：" + ex.Message); }
    }

    void SetChecklist(string f) { cardCk.FilePath = f; cardCk.Invalidate(); Log("Checklist：" + Path.GetFileName(f)); SaveSettings(); }

    void LoadDrawing(string f)
    {
        if (!f.ToLowerInvariant().EndsWith(".pdf")) { RouteFile(f); return; }
        Cursor = Cursors.WaitCursor;
        try { excelPath = null; ShowDrawing(DrawingParser.Parse(f), f); }
        catch (Exception ex) { busy = false; Log("✖ 單線圖讀取失敗：" + ex.Message); }
        finally { Cursor = Cursors.Default; }
    }

    void LoadExcelDrawing(string f, string kind)
    {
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

    void ShowDrawing(DrawingInfo d, string f)
    {
        drawing = d; lastCtl = null;
        cardPdf.FilePath = f; cardPdf.Invalidate();
        busy = true;
        cbKind.SelectedItem = drawing.Kind;
        tbTool.Text = drawing.ToolCode;
        tbProject.Text = Engine.ProjectName(drawing.ToolCode, drawing.Kind);
        tbAn2.Text = Engine.An2(drawing.Kind);
        tbApply.Text = ""; tbInspect.Text = "";
        busy = false;
        grid.Rows.Clear();
        foreach (var g in drawing.Lines)
        {
            string m = MethodTable.Lookup(g.Gas);
            grid.Rows.Add(g.Gas, g.TakeOff, g.Component, Engine.Heat(g), m ?? "(未列於工法表)", g.Dest + (g.Spec.Length > 0 ? "  |  " + g.Spec : ""));
        }
        Log("讀取：" + Path.GetFileName(f) + "  →  " + drawing.Kind + "，機台碼 = " + drawing.ToolCode
            + (drawing.ToolAlias != "" ? " (原 " + drawing.ToolAlias + ")" : "") + (drawing.Micap != "" ? "，MiCAP " + drawing.Micap : "") + "，共 " + drawing.Lines.Count + " 條管線");
        foreach (var n in drawing.Notes) Log((n.StartsWith("PDF：") || n.StartsWith("繪圖 Excel") ? "" : "⚠ ") + n);
        if (drawing.Lines.Count == 0) Log("⚠ 找不到管線 (可改拖入繪圖用 Excel，或手動在表格中輸入)");
        RunLookup();
    }

    void OnKindChanged()
    {
        if (busy) return;
        if (excelPath != null && drawing != null && drawing.Kind != Kind) { LoadExcelDrawing(excelPath, Kind); return; }
        tbAn2.Text = Engine.An2(Kind);
        tbProject.Text = Engine.ProjectName(tbTool.Text.Trim(), Kind);
        if (lastCtl != null) tbInspect.Text = Fmt(Kind == "BG" ? lastCtl.BgDone : lastCtl.SgDone);
    }

    void RefreshHeat()
    {
        foreach (DataGridViewRow r in grid.Rows)
        {
            if (r.IsNewRow) continue; string m = MethodTable.Lookup(Convert.ToString(r.Cells["gas"].Value));
            r.Cells["method"].Value = m ?? "(未列於工法表)";
            string dest = Convert.ToString(r.Cells["dest"].Value);
            r.Cells["heat"].Value = MethodTable.IsHeat(m) || dest.Contains("加熱") ? "Y" : "NA";
        }
    }

    ControlResult lastCtl;
    static string Fmt(DateTime? d) { return d == null ? "" : d.Value.ToString("yyyy/MM/dd"); }

    string ResolveControl()
    {
        if (!string.IsNullOrEmpty(controlPath) && File.Exists(controlPath)) return controlPath;
        try
        {
            var f = ControlTable.FindLatest(ControlTable.DefaultDir);
            if (f != null) { Log("自動讀取管控表：" + Path.GetFileName(f)); return f; }
            Log("⚠ 找不到預設資料夾內的「后里美光-工程管控表-」，請拖入管控表");
        }
        catch (Exception ex) { Log("⚠ 無法存取 " + ControlTable.DefaultDir + "：" + ex.Message); }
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
            tbApply.Text = Fmt(r.PreHookDone);
            tbInspect.Text = Fmt(Kind == "BG" ? r.BgDone : r.SgDone);
            if (r.PreHookDone == null) Log("⚠ PRE HOOK UP 實際完工日期 空白");
            if ((Kind == "BG" ? r.BgDone : r.SgDone) == null) Log("⚠ HOOK-UP " + (Kind == "BG" ? "B/G" : "S/G") + " 實際完工日期 空白 → 會勘日期請手動輸入");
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

    void DoWrite()
    {
        grid.EndEdit();
        if (string.IsNullOrEmpty(cardCk.FilePath) || !File.Exists(cardCk.FilePath)) { Log("✖ 請先拖入 Checklist"); MessageBox.Show(this, "請先拖入 Checklist 範本", Text); return; }
        if (drawing == null && grid.Rows.Count <= 1) { Log("✖ 請先拖入單線圖"); MessageBox.Show(this, "請先拖入單線圖", Text); return; }
        if (lastCtl == null && tbApply.Text == "" && tbInspect.Text == "") RunLookup();
        bool b1, b2;
        var data = new ChecklistData
        {
            Project = tbProject.Text.Trim(), Tool = tbTool.Text.Trim(), ToExt = tbTo.Text.Trim(), An2Source = tbAn2.Text.Trim(),
            ApplyDate = ParseDate(tbApply.Text, out b1), InspectDate = ParseDate(tbInspect.Text, out b2)
        };
        if (b1 || b2) { MessageBox.Show(this, "日期格式錯誤，請用 yyyy/MM/dd", Text); return; }
        foreach (DataGridViewRow r in grid.Rows)
        {
            if (r.IsNewRow) continue;
            string gas = Convert.ToString(r.Cells["gas"].Value).Trim();
            if (gas == "") continue;
            data.Lines.Add(new GasLine
            {
                Gas = gas, TakeOff = Convert.ToString(r.Cells["take"].Value).Trim(), Component = Convert.ToString(r.Cells["comp"].Value).Trim(),
                Heating = Convert.ToString(r.Cells["heat"].Value) == "Y" ? "Y" : "NA"
            });
        }
        if (data.Lines.Count == 0) { Log("✖ 沒有可寫入的管線"); return; }
        if (string.IsNullOrEmpty(data.ToExt)) Log("⚠ 設備負責人/分機 未填");

        string dir = Path.GetDirectoryName(cardCk.FilePath);
        string name = Regex.Replace(data.Project, @"[^\p{L}\p{N} ._\-]", "_");
        if (name == "") name = "Checklist";
        string outp = Path.Combine(dir, name + ".xlsx"); int n = 2;
        while (File.Exists(outp) || string.Equals(outp, cardCk.FilePath, StringComparison.OrdinalIgnoreCase)) outp = Path.Combine(dir, name + "_" + n++ + ".xlsx");
        Cursor = Cursors.WaitCursor;
        try
        {
            ChecklistWriter.Write(cardCk.FilePath, outp, data, Log);
            lastOutput = outp; btnOpen.Enabled = btnFolder.Enabled = true; btnOpen.Invalidate(); btnFolder.Invalidate();
            Log("✔ 已寫入：" + outp);
            SaveSettings();
        }
        catch (Exception ex)
        {
            Log("✖ 寫入失敗：" + ex.Message);
            MessageBox.Show(this, "寫入失敗：" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally { Cursor = Cursors.Default; }
    }
}
