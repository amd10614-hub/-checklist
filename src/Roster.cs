using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

// 焊機 / 設備負責人名單：大家共用，存在 S 槽 (SharedDir\焊機_后里.tsv、設備_銅鑼.tsv …)
// S 槽連不到時用本機備份 (%LOCALAPPDATA%\ChecklistFiller)，可以看不能改
// 第一次用時從內建資料 (后里) 建立；可以新增、隱藏 / 顯示，隱藏的在主頁選單看不到
class RosterEntry
{
    public string Group = "", Name = "", Value = "";   // 焊機：Name=廠商 Value=型號；設備：Group=製程區 Name=名字 Value=電話
    public bool Hidden;
    public string Display { get { return Value == "" ? Name : Name + "/" + Value; } }
}

static class Roster
{
    public const string Welder = "焊機", Contact = "設備";
    public const string DefaultSharedDir = @"S:\2200-專案事業處\00-共用\台中專區\工程共用\后里美光材證\資訊";
    public static string SharedDir { get { return Environment.GetEnvironmentVariable("CHECKLIST_SHARED") ?? DefaultSharedDir; } }   // 環境變數只給測試用
    static string LocalDir { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ChecklistFiller"); } }
    static string SharedFile(string kind, string site) { return Path.Combine(SharedDir, kind + "_" + site + ".tsv"); }
    static string LocalFile(string kind, string site) { return Path.Combine(LocalDir, kind + "_" + site + ".tsv"); }
    public static bool SharedOk { get { try { return Directory.Exists(SharedDir); } catch { return false; } } }

    // 內建預設 (只有后里有)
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
                    if (p.Length >= 2) list.Add(new RosterEntry { Group = p[0].Trim(), Name = p[1].Trim(), Value = p.Length > 2 ? p[2].Trim() : "" });
                }
            }
        }
        catch { }
        return list;
    }

    // 讀取順序：S 槽 → 本機備份 → 內建預設；讀到 S 槽就順便更新本機備份
    public static List<RosterEntry> Load(string kind, string site)
    {
        string sf = SharedFile(kind, site), lf = LocalFile(kind, site);
        try
        {
            if (File.Exists(sf))
            {
                var text = ReadShared(sf);
                try { Directory.CreateDirectory(LocalDir); File.WriteAllText(lf, text, new UTF8Encoding(true)); } catch { }
                return Parse(text);
            }
        }
        catch { }
        if (File.Exists(lf)) return Parse(File.ReadAllText(lf, Encoding.UTF8));
        return Defaults(kind, site);
    }
    static string ReadShared(string f)
    {
        for (int i = 0; ; i++)
            try { using (var fs = new FileStream(f, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)) using (var rd = new StreamReader(fs, Encoding.UTF8)) return rd.ReadToEnd(); }
            catch (IOException) { if (i >= 4) throw; System.Threading.Thread.Sleep(300); }
    }
    static List<RosterEntry> Parse(string text)
    {
        var list = new List<RosterEntry>();
        foreach (var line in text.Replace("\r", "").Split('\n'))
        {
            if (line.StartsWith("#") || line.Trim() == "") continue;
            var p = line.Split('\t');
            if (p.Length < 3) continue;
            list.Add(new RosterEntry { Group = p[0], Name = p[1], Value = p[2], Hidden = p.Length > 3 && p[3] == "1" });
        }
        return list;
    }
    // 修改：每次先讀最新的共用檔，套用這次的改動再寫回 (別人同時改的也不會被蓋掉)
    public static List<RosterEntry> Update(string kind, string site, Action<List<RosterEntry>> change)
    {
        if (!SharedOk) throw new IOException("連不到共用資料夾 " + SharedDir + "，暫時不能修改名單");
        var list = Load(kind, site);
        change(list);
        var sb = new StringBuilder("# " + (kind == Welder ? "(空)\t廠商\t型號" : "製程區\t名字\t電話") + "\t隱藏(1)　(Checklist 填表工具共用名單)\n");
        foreach (var e in list) sb.Append(Clean(e.Group) + "\t" + Clean(e.Name) + "\t" + Clean(e.Value) + "\t" + (e.Hidden ? "1" : "0") + "\n");
        string text = sb.ToString(), sf = SharedFile(kind, site), tmp = sf + "." + Environment.UserName + ".tmp";
        File.WriteAllText(tmp, text, new UTF8Encoding(true));
        for (int i = 0; ; i++)
            try { if (File.Exists(sf)) File.Replace(tmp, sf, null); else File.Move(tmp, sf); break; }
            catch (IOException) { if (i >= 5) { try { File.Delete(tmp); } catch { } throw; } System.Threading.Thread.Sleep(400); }
        try { Directory.CreateDirectory(LocalDir); File.WriteAllText(LocalFile(kind, site), text, new UTF8Encoding(true)); } catch { }
        return list;
    }
    static string Clean(string s) { return (s ?? "").Replace("\t", " ").Replace("\r", " ").Replace("\n", " ").Trim(); }
}

// 「更新焊機」「更新設備」視窗
class RosterForm : Form
{
    readonly string kind, site;
    List<RosterEntry> list;
    readonly ListView lv = new ListView { View = View.Details, CheckBoxes = true, FullRowSelect = true, GridLines = false, HideSelection = false, BorderStyle = BorderStyle.FixedSingle };
    readonly ComboBox cbGroup = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown };
    readonly TextBox tbName = new TextBox(), tbValue = new TextBox();
    const string All = "(全部)";
    public bool Changed;

    public RosterForm(string kind, string site, Font font)
    {
        this.kind = kind; this.site = site; list = Roster.Load(kind, site);
        bool isC = kind == Roster.Contact;
        Text = (isC ? "更新設備負責人" : "更新焊機") + " － " + site + (Roster.SharedOk ? "　(共用名單)" : "　(連不到 S 槽，只能看不能改)");
        Font = font; BackColor = Ui.Bg; StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.Sizable; MinimizeBox = false; MaximizeBox = false;
        ClientSize = new Size(Ui.S(isC ? 620 : 520), Ui.S(560)); MinimumSize = new Size(Ui.S(460), Ui.S(420));

        int pad = Ui.S(14), y = pad;
        // 製程區 (設備才有)：可選現有的，也可以直接打新的
        if (isC)
        {
            var lg = new Label { Text = "製程區 (AREA/DEPT)", AutoSize = true, Location = new Point(pad, y + Ui.S(4)), ForeColor = Ui.Ink };
            Controls.Add(lg);
            cbGroup.Location = new Point(pad + Ui.S(150), y); cbGroup.Width = Ui.S(200);
            Controls.Add(cbGroup);
            var hint = new Label { Text = "沒有的製程區直接打字就會新增", AutoSize = true, Location = new Point(pad + Ui.S(360), y + Ui.S(4)), ForeColor = Ui.Sub };
            Controls.Add(hint);
            RefreshGroups(All);
            cbGroup.SelectedIndexChanged += (s, e) => Fill();
            cbGroup.TextChanged += (s, e) => Fill();
            y += Ui.S(36);
        }
        // 清單
        lv.Location = new Point(pad, y); lv.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
        lv.Size = new Size(ClientSize.Width - pad * 2, ClientSize.Height - y - Ui.S(150));
        if (isC) lv.Columns.Add("製程區", Ui.S(110));
        lv.Columns.Add(isC ? "名字" : "廠商", Ui.S(isC ? 140 : 140));
        lv.Columns.Add(isC ? "電話" : "型號", Ui.S(isC ? 200 : 200));
        lv.Columns.Add("狀態", Ui.S(80));
        Controls.Add(lv);

        // 勾選 → 隱藏 / 顯示
        int by = ClientSize.Height - Ui.S(140);
        var bHide = new FlatButton { Text = "隱藏勾選", Base = Ui.Gray3, Hover = Color.FromArgb(52, 61, 64), Size = new Size(Ui.S(110), Ui.S(34)), Location = new Point(pad, by), Font = new Font(Ui.FontName, 10f, FontStyle.Bold), Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
        var bShow = new FlatButton { Text = "顯示勾選", Base = Ui.Green2, Hover = Ui.Green3, Size = new Size(Ui.S(110), Ui.S(34)), Location = new Point(pad + Ui.S(120), by), Font = new Font(Ui.FontName, 10f, FontStyle.Bold), Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
        var bAll = new LinkLabel { Text = "全選 / 全不選", AutoSize = true, Location = new Point(pad + Ui.S(244), by + Ui.S(9)), LinkColor = Ui.Blue2, Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
        bHide.Click += (s, e) => SetHidden(true);
        bShow.Click += (s, e) => SetHidden(false);
        bAll.LinkClicked += (s, e) => { bool any = lv.Items.Cast<ListViewItem>().Any(i => !i.Checked); foreach (ListViewItem i in lv.Items) i.Checked = any; };
        Controls.AddRange(new Control[] { bHide, bShow, bAll });

        // 新增
        int ay = ClientSize.Height - Ui.S(92);
        var box = new Panel { Location = new Point(pad, ay), Size = new Size(ClientSize.Width - pad * 2, Ui.S(78)), BackColor = Color.White, Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right };
        var la = new Label { Text = "新增" + (isC ? "人員 (加到上面選的製程區)" : "焊機"), AutoSize = true, Location = new Point(Ui.S(10), Ui.S(8)), ForeColor = Ui.Sub };
        var l1 = new Label { Text = isC ? "名字" : "廠商", AutoSize = true, Location = new Point(Ui.S(10), Ui.S(40)), ForeColor = Ui.Ink };
        tbName.Location = new Point(Ui.S(52), Ui.S(37)); tbName.Width = Ui.S(140);
        var l2 = new Label { Text = isC ? "電話" : "型號", AutoSize = true, Location = new Point(Ui.S(206), Ui.S(40)), ForeColor = Ui.Ink };
        tbValue.Location = new Point(Ui.S(248), Ui.S(37)); tbValue.Width = Ui.S(170);
        var bAdd = new FlatButton { Text = "新增", Base = Ui.Blue2, Hover = Ui.Blue3, Size = new Size(Ui.S(80), Ui.S(30)), Location = new Point(Ui.S(430), Ui.S(34)), Font = new Font(Ui.FontName, 10f, FontStyle.Bold) };
        bAdd.Click += (s, e) => Add();
        box.Controls.AddRange(new Control[] { la, l1, tbName, l2, tbValue, bAdd });
        Controls.Add(box);
        AcceptButton = null;
        tbValue.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { Add(); e.SuppressKeyPress = true; } };

        Fill();
    }

    void RefreshGroups(string keep)
    {
        var groups = list.Select(e => e.Group).Where(g => g != "").Distinct().ToList();
        cbGroup.Items.Clear(); cbGroup.Items.Add(All); foreach (var g in groups) cbGroup.Items.Add(g);
        cbGroup.Text = keep;
    }
    string CurGroup { get { var g = cbGroup.Text.Trim(); return g == All ? "" : g; } }

    void Fill()
    {
        bool isC = kind == Roster.Contact;
        string g = isC ? CurGroup : "";
        lv.BeginUpdate(); lv.Items.Clear();
        foreach (var e in list)
        {
            if (isC && g != "" && e.Group != g) continue;
            var it = new ListViewItem(isC ? e.Group : e.Name) { Tag = e };
            if (isC) it.SubItems.Add(e.Name);
            it.SubItems.Add(e.Value);
            it.SubItems.Add(e.Hidden ? "隱藏" : "顯示");
            it.ForeColor = e.Hidden ? Ui.Gray2 : Ui.Ink;
            lv.Items.Add(it);
        }
        lv.EndUpdate();
    }

    void SetHidden(bool hide)
    {
        var sel = lv.CheckedItems.Cast<ListViewItem>().Select(i => (RosterEntry)i.Tag).ToList();
        if (sel.Count == 0) { MessageBox.Show(this, "請先勾選要" + (hide ? "隱藏" : "顯示") + "的項目。", Text); return; }
        var keys = new HashSet<string>(sel.Select(e => e.Group + "\t" + e.Name));
        Save(l => { foreach (var e in l) if (keys.Contains(e.Group + "\t" + e.Name)) e.Hidden = hide; });
        Fill();
    }

    void Add()
    {
        bool isC = kind == Roster.Contact;
        string n = tbName.Text.Trim(), v = tbValue.Text.Trim(), g = isC ? CurGroup : "";
        if (n == "") { MessageBox.Show(this, "請填" + (isC ? "名字" : "廠商") + "。", Text); return; }
        if (isC && g == "") { MessageBox.Show(this, "請先選或打一個製程區。", Text); return; }
        if (!Save(l =>
        {
            var dup = l.FirstOrDefault(e => e.Group == g && e.Name == n);
            if (dup != null) { dup.Value = v; dup.Hidden = false; }
            else l.Add(new RosterEntry { Group = g, Name = n, Value = v });
        })) return;
        tbName.Text = tbValue.Text = "";
        if (isC) RefreshGroups(g);
        Fill(); tbName.Focus();
    }

    bool Save(Action<List<RosterEntry>> change)
    {
        try { list = Roster.Update(kind, site, change); Changed = true; return true; }
        catch (Exception ex) { MessageBox.Show(this, "存檔失敗：" + ex.Message, Text); return false; }
    }
}
