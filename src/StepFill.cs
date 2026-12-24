using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

// NG Checklist「步驟說明 Step Description Text」欄自動填 Y / NA、施作期間、檢點日期
// 填入的字：淺灰、約原字 3/4 大小、會計用單底線，放在原本 ____ 空格中間
static class StepFill
{
    const string NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    static XName X(string n) { return XName.Get(n, NS); }
    public const string Gray = "FFBFBFBF";
    static readonly Regex Blank = new Regex(@"_[_ ]*_");
    static readonly string[] RprOrder = { "rFont", "charset", "family", "b", "i", "strike", "outline", "shadow", "condense", "extend", "color", "sz", "u", "vertAlign", "scheme" };

    // 依空格前後文字決定要填什麼；null = 不填
    static string Decide(string before, string after, int row, int[] sky)
    {
        string b = before.Split('\n').Last(), a = after.Split('\n').First();
        if (b.Contains("Brand") || b.Contains("焊機廠牌")) return "Swagelok";
        if (b.Contains("簽名") && !b.Contains("確認人員")) return null;
        if (b.Contains("序號") || b.Contains("EMO數量") || b.Contains("保壓測試") || b.Contains("Pressure")) return null;
        if (a.StartsWith("(執行") || a.StartsWith("(開始") || a.StartsWith("(結束")) return null;
        // 高空作業車 (動線規範 / 指揮者動作說明 / 人員作業位置說明) 全部 NA
        if (sky.Contains(row)) return (a.Contains("(Y/") || b.Contains("確認人員") || b.Contains("確認日期")) ? "NA" : null;
        if (b.Contains("QC是否改正") || b.Contains("改正日期") || b.Contains("改善完成日期")) return "NA";
        if (b.Contains("SIPP")) return "NA";
        if (Regex.IsMatch(b, "(錶頭干涉|機台干涉|閥件|危險/脆弱管路)")) return "NA";
        if (b.Contains("開孔申請單") || b.Contains("防火田塞") || b.Contains("防火填塞")) return "NA";
        if (a.TrimStart().StartsWith("(Y/") || a.StartsWith("Y/N")) return "Y";
        return null;
    }

    const string Plain = "\u0001";
    public const string MainContractor = "錸恩帕斯";
    class Run { public XElement RPr; public string Text; }

    public static void Apply(ZipArchive z, XElement sd, ChecklistData data, Action<string> log)
    {
        var sstE = z.GetEntry("xl/sharedStrings.xml");
        var sis = new List<XElement>();
        if (sstE != null) using (var s = sstE.Open()) sis = XDocument.Load(s, LoadOptions.PreserveWhitespace).Root.Elements(X("si")).ToList();
        var stE = z.GetEntry("xl/styles.xml");
        XDocument styles; using (var s = stE.Open()) styles = XDocument.Load(s, LoadOptions.PreserveWhitespace);
        var fonts = styles.Root.Element(X("fonts"));
        var xfs = styles.Root.Element(X("cellXfs"));

        Func<XElement, string> text = c =>
        {
            string t = (string)c.Attribute("t");
            if (t == "inlineStr") return string.Concat(c.Descendants(X("t")).Select(e => e.Value));
            var v = c.Element(X("v")); if (v == null) return "";
            int i; if (t == "s" && int.TryParse(v.Value, out i) && i < sis.Count) return string.Concat(sis[i].Elements().Where(e => e.Name.LocalName != "rPh").DescendantsAndSelf(X("t")).Select(e => e.Value));
            return v.Value;
        };
        Func<string, int> rowOf = r => int.Parse(Regex.Match(r, @"\d+").Value);
        Func<string, string> colOf = r => Regex.Match(r, "^[A-Z]+").Value;
        var cells = sd.Descendants(X("c")).ToList();
        Func<string, int> findRow = key => cells.Where(c => text(c).Contains(key)).Select(c => rowOf((string)c.Attribute("r"))).DefaultIfEmpty(-1).First();
        Func<string, int> findStepRow = key => cells.Where(c => colOf((string)c.Attribute("r")) == "C" && text(c).Contains(key)).Select(c => rowOf((string)c.Attribute("r"))).DefaultIfEmpty(-1).First();

        int turnRow = findRow("Turn on executing"), hookRow = findRow("Hook up executing"), testRow = findStepRow("管路測試");
        string K = data.Kind;
        if (turnRow < 0) { log("⚠ " + K + " 步驟說明：找不到 Turn on executing 列，略過自動填 Y/NA"); return; }
        if (hookRow < 0) hookRow = turnRow;   // BA 沒有 Hook up executing 段：Turn on 以前都算 Pre hook up
        // 管路測試起連續的 品質/Quality/SWAGELOK 列 = 保壓相關，檢點日期不填
        var testRows = new HashSet<int>();
        if (testRow > 0)
        {
            var stepName = cells.Where(c => colOf((string)c.Attribute("r")) == "C").ToDictionary(c => rowOf((string)c.Attribute("r")), c => text(c));
            testRows.Add(testRow);
            for (int r = testRow + 1; r < turnRow; r++)
            {
                string n; if (!stepName.TryGetValue(r, out n) || n.Trim() == "") continue;
                if (n.Contains("品質") || n.Contains("Quality") || n.ToUpperInvariant().Contains("SWAGELOK")) testRows.Add(r); else break;
            }
        }
        var sky = cells.Where(c => colOf((string)c.Attribute("r")) == "C" && text(c).Contains("高空作業車")).Select(c => rowOf((string)c.Attribute("r"))).ToArray();

        int nY = 0, nNA = 0;
        // 1) 步驟說明 (P、W 欄)，Turn on 以前
        foreach (var c in cells)
        {
            string r = (string)c.Attribute("r"); string col = colOf(r); int row = rowOf(r);
            if ((col != "P" && col != "W") || row <= 20 || row >= turnRow) continue;
            int cnt = FillCell(c, sis, fonts, xfs, (b, a) => Decide(b, a, row, sky));
            if (cnt > 0) { string t = text(c); nY += Regex.Matches(t, @"_Y_").Count; nNA += Regex.Matches(t, @"_NA_").Count; }
        }
        // 2) 施作期間：Pre hook up / Hook up / Turn on 日期
        Func<DateTime?, string> f = d => d == null ? null : d.Value.ToString("MM/dd");   // 施作期間、檢點日期不寫年
        var period = cells.FirstOrDefault(c => { var t = text(c); return t.Contains("Pre hook up") && t.Contains("Turn on") && t.Contains("___"); });
        if (period != null)
            FillCell(period, sis, fonts, xfs, (b, a) =>
            {
                string l = b.Split('\n').Last();
                if (l.Contains("Pre hook up")) return f(data.ApplyDate);
                if (l.Contains("Hook up")) return f(data.InspectDate);
                if (l.Contains("Turn on")) return f(data.TurnOnDate);
                return null;
            });
        // 施作廠商：主承攬商 = 錸恩帕斯 (一般黑字)
        var vendor = cells.FirstOrDefault(c => { var t = text(c); return t.Contains("主承攬商") && t.Contains("___"); });
        if (vendor != null)
            FillCell(vendor, sis, fonts, xfs, (b, a) => b.Split('\n').Last().Contains("主承攬商") ? Plain + MainContractor : null);
        // 3) 檢點日期 Check Date：Hook up executing 以前填 PRE HOOK UP 日；以後填 HOOK UP 日；管路測試起 (保壓日期，管控表沒有) 不填
        var hdr = cells.FirstOrDefault(c => text(c).Contains("Check Date"));
        int nDate = 0;
        if (hdr != null)
        {
            string dcol = colOf((string)hdr.Attribute("r")); int hdrRow = rowOf((string)hdr.Attribute("r"));
            var grayXf = new Dictionary<string, string>();
            foreach (var c in cells.Where(c => colOf((string)c.Attribute("r")) == "C").ToList())
            {
                int row = rowOf((string)c.Attribute("r"));
                if (row <= hdrRow || row >= turnRow || row == hookRow || text(c).Trim() == "") continue;
                DateTime? d = testRows.Contains(row) ? null : row < hookRow ? data.ApplyDate : data.InspectDate;
                if (d == null) continue;
                var dc = GetCell(sd, dcol + row);
                string st = (string)dc.Attribute("s") ?? "0", ns;
                if (!grayXf.TryGetValue(st, out ns)) grayXf[st] = ns = GrayStyle(fonts, xfs, st);
                dc.Elements().Remove(); var ta = dc.Attribute("t"); if (ta != null) ta.Remove();
                dc.SetAttributeValue("s", ns); dc.SetAttributeValue("t", "inlineStr");
                dc.Add(new XElement(X("is"), new XElement(X("t"), f(d))));
                nDate++;
            }
        }
        // 樣式有新增 → 寫回 styles.xml
        fonts.SetAttributeValue("count", fonts.Elements(X("font")).Count());
        xfs.SetAttributeValue("count", xfs.Elements(X("xf")).Count());
        stE.Delete();
        var ne = z.CreateEntry("xl/styles.xml", CompressionLevel.Optimal);
        using (var s = ne.Open()) using (var w = XmlWriter.Create(s, new XmlWriterSettings { Encoding = new UTF8Encoding(false) })) styles.Save(w);
        log(K + " 步驟說明：已填 Y " + nY + " 個、NA " + nNA + " 個、焊機廠牌 Swagelok；檢點日期 " + nDate + " 列 (管路測試起的保壓日期不填)");
        if (data.TurnOnDate == null) log(K + " 施作期間：管控表沒有 Turn on 日期，Turn on 留空");
    }

    static XElement GetCell(XElement sd, string refName)
    {
        int rn = int.Parse(Regex.Match(refName, @"\d+").Value); int ci = XlsxReader.ColIndex(refName);
        var row = sd.Elements(X("row")).FirstOrDefault(r => (int)r.Attribute("r") == rn);
        if (row == null)
        {
            row = new XElement(X("row"), new XAttribute("r", rn));
            var after = sd.Elements(X("row")).FirstOrDefault(r => (int)r.Attribute("r") > rn);
            if (after != null) after.AddBeforeSelf(row); else sd.Add(row);
        }
        foreach (var c in row.Elements(X("c")))
        {
            int cc = XlsxReader.ColIndex((string)c.Attribute("r"));
            if (cc == ci) return c;
            if (cc > ci) { var nc = new XElement(X("c"), new XAttribute("r", refName)); c.AddBeforeSelf(nc); return nc; }
        }
        var n2 = new XElement(X("c"), new XAttribute("r", refName)); row.Add(n2); return n2;
    }

    // 複製儲存格樣式，字改淺灰
    static string GrayStyle(XElement fonts, XElement xfs, string style)
    {
        var xfList = xfs.Elements(X("xf")).ToList();
        int si; int.TryParse(style, out si); if (si >= xfList.Count) si = 0;
        var xf = new XElement(xfList[si]);
        int fid = (int?)xf.Attribute("fontId") ?? 0;
        var font = new XElement(fonts.Elements(X("font")).ElementAt(fid));
        font.Elements(X("color")).Remove();
        var col = new XElement(X("color"), new XAttribute("rgb", Gray));
        var sz = font.Element(X("sz"));
        if (sz != null) sz.AddBeforeSelf(col); else font.AddFirst(col);
        fonts.Add(font);
        xf.SetAttributeValue("fontId", fonts.Elements(X("font")).Count() - 1);
        xf.SetAttributeValue("applyFont", 1);
        xfs.Add(xf);
        return (xfs.Elements(X("xf")).Count() - 1).ToString();
    }

    // 把儲存格文字裡的 ____ 空格填上值 (淺灰、小字、會計用單底線)；回傳填了幾個
    static int FillCell(XElement c, List<XElement> sis, XElement fonts, XElement xfs, Func<string, string, string> decide)
    {
        var runs = new List<Run>();
        string t = (string)c.Attribute("t");
        int sIdx; int.TryParse((string)c.Attribute("s"), out sIdx);
        XElement baseRpr = CellFontRpr(fonts, xfs, sIdx);
        IEnumerable<XElement> src = null;
        if (t == "s") { int i; if (int.TryParse((string)c.Element(X("v")), out i) && i < sis.Count) src = sis[i].Elements(); }
        else if (t == "inlineStr") src = c.Element(X("is")).Elements();
        if (src == null) return 0;
        foreach (var e in src)
        {
            if (e.Name == X("t")) runs.Add(new Run { RPr = baseRpr, Text = e.Value });
            else if (e.Name == X("r")) runs.Add(new Run { RPr = e.Element(X("rPr")) ?? baseRpr, Text = string.Concat(e.Elements(X("t")).Select(x => x.Value)) });
        }
        var chars = new List<KeyValuePair<XElement, char>>();
        foreach (var r in runs) foreach (var ch in r.Text) chars.Add(new KeyValuePair<XElement, char>(r.RPr, ch));
        string all = new string(chars.Select(k => k.Value).ToArray());
        var fills = new List<Tuple<int, int, string>>();
        foreach (Match m in Blank.Matches(all))
        {
            string v = decide(all.Substring(0, m.Index), all.Substring(m.Index + m.Length));
            if (!string.IsNullOrEmpty(v)) fills.Add(Tuple.Create(m.Index, m.Index + m.Length, v));
        }
        if (fills.Count == 0) return 0;
        var outc = new List<KeyValuePair<XElement, char>>(); int pos = 0;
        foreach (var fl in fills)
        {
            outc.AddRange(chars.Skip(pos).Take(fl.Item1 - pos));
            var rp = chars[fl.Item1].Key;
            bool plain = fl.Item3.StartsWith(Plain);   // 開頭是 Plain 記號 → 用原本字型 (黑字)
            string val = plain ? fl.Item3.Substring(Plain.Length) : fl.Item3;
            var gray = plain ? UnderRpr(rp) : GrayRpr(rp);   // 填入的字都加底線，原本的底線看起來不中斷
            int L = fl.Item2 - fl.Item1, pad = Math.Max(1, (L - val.Length) / 2);
            for (int i = 0; i < pad; i++) outc.Add(new KeyValuePair<XElement, char>(rp, '_'));
            foreach (var ch in val) outc.Add(new KeyValuePair<XElement, char>(gray, ch));
            for (int i = 0; i < Math.Max(1, L - pad - val.Length); i++) outc.Add(new KeyValuePair<XElement, char>(rp, '_'));
            pos = fl.Item2;
        }
        outc.AddRange(chars.Skip(pos));
        var isEl = new XElement(X("is"));
        XElement cur = null; var sb = new StringBuilder();
        Action flush = () =>
        {
            if (sb.Length == 0) return;
            var r = new XElement(X("r"));
            if (cur != null) r.Add(new XElement(X("rPr"), cur.Elements().Select(k => new XElement(k))));
            r.Add(new XElement(X("t"), new XAttribute(XNamespace.Xml + "space", "preserve"), sb.ToString()));
            isEl.Add(r); sb.Clear();
        };
        foreach (var k in outc) { if (k.Key != cur) { flush(); cur = k.Key; } sb.Append(k.Value); }
        flush();
        c.Elements().Remove(); c.SetAttributeValue("t", "inlineStr"); c.Add(isEl);
        return fills.Count;
    }

    static XElement CellFontRpr(XElement fonts, XElement xfs, int sIdx)
    {
        var xfList = xfs.Elements(X("xf")).ToList(); if (sIdx >= xfList.Count) sIdx = 0;
        int fid = (int?)xfList[sIdx].Attribute("fontId") ?? 0;
        var font = fonts.Elements(X("font")).ElementAt(fid);
        var r = new XElement(X("rPr"));
        foreach (var e in font.Elements()) r.Add(new XElement(e.Name.LocalName == "name" ? X("rFont") : e.Name, e.Attributes()));
        return Sort(r);
    }

    static readonly Dictionary<XElement, XElement> grayCache = new Dictionary<XElement, XElement>();
    static XElement GrayRpr(XElement rp)
    {
        XElement g; if (grayCache.TryGetValue(rp, out g)) return g;
        g = new XElement(rp);
        double size = 11; var sz = g.Element(X("sz"));
        if (sz != null) double.TryParse((string)sz.Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out size);
        g.Elements().Where(e => e.Name.LocalName == "color" || e.Name.LocalName == "sz" || e.Name.LocalName == "u").Remove();
        g.Add(new XElement(X("color"), new XAttribute("rgb", Gray)));
        g.Add(new XElement(X("sz"), new XAttribute("val", Math.Max(6, Math.Round(size * 0.75, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture))));
        g.Add(new XElement(X("u"), new XAttribute("val", "singleAccounting")));
        g = Sort(g); grayCache[rp] = g; return g;
    }
    // 原字型 + 會計用單底線 (黑字填入用)
    static readonly Dictionary<XElement, XElement> underCache = new Dictionary<XElement, XElement>();
    static XElement UnderRpr(XElement rp)
    {
        XElement g; if (underCache.TryGetValue(rp, out g)) return g;
        g = new XElement(rp);
        g.Elements().Where(e => e.Name.LocalName == "u").Remove();
        g.Add(new XElement(X("u"), new XAttribute("val", "singleAccounting")));
        g = Sort(g); underCache[rp] = g; return g;
    }
    static XElement Sort(XElement r)
    {
        var kids = r.Elements().ToList(); kids.ForEach(k => k.Remove());
        foreach (var k in kids.OrderBy(k => { int i = Array.IndexOf(RprOrder, k.Name.LocalName); return i < 0 ? 99 : i; })) r.Add(k);
        return r;
    }
}
