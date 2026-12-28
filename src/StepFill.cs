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
    static string Decide(string before, string after, bool sky, string serial)
    {
        string b = before.Split('\n').Last(), a = after.Split('\n').First();
        if (b.Contains("Brand") || b.Contains("焊機廠牌")) return "Swagelok";
        if (b.Contains("簽名") && !b.Contains("確認人員")) return null;
        if (b.Contains("序號") || b.Contains("Welding machine No")) return string.IsNullOrEmpty(serial) ? null : serial;   // 焊機序號 (依焊機廠商)
        if (b.Contains("EMO數量")) return null;
        if (a.StartsWith("(執行") || a.StartsWith("(開始") || a.StartsWith("(結束") || a.StartsWith("(數值")) return null;
        // 高空作業車 (動線規範 / 指揮者動作說明 / 人員作業位置說明) 全部 NA
        if (sky) return (Regex.IsMatch(a, @"^\s*\(?\s*Y\s*/") || b.Contains("確認人員") || b.Contains("確認日期")) ? "NA" : null;
        if (b.Contains("是否改正") || b.Contains("Correction or not") || b.Contains("改正日期") || b.Contains("改善完成日期") || b.TrimEnd().EndsWith("Date")) return "NA";
        if (b.Contains("SIPP")) return "NA";
        if (Regex.IsMatch(b, "(錶頭干涉|機台干涉|閥件[(（]圖面|危險/脆弱管路|消防灑水設備)")) return "NA";
        if (b.Contains("開孔申請單") || b.Contains("防火田塞") || b.Contains("防火填塞")) return "NA";
        if (Regex.IsMatch(a, @"^\s*\(?\s*Y\s*/")) return "Y";
        return null;
    }

    const string Plain = "\u0001";
    public const string MainContractor = "錸恩帕斯";
    class Run { public XElement RPr; public string Text; }

    public static void Apply(ZipArchive z, XElement sd, ChecklistData data, Layout L, Action<string> log)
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

        string K = data.Kind;
        // 設備需求 壓力 / 流量：依單線圖填數字 (淺灰小字)
        if (L.PressBlank != null || L.FlowBlank != null)
            for (int i = 0; i < data.Lines.Count; i++)
            {
                var g = data.Lines[i]; int r = L.FirstRow + i;
                foreach (var col in new[] { L.PressBlank, L.FlowBlank }.Where(x => x != null).Distinct())
                {
                    var c = cells.FirstOrDefault(x => (string)x.Attribute("r") == col + r);
                    if (c == null) continue;
                    FillCell(c, sis, fonts, xfs, (b, a) =>
                    {
                        bool flow = b.Contains("Flow") || b.Contains("流量");
                        if (flow) return col == L.FlowBlank ? ChecklistWriter.Num(g.Flow) : null;
                        return (b.Contains("Pressure") || b.Contains("壓力")) && col == L.PressBlank ? ChecklistWriter.Num(g.Pressure) : null;
                    });
                }
            }
        // SG 工程名稱置中
        if (K == "SG" && L.Project != null)
        {
            var pc = cells.FirstOrDefault(x => (string)x.Attribute("r") == L.Project);
            if (pc != null) pc.SetAttributeValue("s", CenterStyle(xfs, (string)pc.Attribute("s") ?? "0"));
        }
        DateTime? turnOn = K == "BG" ? data.TurnOnDate : null;   // Turn on 日期只有 BG 填，SG / NG / BA 不填
        bool hasHeat = data.Lines.Any(l => l.Heating == "Y");
        int turnRow = findRow("Turn on executing"), hookRow = findRow("Hook up executing"), otherRow = -1;
        if (turnRow < 0) { log("⚠ " + K + " 步驟說明：找不到 Turn on executing 列，略過自動填 Y/NA"); return; }
        if (hookRow < 0) hookRow = turnRow;   // BA 沒有 Hook up executing 段：Turn on 以前都算 Pre hook up
        otherRow = cells.Where(c => text(c).Contains("其他 Other") && rowOf((string)c.Attribute("r")) > turnRow).Select(c => rowOf((string)c.Attribute("r"))).DefaultIfEmpty(int.MaxValue).First();
        var hdr = cells.FirstOrDefault(c => text(c).Contains("Check Date"));
        var stepHdr = cells.FirstOrDefault(c => text(c).Contains("Step Description"));
        if (hdr == null || stepHdr == null) { log("⚠ " + K + " 步驟說明：找不到 步驟說明 / 檢點日期 欄，略過"); return; }
        string dcol = colOf((string)hdr.Attribute("r")); int hdrRow = rowOf((string)hdr.Attribute("r"));
        int c1 = XlsxReader.ColIndex((string)stepHdr.Attribute("r")), c2 = XlsxReader.ColIndex((string)hdr.Attribute("r"));
        var stepName = new Dictionary<int, string>();
        foreach (var c in cells.Where(c => colOf((string)c.Attribute("r")) == "C")) stepName[rowOf((string)c.Attribute("r"))] = text(c);
        Func<int, string> nameOf = r => { string n; return stepName.TryGetValue(r, out n) ? n : ""; };
        Func<int, bool> sky = r => nameOf(r).Contains("高空作業車");
        Func<int, bool> heatRow = r => K == "SG" && (nameOf(r).Contains("加熱帶") || nameOf(r).Contains("N2 purge"));
        // Y/NA 填到哪：BG 連 Turn on 段也填 (到「其他 Other」前)，其他種類只填到 Turn on 前
        int fillEnd = K == "BG" ? otherRow : turnRow;

        int nY = 0, nNA = 0;
        // 1) 步驟說明 (步驟說明欄 ~ 檢點日期欄之間)
        foreach (var c in cells)
        {
            string r = (string)c.Attribute("r"); int ci = XlsxReader.ColIndex(r); int row = rowOf(r);
            if (ci < c1 || ci >= c2 || row <= hdrRow || row >= fillEnd || heatRow(row)) continue;
            bool sk = sky(row);
            int cnt = FillCell(c, sis, fonts, xfs, (b, a) => Decide(b, a, sk, data.WelderSerial));
            if (cnt > 0) { string t = text(c); nY += Regex.Matches(t, @"_Y_").Count; nNA += Regex.Matches(t, @"_NA_").Count; }
        }
        // 2) 施作期間：Pre hook up / Hook up / Turn on 日期
        Func<DateTime?, string> f = d => d == null ? null : d.Value.ToString("MM/dd");   // 施作期間、檢點日期不寫年
        var period = cells.FirstOrDefault(c => { var t = text(c); return t.Contains("Pre hook up") && t.Contains("___"); });
        if (period != null)
            FillCell(period, sis, fonts, xfs, (b, a) =>
            {
                string l = b.Split('\n').Last().ToLowerInvariant();
                if (l.Contains("pre hook up")) return f(data.ApplyDate);
                if (l.Contains("hook up")) return f(data.InspectDate);
                if (l.Contains("turn on")) return f(turnOn);
                return null;
            });
        // 施作廠商：主承攬商 = 錸恩帕斯 (一般黑字)
        var vendor = cells.FirstOrDefault(c => { var t = text(c); return t.Contains("主承攬商") && t.Contains("___"); });
        if (vendor != null)
            FillCell(vendor, sis, fonts, xfs, (b, a) => b.Split('\n').Last().Contains("主承攬商") ? Plain + ControlTable.ContractorShort : null);

        // 3) 檢點日期 Check Date
        //    Pre hook up 段 → PRE HOOK UP 日；Hook up 段 → HOOK UP 日；BG 的 Turn on 段 → TURN ON 日
        //    每段遇到「管路測試」(BG 另含「品質 Quality」) 起到下一段前 = 保壓日，管控表沒有 → 不填
        //    SG 沒有加熱帶 → 加熱帶 / N2 purge 各列填「無需求」
        var testRows = new HashSet<int>();
        int[] bounds = { hdrRow, hookRow, turnRow, otherRow };
        for (int si = 0; si < 3; si++)
        {
            bool hit = false;
            for (int r = bounds[si] + 1; r < Math.Min(bounds[si + 1], 100000); r++)
            {
                string n = nameOf(r);
                if (n.Contains("管路測試") || (K == "BG" && (n.Contains("品質") || n.Contains("Quality")))) hit = true;
                if (hit) testRows.Add(r);
            }
        }
        // 第二次保壓日 (保壓日期 + 1 天)：SG / NG / BA 從「保壓測試」那個步驟開始，同一段之後的列都算第二天；BG 只有一次
        var day2 = new HashSet<int>();
        if (K != "BG")
        {
            var stepText = new Dictionary<int, string>();
            foreach (var c in cells)
            {
                string rf = (string)c.Attribute("r"); int ci = XlsxReader.ColIndex(rf);
                if (ci < c1 || ci >= c2) continue;
                int rn = rowOf(rf); string old; stepText.TryGetValue(rn, out old); stepText[rn] = old + text(c);
            }
            int prev = -1; bool on = false;
            foreach (int r in testRows.OrderBy(x => x))
            {
                if (r != prev + 1 && prev >= 0 && !on) { }   // 新的一段
                string t; stepText.TryGetValue(r, out t);
                if (!on && t != null && t.Contains("保壓測試") && !nameOf(r).Contains("管路測試")) on = true;
                if (on) day2.Add(r);
                prev = r;
            }
        }
        int nDate = 0, nNone = 0;
        var grayXf = new Dictionary<string, string>();
        foreach (var kv in stepName.OrderBy(k => k.Key))
        {
            int row = kv.Key;
            if (row <= hdrRow || row >= otherRow || row == hookRow || row == turnRow || kv.Value.Trim() == "") continue;
            string val;
            if (heatRow(row)) { if (hasHeat) continue; val = "無需求"; nNone++; }
            else
            {
                DateTime? d = testRows.Contains(row) ? (day2.Contains(row) && data.PressureDate != null ? data.PressureDate.Value.AddDays(1) : data.PressureDate) : row < hookRow ? data.ApplyDate : row < turnRow ? data.InspectDate : (K == "BG" ? turnOn : null);
                if (d == null) continue;
                val = f(d); nDate++;
            }
            var dc = GetCell(sd, dcol + row);
            string st = (string)dc.Attribute("s") ?? "0", ns;
            bool none = val == "無需求"; string key = st + (none ? "|none" : "");
            if (!grayXf.TryGetValue(key, out ns)) grayXf[key] = ns = GrayStyle(fonts, xfs, st, none);
            dc.Elements().Remove(); var ta = dc.Attribute("t"); if (ta != null) ta.Remove();
            dc.SetAttributeValue("s", ns); dc.SetAttributeValue("t", "inlineStr");
            dc.Add(new XElement(X("is"), new XElement(X("t"), val)));
        }
        // 4) 列印排版：寬度縮到一頁、「使用說明」前分頁 (第 1 頁放管線表)
        int instrRow = cells.Where(c => text(c).Trim().StartsWith("使用說明")).Select(c => rowOf((string)c.Attribute("r"))).DefaultIfEmpty(-1).First();
        AdjustPrint(sd.Parent, instrRow);
        try { Paginate(z, sd.Parent, fonts, instrRow, L.FirstRow, cells, text, rowOf, colOf, log); }
        catch (Exception ex) { log("⚠ 自動分頁計算失敗，沿用範本分頁：" + ex.Message); }
        // 樣式有新增 → 寫回 styles.xml
        fonts.SetAttributeValue("count", fonts.Elements(X("font")).Count());
        xfs.SetAttributeValue("count", xfs.Elements(X("xf")).Count());
        stE.Delete();
        var ne = z.CreateEntry("xl/styles.xml", CompressionLevel.Optimal);
        using (var s = ne.Open()) using (var w = XmlWriter.Create(s, new XmlWriterSettings { Encoding = new UTF8Encoding(false) })) styles.Save(w);
        log(K + " 步驟說明：已填 Y " + nY + " 個、NA " + nNA + " 個、焊機廠牌 Swagelok；檢點日期 " + nDate + " 列" + (data.PressureDate == null ? " (沒填保壓日期，保壓相關列留空)" : "") + (nNone > 0 ? "、加熱帶無需求 " + nNone + " 列" : ""));
        if (turnOn == null && K == "BG") log("BG 沒有填 Turn on 日期 (要手填)，Turn on 相關欄位留空");
    }

    static readonly string[] WsOrder = { "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing" };
    static void InsertInOrder(XElement ws, XElement e)
    {
        int idx = Array.IndexOf(WsOrder, e.Name.LocalName);
        var after = ws.Elements().LastOrDefault(x => { int i = Array.IndexOf(WsOrder, x.Name.LocalName); return i >= 0 && i < idx; });
        if (after != null) after.AddAfterSelf(e); else ws.AddFirst(e);
    }
    static void AdjustPrint(XElement ws, int instrRow)
    {
        // 寬度一頁、高度不限 (列數變多時 Excel 自己往下分頁，不會把欄位切到另一頁)
        var pr = ws.Element(X("sheetPr"));
        if (pr == null) { pr = new XElement(X("sheetPr")); ws.AddFirst(pr); }
        var fit = pr.Element(X("pageSetUpPr"));
        if (fit == null) { fit = new XElement(X("pageSetUpPr")); var o = pr.Element(X("outlinePr")); if (o != null) o.AddAfterSelf(fit); else pr.Add(fit); }
        fit.SetAttributeValue("fitToPage", 1);
        var ps = ws.Element(X("pageSetup"));
        if (ps == null) { ps = new XElement(X("pageSetup")); InsertInOrder(ws, ps); }
        ps.SetAttributeValue("fitToWidth", 1); ps.SetAttributeValue("fitToHeight", 0);
        // 分頁由 Paginate 計算 (第 1 頁放得下整張管線表就從「使用說明」換頁，放不下就接著往下排)
    }

    // 依列高 / 欄寬 / 紙張算每頁放得下多少列，盡量填滿；換頁優先斷在大段落標題 (…日期+檢查人簽名) 前，步驟不切開
    static void Paginate(ZipArchive z, XElement ws, XElement fonts, int instrRow, int firstData, List<XElement> cells,
        Func<XElement, string> text, Func<string, int> rowOf, Func<string, string> colOf, Action<string> log)
    {
        if (instrRow < 2) return;
        // 列印範圍、標題列
        string wbx; using (var st = z.GetEntry("xl/workbook.xml").Open()) using (var rd = new StreamReader(st)) wbx = rd.ReadToEnd();
        var pa = Regex.Match(wbx, @"_xlnm\.Print_Area""[^>]*>[^<]*supervisor[^<]*!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)<");
        var pt = Regex.Match(wbx, @"_xlnm\.Print_Titles""[^>]*>[^<]*supervisor[^<]*!\$?(\d+):\$?(\d+)<");
        var sfp = ws.Element(X("sheetFormatPr"));
        double defH = sfp != null && sfp.Attribute("defaultRowHeight") != null ? double.Parse((string)sfp.Attribute("defaultRowHeight"), CultureInfo.InvariantCulture) : 15;
        var heights = new Dictionary<int, double>(); var hidden = new HashSet<int>();
        foreach (var r in ws.Element(X("sheetData")).Elements(X("row")))
        {
            int rn = (int)r.Attribute("r");
            if ((string)r.Attribute("hidden") == "1") hidden.Add(rn);
            if (r.Attribute("ht") != null) heights[rn] = double.Parse((string)r.Attribute("ht"), CultureInfo.InvariantCulture);
        }
        Func<int, double> H = r => hidden.Contains(r) ? 0 : (heights.ContainsKey(r) ? heights[r] : defH);
        int lastRow = pa.Success ? int.Parse(pa.Groups[4].Value) : heights.Keys.DefaultIfEmpty(instrRow).Max();
        int colA = pa.Success ? XlsxReader.ColIndex(pa.Groups[1].Value + "1") : 0, colB = pa.Success ? XlsxReader.ColIndex(pa.Groups[3].Value + "1") : 40;
        // 欄寬 → 點
        double fsz = 11; var f0 = fonts.Elements(X("font")).FirstOrDefault();
        if (f0 != null && f0.Element(X("sz")) != null) double.TryParse((string)f0.Element(X("sz")).Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out fsz);
        double mdw = Math.Round(7 * fsz / 11.0);
        double defW = sfp != null && sfp.Attribute("defaultColWidth") != null ? double.Parse((string)sfp.Attribute("defaultColWidth"), CultureInfo.InvariantCulture) : 9;
        var colW = new Dictionary<int, double>();
        var cols = ws.Element(X("cols"));
        if (cols != null)
            foreach (var c in cols.Elements(X("col")))
            {
                int mn = (int)c.Attribute("min") - 1, mx = (int)c.Attribute("max") - 1;
                double w = (string)c.Attribute("hidden") == "1" ? 0 : double.Parse((string)c.Attribute("width") ?? "0", CultureInfo.InvariantCulture);
                for (int i = mn; i <= mx && i <= colB; i++) colW[i] = w;
            }
        double totalW = 0;
        for (int i = colA; i <= colB; i++)
        {
            double w = colW.ContainsKey(i) ? colW[i] : defW;
            totalW += Math.Truncate((256 * w + Math.Truncate(128 / mdw)) / 256 * mdw) * 0.75;
        }
        // 紙張 (點)
        var ps = ws.Element(X("pageSetup")); var pm = ws.Element(X("pageMargins"));
        int paper = ps != null && ps.Attribute("paperSize") != null ? (int)ps.Attribute("paperSize") : 9;
        double pw = paper == 8 ? 841.9 : paper == 9 ? 595.3 : 612, ph = paper == 8 ? 1190.6 : paper == 9 ? 841.9 : 792;
        if ((string)ps.Attribute("orientation") == "landscape") { var t = pw; pw = ph; ph = t; }
        Func<string, double> mg = n => pm != null && pm.Attribute(n) != null ? double.Parse((string)pm.Attribute(n), CultureInfo.InvariantCulture) * 72 : 54;
        double scale = Math.Min(1.0, Math.Floor((pw - mg("left") - mg("right")) / totalW * 100) / 100);
        double cap = (ph - mg("top") - mg("bottom")) / scale * 0.97;   // 留 3% 誤差
        if (pt.Success) for (int r = int.Parse(pt.Groups[1].Value); r <= int.Parse(pt.Groups[2].Value); r++) cap -= H(r);
        // 可以斷頁的位置：步驟開頭 (C 欄有字) 或段落標題列
        var stepStart = new HashSet<int>(); var header = new HashSet<int>();
        for (int r = firstData; r < instrRow; r++) stepStart.Add(r);   // 管線表每一列都可斷
        stepStart.Add(instrRow); header.Add(instrRow);                  // 「使用說明」視同段落標題
        foreach (var c in cells)
        {
            string rf = (string)c.Attribute("r"); int rn = rowOf(rf); if (rn <= instrRow) continue;
            string col = colOf(rf), t = text(c);
            if (col == "C" && t.Trim() != "") stepStart.Add(rn);
            if ((col == "A" || col == "B") && t.Contains("檢查人簽名")) header.Add(rn);
        }
        // 段落標題後面緊接的「步驟名稱」等表頭列也算在標題裡
        var breaks = new List<int>();
        int start = pa.Success ? int.Parse(pa.Groups[2].Value) : 1;
        if (pt.Success && start <= int.Parse(pt.Groups[2].Value)) start = int.Parse(pt.Groups[2].Value) + 1;
        // 第 1 頁：整張管線表 (到使用說明前) 放得下 → 直接在使用說明前換頁
        double first = 0; for (int r = start; r < instrRow; r++) first += H(r);
        if (first <= cap) { breaks.Add(instrRow - 1); start = instrRow; }
        while (true)
        {
            double acc = 0; int best = -1, bestHeader = -1;
            int r = start;
            for (; r <= lastRow; r++)
            {
                if (r > start && (stepStart.Contains(r) || header.Contains(r)))
                {
                    // 段落標題不要孤零零留在頁尾：標題的下一列才算可斷點
                    if (!header.Contains(r - 1) || r - 1 == instrRow) { best = r; if (header.Contains(r) && acc >= cap * 0.55) bestHeader = r; }
                }
                acc += H(r);
                if (acc > cap) break;
            }
            if (r > lastRow) break;                 // 剩下的放得進最後一頁
            int b = bestHeader > 0 ? bestHeader : best;
            if (b <= start) break;                  // 單一步驟比一頁還高，交給 Excel
            breaks.Add(b - 1); start = b;
        }
        var rb = ws.Element(X("rowBreaks"));
        if (rb == null) { rb = new XElement(X("rowBreaks")); InsertInOrder(ws, rb); }
        rb.RemoveNodes();
        foreach (var id in breaks.Distinct().OrderBy(x => x))
            rb.Add(new XElement(X("brk"), new XAttribute("id", id), new XAttribute("max", 16383), new XAttribute("man", 1)));
        rb.SetAttributeValue("count", breaks.Count); rb.SetAttributeValue("manualBreakCount", breaks.Count);
        log("列印排版：縮放約 " + Math.Round(scale * 100) + "%，步驟頁 " + breaks.Count + " 頁 (盡量填滿、斷在段落前)");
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

    // 複製儲存格樣式，水平置中
    static string CenterStyle(XElement xfs, string style)
    {
        var xfList = xfs.Elements(X("xf")).ToList();
        int si; int.TryParse(style, out si); if (si >= xfList.Count) si = 0;
        var xf = new XElement(xfList[si]);
        var al = xf.Element(X("alignment"));
        if (al == null) { al = new XElement(X("alignment")); xf.Add(al); }
        al.SetAttributeValue("horizontal", "center"); al.SetAttributeValue("vertical", "center");
        xf.SetAttributeValue("applyAlignment", 1);
        xfs.Add(xf);
        return (xfs.Elements(X("xf")).Count() - 1).ToString();
    }

    // 複製儲存格樣式，字改淺灰
    static string GrayStyle(XElement fonts, XElement xfs, string style) { return GrayStyle(fonts, xfs, style, false); }
    // big = true：「無需求」用黑字、字放大 1.3 倍
    static string GrayStyle(XElement fonts, XElement xfs, string style, bool big)
    {
        var xfList = xfs.Elements(X("xf")).ToList();
        int si; int.TryParse(style, out si); if (si >= xfList.Count) si = 0;
        var xf = new XElement(xfList[si]);
        int fid = (int?)xf.Attribute("fontId") ?? 0;
        var font = new XElement(fonts.Elements(X("font")).ElementAt(fid));
        font.Elements(X("color")).Remove();
        var col = new XElement(X("color"), new XAttribute("rgb", big ? "FF000000" : Gray));
        var sz = font.Element(X("sz"));
        if (sz != null) sz.AddBeforeSelf(col); else font.AddFirst(col);
        if (big)
        {
            double v = 11; if (sz != null) double.TryParse((string)sz.Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out v);
            if (sz == null) { sz = new XElement(X("sz")); col.AddAfterSelf(sz); }
            sz.SetAttributeValue("val", Math.Round(v * 1.3).ToString(CultureInfo.InvariantCulture));
        }
        fonts.Add(font);
        xf.SetAttributeValue("fontId", fonts.Elements(X("font")).Count() - 1);
        xf.SetAttributeValue("applyFont", 1);
        // 檢點日期置中
        var al = xf.Element(X("alignment"));
        if (al == null) { al = new XElement(X("alignment")); xf.Add(al); }
        al.SetAttributeValue("horizontal", "center"); al.SetAttributeValue("vertical", "center");
        xf.SetAttributeValue("applyAlignment", 1);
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
