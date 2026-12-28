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

// ======================= 單線圖解析 =======================
class GasLine
{
    public string Gas = "", TakeOff = "NA", Component = "", Dest = "", Spec = "", Heating = "NA", Source = "";
    public string Flow = "", Pressure = "";   // 圖面流量 / 壓力 (含單位)
    public string Floor = "";                 // 樓層 (L30 格式)
    public string Size = "";                  // 管徑 (POU 端，例 1/2")
    public string Material = "";              // 管路材質 EP / BA / AP (圖面管材)
    public string FlowPressure()
    {
        var parts = new System.Collections.Generic.List<string>();
        if (Pressure != "") parts.Add("壓力 " + Pressure);
        if (Flow != "") parts.Add("流量 " + Flow);
        return parts.Count == 0 ? "(圖面無標示)" : string.Join("   ", parts);
    }
    public bool SpecHasHeat;
    public bool InLocalSupply;   // 位於圖面「Local Supply」區塊之下
}

class DrawingInfo
{
    public string Kind = "";          // "SG" or "BG"
    public string ToolCode = "";      // LOCATION_ID (SG) / EQ (BG)
    public string ToolAlias = "";     // 例：EQ 括號內 (原XXXX)
    public string FileCode = "";      // 檔名內的機台碼
    public string Micap = "";
    public string Area = "";          // 圖框 AREA/DEPT (例 F16 DRY ETCH) → 用來挑設備負責人
    public string Column = "";        // 柱位 (例 5/F)
    public List<GasLine> Lines = new List<GasLine>();
    public List<string> Notes = new List<string>();
}

static class DrawingParser
{
    // 圖面常把氯的小寫 l 打成大寫 I：CI2→Cl2、SiCI4→SiCl4、BCI3→BCl3、HCI→HCl
    public static string FixGasName(string g)
    {
        return Regex.Replace(g ?? "", @"CI(?=\d|$|[^a-z])", "Cl");
    }
    // 目的地編號少一個 -：CH02-SG04 → CH02-SG-04
    public static string FixDest(string d)
    {
        return Regex.Replace(d ?? "", @"\b([A-Za-z0-9]+-[A-Za-z]+)(\d+[A-Za-z]?)\b", "$1-$2");
    }
    // 目的地編號 (例 MF01-EXH-01：TPOC-Port-序號) 的 Port 段是 EXH，且 TPOC 是 MF / Mainframe
    public static bool IsMainframeExhaust(string destId, string component)
    {
        var parts = (destId ?? "").ToUpperInvariant().Split('-');
        bool exh = parts.Length >= 2 && parts.Skip(1).Any(x => x.StartsWith("EXH"));
        bool mf = (parts.Length > 0 && Regex.IsMatch(parts[0], @"^(MF|MAINFRAME)\d*$"))
               || Regex.IsMatch(component ?? "", @"^\s*(MF\d*|Main\s*frame)\b", RegexOptions.IgnoreCase);
        return exh && mf;
    }
    static readonly Regex rxDest = new Regex(@"^\s*\d+(?:[./]\d+)*\s*(?:""|”|″|A|''|inch|nch|in)?\s+([A-Za-z0-9]+-[A-Za-z0-9]+-?\d+[A-Za-z]?)\b", RegexOptions.IgnoreCase);
    static readonly Regex rxSrc = new Regex(@"^(.+?)\s+(\d+(?:/\d+)?\s*(?:""|”|″|'')|\d+A)\s*$");
    static readonly Regex rxTake = new Regex(@"^[A-Za-z0-9][A-Za-z0-9_\-\.]{4,}$");
    static readonly Regex rxTool = new Regex(@"^[A-Z][A-Z0-9]{5,14}$");

    class Chunk { public double X, Y, X1, S; public string T; public override string ToString() { return T; } }

    static List<Chunk> Merge(List<TextRun> runs)
    {
        var rs = runs.Where(r => r.Text.Trim().Length > 0).OrderBy(r => r.Y).ThenBy(r => r.X).ToList();
        var used = new bool[rs.Count]; var res = new List<Chunk>();
        for (int i = 0; i < rs.Count; i++)
        {
            if (used[i]) continue; used[i] = true;
            var c = new Chunk { X = rs[i].X, Y = rs[i].Y, X1 = rs[i].X1, S = rs[i].Size, T = rs[i].Text };
            bool grew = true;
            while (grew)
            {
                grew = false; int best = -1; double bx = double.MaxValue;
                for (int j = 0; j < rs.Count; j++)
                {
                    if (used[j]) continue; var r = rs[j];
                    if (Math.Abs(r.Y - c.Y) > 0.35 * Math.Min(c.S, r.Size)) continue;
                    if (Math.Abs(r.Size - c.S) > 0.3 * Math.Max(r.Size, c.S)) continue;
                    double gap = r.X - c.X1;
                    if (gap < -0.5 * c.S || gap > 0.6 * c.S) continue;
                    if (r.X < bx) { bx = r.X; best = j; }
                }
                if (best >= 0)
                {
                    var r = rs[best]; used[best] = true; grew = true;
                    double gap = r.X - c.X1; c.T += (gap > 0.18 * c.S ? " " : "") + r.Text; c.X1 = Math.Max(c.X1, r.X1);
                }
            }
            c.T = Regex.Replace(c.T, @"\s+", " ").Trim();
            res.Add(c);
        }
        return res;
    }
    // 3F → L30、L30 → L30
    public static string NormFloor(string f)
    {
        f = (f ?? "").Trim().ToUpperInvariant();
        var m = Regex.Match(f, @"^(\d+)F$"); if (m.Success) return "L" + m.Groups[1].Value + "0";
        m = Regex.Match(f, @"^L\.?(\d{2})"); if (m.Success) return "L" + m.Groups[1].Value;   // L.40、L.401/4" (黏在一起)
        return f;
    }
    static bool IsTakeOff(string t)
    {
        t = t.Trim();
        return t == "待排點" || (rxTake.IsMatch(t) && Regex.IsMatch(t, @"\d") && Regex.IsMatch(t, @"[-_]"));
    }
    static bool XOverlap(Chunk a, Chunk b, double slack) { return a.X - slack <= b.X1 && b.X - slack <= a.X1; }
    static string StripParen(string s) { return Regex.Replace(s, @"\s*[\(（][^\)）]*[\)）]", "").Trim(); }

    public static DrawingInfo Parse(string path)
    {
        var info = new DrawingInfo();
        var fm = Regex.Match(Path.GetFileNameWithoutExtension(path).ToUpperInvariant(), @"(?<![A-Z0-9])([A-Z]{4,6}[A-Z0-9]{4,6})(?![A-Z0-9])");
        // 只採用同時包含字母與數字的片段
        foreach (Match m in Regex.Matches(Path.GetFileNameWithoutExtension(path).ToUpperInvariant(), @"[A-Z0-9]{8,12}"))
            if (Regex.IsMatch(m.Value, "[A-Z]") && Regex.IsMatch(m.Value, "[0-9]") && Regex.IsMatch(m.Value, "^[A-Z]{3}")) { info.FileCode = m.Value; break; }

        List<double[]> sizes;
        var pages = PdfTextExtractor.Extract(path, out sizes);
        info.Notes.Add("PDF：" + pages.Count + " 頁，文字 " + pages.Sum(p => p.Count) + " 段");
        if (pages.Sum(p => p.Count) == 0) info.Notes.Add("PDF 內讀不到文字 (可能是掃描檔或文字已轉成線條)，請改拖入繪圖用 Excel");
        int sgHits = 0, bgHits = 0; bool hasLoc = false, hasEq = false, hasSpecial = false;
        string toolIdCode = "", titleCode = "", titleAlias = ""; double titleSize = 0;
        for (int pi = 0; pi < pages.Count; pi++)
        {
            var ch = Merge(pages[pi]);
            // 樓層跟目的地黏成一塊 (例「3F 1/4" Nolabel06-SG-04」) → 拆開
            foreach (var c in ch.ToList())
            {
                var fsm = Regex.Match(c.T, @"^\s*(\d{1,2}F|L\.?\d{2})\s*(\d+(?:[./]\d+)*\s*(?:""|”|″|inch|nch|in).*)$", RegexOptions.IgnoreCase);
                if (!fsm.Success || !rxDest.IsMatch(fsm.Groups[2].Value)) continue;
                double w = (c.X1 - c.X) / Math.Max(1, c.T.Length), split = c.X + w * (fsm.Groups[2].Index);
                ch.Add(new Chunk { X = c.X, Y = c.Y, X1 = split, S = c.S, T = fsm.Groups[1].Value });
                c.X = split; c.T = fsm.Groups[2].Value;
            }
            // ---- 標題欄資訊 ----
            foreach (var c in ch)
            {
                string t = c.T;
                if (Regex.IsMatch(t, @"^Special\s*Gas$", RegexOptions.IgnoreCase)) hasSpecial = true;
                bool isLoc = Regex.IsMatch(t, @"LOCATION[\s_]*ID", RegexOptions.IgnoreCase);
                bool isEq = Regex.IsMatch(t, @"^EQ\s*[:：]?\s*", RegexOptions.IgnoreCase) && !Regex.IsMatch(t, @"^EQ\s*\(", RegexOptions.IgnoreCase) && t.Length < 40;
                bool isMicap = Regex.IsMatch(t, @"^(MICAP|MiCAP)\b.*[:：]?", RegexOptions.IgnoreCase) || Regex.IsMatch(t, @"TOOL\s*ID", RegexOptions.IgnoreCase) || t.Contains("工單案號");
                if (isLoc || isEq)
                {
                    string inline = Regex.Replace(t, @"^.*?(LOCATION[\s_]*ID|EQ)\s*[:：]?\s*", "", RegexOptions.IgnoreCase).Trim();
                    string val = inline.Length >= 6 ? inline : RightValue(ch, c, s => Regex.IsMatch(StripParen(s).Replace(" ", ""), @"^[A-Z][A-Z0-9]{5,14}$"));
                    if (!string.IsNullOrEmpty(val))
                    {
                        var am = Regex.Match(val, @"原\s*([A-Z0-9]{6,})"); if (am.Success) info.ToolAlias = am.Groups[1].Value;
                        string main = StripParen(val).Replace(" ", "");
                        if (rxTool.IsMatch(main)) { info.ToolCode = main; if (isLoc) hasLoc = true; else hasEq = true; }
                    }
                }
                if (t.Contains("柱位") && string.IsNullOrEmpty(info.Column))
                {
                    var im = Regex.Match(t, @"柱位\s*(?:Column)?\s*[:：]\s*(\S.*)$");
                    string v = im.Success ? im.Groups[1].Value.Trim() : RightValue(ch, c, x => Regex.IsMatch(x.Trim(), @"^[0-9A-Z]{1,4}\s*/\s*[0-9A-Z.]{1,5}$"));
                    if (!string.IsNullOrEmpty(v)) info.Column = Regex.Replace(v, @"\s+", "");
                }
                // 直版圖框：「TOOL ID」欄填的是機台碼 (例 L2GPL20200)
                if (Regex.IsMatch(t, @"^TOOL\s*ID$", RegexOptions.IgnoreCase) && toolIdCode == "")
                {
                    string v = RightValue(ch, c, x => Regex.IsMatch(x.Trim(), @"^[A-Z][A-Z0-9]{5,14}$") && Regex.IsMatch(x, @"\d"));
                    if (!string.IsNullOrEmpty(v)) toolIdCode = v.Trim();
                }
                // 大標題 (例 L2GPL20200-V0、TALNL2H700(原TALNL25400)-1-V0)
                var tm = Regex.Match(t.Replace(" ", ""), @"^([A-Z][A-Z0-9]{5,14})(?:\(原([A-Z0-9]+)\))?(?:-[A-Z0-9]+)*-V\d+$");
                if (tm.Success && c.S > titleSize) { titleSize = c.S; titleCode = tm.Groups[1].Value; titleAlias = tm.Groups[2].Value; }
                // AREA/DEPT：F16 DRY ETCH (值在同一塊或右邊)
                var areaM = Regex.Match(t, @"^AREA\s*/\s*DEPT\s*[：:]?\s*(.*)$", RegexOptions.IgnoreCase);
                if (areaM.Success && info.Area == "")
                {
                    string v = areaM.Groups[1].Value.Trim();
                    if (v == "")
                    {
                        var rv = ch.Where(x => x != c && x.X >= c.X1 - 2 && Math.Abs(x.Y - c.Y) < 0.8 * c.S && x.S > 0.7 * c.S && x.T.Trim() != "")
                                   .OrderBy(x => x.X).FirstOrDefault();
                        if (rv != null) v = rv.T;
                    }
                    info.Area = v.Trim();
                }
                if (isMicap && string.IsNullOrEmpty(info.Micap))
                {
                    string v = RightValue(ch, c, s => Regex.IsMatch(s.Trim(), @"^\d{6,9}$"));
                    if (!string.IsNullOrEmpty(v)) info.Micap = v.Trim();
                }
            }
            // ---- 管線 ----
            if (Environment.GetEnvironmentVariable("DUMPCH") == "1") foreach (var c in ch.OrderBy(c => c.Y).ThenBy(c => c.X)) Console.WriteLine("  ch p" + pi + " x=" + Math.Round(c.X) + " y=" + Math.Round(c.Y) + " s=" + Math.Round(c.S, 1) + " [" + c.T + "]");
            var dests = ch.Where(c => rxDest.IsMatch(c.T)).ToList();
            if (dests.Count == 0) continue;
            double minDestX = dests.Min(d => d.X);
            dests = dests.Where(d => d.X >= minDestX - 1 && d.X < minDestX + 0.15 * sizes[pi][0]).OrderBy(d => d.Y).ToList();
            double destS = dests.Select(d => d.S).OrderBy(x => x).ElementAt(dests.Count / 2);
            var srcs = ch.Where(c => c.X < minDestX * 0.45 && rxSrc.IsMatch(c.T) && !rxDest.IsMatch(c.T) && !c.T.ToUpperInvariant().Contains("SUS") && c.S < destS * 1.8).ToList();
            // 沒標管徑的氣源 (例「NG」)：左側短名稱，正下方有 Take-off 編號或「待排點」
            foreach (var c in ch)
            {
                if (srcs.Contains(c) || c.X >= minDestX * 0.45 || c.S >= destS * 1.8 || !Regex.IsMatch(c.T, @"^[A-Za-z][A-Za-z0-9%/\-\.]{0,14}$") || rxDest.IsMatch(c.T)) continue;
                bool hasTake = ch.Any(t => t.Y > c.Y + 0.3 * c.S && t.Y < c.Y + 2.4 * c.S && XOverlap(t, c, 2 * c.S) && IsTakeOff(t.T));
                if (hasTake) srcs.Add(c);
            }
            var localHdr = ch.Where(c => Regex.IsMatch(c.T, @"^Local\s*Supply$", RegexOptions.IgnoreCase)).Select(c => (double?)c.Y).Min();
            int pageStart = info.Lines.Count;
            foreach (var d in dests)
            {
                var gl = new GasLine();
                string id = FixDest(rxDest.Match(d.T).Groups[1].Value); gl.Dest = FixDest(d.T);
                var szm = Regex.Match(d.T, @"^\s*(\d+(?:[./]\d+)*\s*(?:""|”|″|A|''|inch|nch|in)?)", RegexOptions.IgnoreCase); if (szm.Success) gl.Size = Regex.Replace(szm.Groups[1].Value.Replace("”", "\"").Replace("″", "\"").Replace("''", "\""), @"\s*(inch|nch|in)$", "\"", RegexOptions.IgnoreCase).Trim();
                if (id.ToUpperInvariant().Contains("-SG-")) sgHits++; if (id.ToUpperInvariant().Contains("-BG-")) bgHits++;
                // component: 目的地正下方
                var comp = ch.Where(c => c != d && c.Y > d.Y + 0.3 * d.S && c.Y < d.Y + 2.4 * d.S && XOverlap(c, d, d.S) && !rxDest.IsMatch(c.T) && !Regex.IsMatch(c.T.Trim(), @"^(\d{1,2}F|L\.?\d{2})$"))
                             .OrderBy(c => c.Y).FirstOrDefault();
                if (comp != null) gl.Component = StripParen(comp.T);
                // source: 同列左側
                // 同列左側；開 TEE 的分支沒有自己的氣源 → 往上找最近的氣源
                var src = srcs.Where(s => s.Y <= d.Y + 1.3 * Math.Max(s.S, d.S)).OrderByDescending(s => s.Y).FirstOrDefault();
                if (src != null)
                {
                    gl.Source = src.T;
                    var sm = rxSrc.Match(src.T); gl.Gas = sm.Success ? sm.Groups[1].Value.Trim() : src.T.Trim();
                    gl.Gas = FixGasName(gl.Gas);
                    var tk = ch.Where(c => c.Y > src.Y + 0.3 * src.S && c.Y < src.Y + 2.4 * src.S && XOverlap(c, src, 2 * src.S)
                                        && IsTakeOff(c.T))
                               .OrderBy(c => c.Y).FirstOrDefault();
                    if (tk != null) gl.TakeOff = tk.T;
                    else
                    {
                        // Local supply：取管線中間的名稱 (如 VENT)
                        var mid = ch.Where(c => c.X > src.X1 && c.X1 < d.X && Math.Abs(c.Y - d.Y) < 1.6 * d.S && Regex.IsMatch(c.T, @"^[A-Z]{3,}$"))
                                    .OrderBy(c => Math.Abs(c.Y - d.Y)).FirstOrDefault();
                        if (mid != null) gl.Gas = mid.T;
                    }
                    // 流量 / 壓力：SG 圖為「壓力/流量」(例 3.06/30 = 3.06 kg/cm² / 30 LPM)；BG 圖為「130 LPM」
                    var fl = ch.Where(c => c.X > src.X1 && c.X1 < d.X && Math.Abs(c.Y - d.Y) < 1.6 * d.S && Regex.IsMatch(c.T, @"^(L\.?\d{2}|\d{1,2}F)$|^L\.\d{2}")).OrderBy(c => Math.Abs(c.Y - d.Y)).FirstOrDefault();
                    if (fl != null) gl.Floor = NormFloor(fl.T);
                    var fpc = ch.Where(c => c.X > src.X1 && c.X1 < d.X && Math.Abs(c.Y - d.Y) < 1.6 * d.S).OrderBy(c => Math.Abs(c.Y - d.Y)).ToList();
                    foreach (var c in fpc)
                    {
                        var m1 = Regex.Match(c.T, @"^(-?\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)$");
                        if (m1.Success && gl.Flow == "") { gl.Pressure = m1.Groups[1].Value + " kg/cm²"; gl.Flow = m1.Groups[2].Value + " LPM"; break; }
                        var m2 = Regex.Match(c.T, @"^(\d+(?:\.\d+)?)\s*(LPM|SLM|SCCM|SLPM|L/MIN|CMH|NM3/H)$", RegexOptions.IgnoreCase);
                        if (m2.Success && gl.Flow == "") gl.Flow = m2.Groups[1].Value + " " + m2.Groups[2].Value.ToUpperInvariant();
                        var m3 = Regex.Match(c.T, @"^(\d+(?:\.\d+)?)\s*(KG/CM2|KG/CM²|MPA|KPA|BAR|PSI[GA]?)$", RegexOptions.IgnoreCase);
                        if (m3.Success && gl.Pressure == "") gl.Pressure = m3.Groups[1].Value + " " + m3.Groups[2].Value;
                    }
                    var spec = ch.Where(c => c.X > src.X1 && c.X1 < d.X && Math.Abs(c.Y - d.Y) < 1.3 * d.S && (c.T.ToUpperInvariant().Contains("SUS") || c.T.Contains("加熱") || c.T.ToUpperInvariant().Contains("TUBE")))
                                 .OrderBy(c => Math.Abs(c.Y - d.Y)).FirstOrDefault();
                    if (spec != null)
                    {
                        gl.Spec = spec.T; gl.SpecHasHeat = spec.T.Contains("加熱");
                        var mm = Regex.Matches(spec.T.ToUpperInvariant(), @"(?<![A-Z])(EP|BA|AP)(?![A-Z])"); if (mm.Count > 0) gl.Material = mm[mm.Count - 1].Value;
                    }
                }
                else info.Notes.Add("找不到 " + id + " 的氣源 (請手動填氣體名稱)");
                gl.InLocalSupply = localHdr != null && d.Y > localHdr.Value;
                // Port 是 EXH、TPOC 是 MF / Mainframe → 一定是 VENT
                if (IsMainframeExhaust(id, gl.Component)) gl.Gas = "VENT";
                info.Lines.Add(gl);
            }
            // 開 TEE：同一個氣源分出去的分支，壓力 / 流量 / 樓層 / 管材只標在主管上 → 分支沿用
            foreach (var grp in info.Lines.Skip(pageStart).Where(l => l.Source != "").GroupBy(l => l.Source + "|" + l.TakeOff))
            {
                var main = grp.FirstOrDefault(l => l.Pressure != "" || l.Flow != "") ?? grp.First();
                foreach (var l in grp)
                {
                    if (l == main) continue;
                    if (l.Pressure == "" && l.Flow == "") { l.Pressure = main.Pressure; l.Flow = main.Flow; }
                    if (l.Floor == "") l.Floor = main.Floor;
                    if (l.Spec == "") { l.Spec = main.Spec; l.SpecHasHeat = main.SpecHasHeat; }
                    if (l.Material == "") l.Material = main.Material;
                }
            }
        }
        // 氣源是 GAS BOX (Take-off 例 GB01-LDS-02) 的管線先不填 (TODO：填法待確認)
        int gb = info.Lines.RemoveAll(l => Regex.IsMatch(l.TakeOff ?? "", @"^GB\d+-", RegexOptions.IgnoreCase));
        if (gb > 0) info.Notes.Add("氣源是 Gas Box 的管線 " + gb + " 條先不填 (例 " + "GB01-LDS-0x" + ")");
        if (sgHits > bgHits || (sgHits == bgHits && (hasLoc || hasSpecial))) info.Kind = "SG";
        else if (bgHits > sgHits || hasEq) info.Kind = "BG";
        else info.Kind = "SG";
        if (string.IsNullOrEmpty(info.ToolCode)) info.ToolCode = toolIdCode;
        if (string.IsNullOrEmpty(info.ToolCode)) { info.ToolCode = titleCode; if (info.ToolAlias == "") info.ToolAlias = titleAlias; }
        if (string.IsNullOrEmpty(info.ToolCode)) info.ToolCode = info.FileCode;
        // BG 圖：Local Supply 區塊以下不填
        if (info.Kind == "BG")
        {
            int n = info.Lines.RemoveAll(l => l.InLocalSupply);
            if (n > 0) info.Notes.Add("BG 圖 Local Supply 區塊不填，略過 " + n + " 條");
        }
        return info;
    }
    // 同一機台的多份 PDF 合併成一份
    public static DrawingInfo Merge(List<DrawingInfo> parts, Action<string> log)
    {
        var m = new DrawingInfo();
        int sg = parts.Count(p => p.Kind == "SG"), bg = parts.Count(p => p.Kind == "BG");
        m.Kind = sg >= bg ? "SG" : "BG";
        foreach (var p in parts)
        {
            if (m.ToolCode == "" && p.ToolCode != "" && p.ToolCode != p.FileCode) m.ToolCode = p.ToolCode;
            if (m.ToolAlias == "") m.ToolAlias = p.ToolAlias;
            if (m.FileCode == "") m.FileCode = p.FileCode;
            if (m.Micap == "") m.Micap = p.Micap;
            if (m.Column == "") m.Column = p.Column;
            foreach (var n in p.Notes) if (!n.StartsWith("PDF：")) m.Notes.Add(n);
        }
        if (m.ToolCode == "") m.ToolCode = parts.Select(p => p.ToolCode).FirstOrDefault(t => t != "") ?? "";
        var codes = parts.Select(p => p.ToolCode).Where(t => t != "").Distinct().ToList();
        if (codes.Count > 1) log("⚠ 這幾份 PDF 的機台碼不一致：" + string.Join("、", codes) + "，採用 " + m.ToolCode);
        var seen = new HashSet<string>(); int dup = 0;
        foreach (var p in parts)
            foreach (var l in p.Lines)
            {
                string key = (l.Gas + "|" + l.TakeOff + "|" + l.Dest).ToUpperInvariant();
                if (!seen.Add(key)) { dup++; continue; }
                m.Lines.Add(l);
            }
        if (dup > 0) log("已略過重複的管線 " + dup + " 條");
        m.Notes.Add("PDF：合併 " + parts.Count + " 份，共 " + m.Lines.Count + " 條管線");
        return m;
    }

    static string RightValue(List<Chunk> ch, Chunk label, Func<string, bool> ok)
    {
        var c = ch.Where(x => x != label && x.X > label.X1 - 1 && Math.Abs(x.Y - label.Y) < 0.9 * Math.Max(label.S, x.S) && x.X - label.X1 < 25 * label.S && ok(x.T))
                  .OrderBy(x => x.X).FirstOrDefault();
        return c == null ? null : c.T;
    }
}

// ======================= 繪圖資料 Excel (Component / BG / SG / LS / 圖框) =======================
static class TumsExcel
{
    public static bool IsTums(XlsxReader x)
    {
        var n = x.SheetNames;
        return n.Contains("圖框") || (n.Contains("SG") && n.Contains("BG") && n.Contains("Component"));
    }
    static string Cell(Dictionary<int, string> r, int c) { string v; return r.TryGetValue(c, out v) && v != null ? v.Trim() : ""; }

    public static DrawingInfo Load(string path, string kind)
    {
        var x = new XlsxReader(path);
        var info = new DrawingInfo { Kind = kind };
        // 圖框
        if (x.SheetNames.Contains("圖框"))
            foreach (var r in x.Rows("圖框"))
            {
                string k = Cell(r.Value, 0).ToUpperInvariant().Replace(" ", "_"), v = Cell(r.Value, 1);
                if (v == "") continue;
                if (k == "LOCATION_ID") SetTool(info, v);
                if (k == "TOOL_ID" && Regex.IsMatch(v, @"^\d{5,}$")) info.Micap = v;
            }
        // Component 分頁上方機台資料
        if (x.SheetNames.Contains("Component"))
            foreach (var r in x.Rows("Component"))
            {
                if (r.Key > 4) break;
                foreach (var kv in r.Value)
                {
                    string lab = kv.Value.Trim(), val = Cell(r.Value, kv.Key + 1);
                    if (val == "") continue;
                    if (lab == "EQ Name" && info.ToolCode == "") SetTool(info, val);
                    if (lab == "Micap_id" && info.Micap == "") info.Micap = val;
                }
            }
        info.FileCode = info.ToolCode;
        if (kind == "SG")
        {
            if (x.SheetNames.Contains("SG"))
                foreach (var r in x.Rows("SG"))
                {
                    if (r.Key < 3) continue;
                    string gas = Cell(r.Value, 5); if (gas == "") continue;
                    var g = new GasLine { Gas = gas, TakeOff = First(Cell(r.Value, 0)), Component = Cell(r.Value, 2), Dest = Cell(r.Value, 19), Floor = DrawingParser.NormFloor(Cell(r.Value, 4)), Flow = Unit(Cell(r.Value, 9), Cell(r.Value, 11)), Pressure = Unit(Cell(r.Value, 6), Cell(r.Value, 8)) };
                    g.SpecHasHeat = Cell(r.Value, 17).ToUpperInvariant() == "Y";
                    if (g.SpecHasHeat) g.Spec = "Heater Request = Y";
                    if (DrawingParser.IsMainframeExhaust(g.Dest, g.Component)) g.Gas = "VENT";
                    info.Lines.Add(g);
                }
            if (x.SheetNames.Contains("LS"))
                foreach (var r in x.Rows("LS"))
                {
                    if (r.Key < 3) continue;
                    string sys = Cell(r.Value, 0), rem = Cell(r.Value, 13);
                    if (sys == "" || !(sys.Contains("Special") || sys.Contains("Exhaust"))) continue;
                    string gas = Regex.IsMatch(rem, @"exhaust|vent", RegexOptions.IgnoreCase) || sys.Contains("Exhaust") || DrawingParser.IsMainframeExhaust(Cell(r.Value, 12), Cell(r.Value, 7)) ? "VENT" : Regex.Match(rem, @"^[^\s(（\n]+").Value;
                    info.Lines.Add(new GasLine { Gas = gas, TakeOff = "NA", Component = Cell(r.Value, 7), Dest = Cell(r.Value, 12), Floor = DrawingParser.NormFloor(Cell(r.Value, 9)) });
                }
        }
        else if (x.SheetNames.Contains("BG"))
            foreach (var r in x.Rows("BG"))
            {
                if (r.Key < 3) continue;
                string gas = Cell(r.Value, 5); if (gas == "") continue;
                info.Lines.Add(new GasLine { Gas = gas, TakeOff = First(Cell(r.Value, 0)), Component = Cell(r.Value, 2), Dest = Cell(r.Value, 17), Floor = DrawingParser.NormFloor(Cell(r.Value, 4)), Flow = Unit(Cell(r.Value, 9), Cell(r.Value, 11)), Pressure = Unit(Cell(r.Value, 6), Cell(r.Value, 8)) });
            }
        info.Notes.Add("繪圖 Excel：" + kind + " " + info.Lines.Count + " 筆");
        return info;
    }
    static string Unit(string v, string u) { return v == "" ? "" : (v + " " + u).Trim(); }
    static string First(string v) { v = Regex.Replace(v ?? "", @"\s*[\r\n]+\s*", " / ").Trim(); return v == "" ? "NA" : v; }
    static void SetTool(DrawingInfo info, string v)
    {
        var am = Regex.Match(v, @"原\s*([A-Za-z0-9]{6,})"); if (am.Success) info.ToolAlias = am.Groups[1].Value.ToUpperInvariant();
        info.ToolCode = Regex.Replace(v, @"\s*[\(（][^\)）]*[\)）]", "").Trim().ToUpperInvariant();
    }
}

// ======================= 氣體工法 (加熱帶) =======================
static class MethodTable
{
    public static Dictionary<string, string> Map = new Dictionary<string, string>();
    public static string Source = "內建";
    public static string Norm(string s)
    {
        s = (s ?? "").ToUpperInvariant();
        s = Regex.Replace(s, @"[\(（][^\)）]*[\)）]", "");
        return Regex.Replace(s, @"\s+", "");
    }
    public static void LoadBuiltin() { Map.Clear(); foreach (var kv in GasTable.Builtin) Map[Norm(kv.Key)] = kv.Value; Source = "內建"; }
    public static void LoadXlsx(string path)
    {
        var x = new XlsxReader(path); var newMap = new Dictionary<string, string>();
        foreach (var sh in x.SheetNames)
        {
            int nameCol = -1; var methodCols = new Dictionary<int, string>();
            foreach (var row in x.Rows(sh))
            {
                if (nameCol < 0)
                {
                    foreach (var kv in row.Value)
                    {
                        string v = kv.Value.Replace(" ", "");
                        if (v.Contains("4mtube") || v == "4m+加熱" || v == "Coiltube" || v == "雙套" || v == "Coiltube+加熱") methodCols[kv.Key] = kv.Value.Trim();
                    }
                    if (methodCols.Count >= 3) nameCol = 0; else methodCols.Clear();
                    continue;
                }
                string nm; if (!row.Value.TryGetValue(nameCol, out nm) || string.IsNullOrWhiteSpace(nm)) continue;
                foreach (var mc in methodCols) { string mv; if (row.Value.TryGetValue(mc.Key, out mv) && !string.IsNullOrWhiteSpace(mv)) { if (!newMap.ContainsKey(Norm(nm))) newMap[Norm(nm)] = mc.Value; break; } }
            }
        }
        if (newMap.Count > 0) { Map = newMap; Source = Path.GetFileName(path); }
    }
    // 同一種氣體的不同寫法 (圖面名稱 → 工法表名稱)
    public static readonly Dictionary<string, string> Alias = new Dictionary<string, string> { { "PH2", "AH2" } };
    public static string Lookup(string gas)
    {
        string m, n = Norm(gas), a;
        if (Map.TryGetValue(n, out m)) return m;
        if (Alias.TryGetValue(n, out a) && Map.TryGetValue(Norm(a), out m)) return m;
        return null;
    }
    public static bool IsHeat(string method) { return method != null && method.Replace(" ", "").Contains("加熱"); }
}

// ======================= xlsx 讀取 (串流) =======================
class XlsxReader
{
    string path; List<string> shared = new List<string>();
    Dictionary<string, string> sheetPath = new Dictionary<string, string>();
    public List<string> SheetNames = new List<string>();
    const string NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    public static FileStream OpenShared(string p) { return new FileStream(p, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete); }

    public XlsxReader(string p)
    {
        path = p;
        using (var fs = OpenShared(p)) using (var z = new ZipArchive(fs, ZipArchiveMode.Read))
        {
            var rels = new Dictionary<string, string>();
            var re = z.GetEntry("xl/_rels/workbook.xml.rels");
            if (re != null) using (var s = re.Open()) { var xd = XDocument.Load(s); foreach (var r in xd.Root.Elements()) rels[(string)r.Attribute("Id")] = (string)r.Attribute("Target"); }
            using (var s = z.GetEntry("xl/workbook.xml").Open())
            {
                var xd = XDocument.Load(s); XNamespace rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                foreach (var sh in xd.Descendants(XName.Get("sheet", NS)))
                {
                    string name = (string)sh.Attribute("name"), id = (string)sh.Attribute(rn + "id"); string t;
                    if (id != null && rels.TryGetValue(id, out t)) { t = t.StartsWith("/") ? t.Substring(1) : "xl/" + t; sheetPath[name] = t; SheetNames.Add(name); }
                }
            }
            var ss = z.GetEntry("xl/sharedStrings.xml");
            if (ss != null) using (var s = ss.Open()) using (var xr = XmlReader.Create(s, new XmlReaderSettings { IgnoreWhitespace = false }))
                {
                    StringBuilder sb = null; int rph = 0; bool inT = false;
                    while (xr.Read())
                    {
                        if (xr.NodeType == XmlNodeType.Element)
                        {
                            if (xr.LocalName == "si") { sb = new StringBuilder(); if (xr.IsEmptyElement) { shared.Add(""); sb = null; } }
                            else if (xr.LocalName == "rPh" && !xr.IsEmptyElement) rph++;
                            else if (xr.LocalName == "t" && !xr.IsEmptyElement) inT = true;
                        }
                        else if ((xr.NodeType == XmlNodeType.Text || xr.NodeType == XmlNodeType.SignificantWhitespace || xr.NodeType == XmlNodeType.Whitespace) && inT && sb != null && rph == 0) sb.Append(xr.Value);
                        else if (xr.NodeType == XmlNodeType.EndElement)
                        {
                            if (xr.LocalName == "si" && sb != null) { shared.Add(sb.ToString()); sb = null; }
                            else if (xr.LocalName == "rPh") rph--;
                            else if (xr.LocalName == "t") inT = false;
                        }
                    }
                }
        }
    }
    public static int ColIndex(string cellRef)
    {
        int c = 0; foreach (char ch in cellRef) { if (ch >= 'A' && ch <= 'Z') c = c * 26 + (ch - 'A' + 1); else break; }
        return c - 1;
    }
    // 回傳 (列號, {欄index: 值字串})
    public IEnumerable<KeyValuePair<int, Dictionary<int, string>>> Rows(string sheet)
    {
        string sp; if (!sheetPath.TryGetValue(sheet, out sp)) yield break;
        using (var fs = OpenShared(path)) using (var z = new ZipArchive(fs, ZipArchiveMode.Read))
        {
            var e = z.GetEntry(sp); if (e == null) yield break;
            using (var s = e.Open()) using (var xr = XmlReader.Create(s))
            {
                int rowNum = 0; Dictionary<int, string> row = null; int autoRow = 0;
                while (xr.Read())
                {
                    if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "row")
                    {
                        string r = xr.GetAttribute("r"); rowNum = r != null ? int.Parse(r) : autoRow + 1; autoRow = rowNum;
                        row = new Dictionary<int, string>();
                        if (xr.IsEmptyElement) { yield return new KeyValuePair<int, Dictionary<int, string>>(rowNum, row); row = null; }
                    }
                    else if (xr.NodeType == XmlNodeType.EndElement && xr.LocalName == "row" && row != null)
                    {
                        yield return new KeyValuePair<int, Dictionary<int, string>>(rowNum, row); row = null;
                    }
                    else if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "c" && row != null)
                    {
                        string cr = xr.GetAttribute("r"), t = xr.GetAttribute("t"); int col = ColIndex(cr ?? "A");
                        if (xr.IsEmptyElement) continue;
                        string val = null; var inl = new StringBuilder();
                        int depth = xr.Depth;
                        xr.Read();
                        while (!xr.EOF && !(xr.NodeType == XmlNodeType.EndElement && xr.Depth == depth))
                        {
                            if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "v" && !xr.IsEmptyElement) { val = xr.ReadElementContentAsString(); continue; }
                            if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "t" && !xr.IsEmptyElement) { inl.Append(xr.ReadElementContentAsString()); continue; }
                            xr.Read();
                        }
                        if (t == "s") { int i; if (val != null && int.TryParse(val, out i) && i < shared.Count) val = shared[i]; }
                        else if (t == "inlineStr") val = inl.ToString();
                        if (!string.IsNullOrEmpty(val)) row[col] = val;
                    }
                }
            }
        }
    }
}

// ======================= 工程管控表 =======================
class ControlResult
{
    public string Sheet, EqId, Micap; public int Row;
    public DateTime? SgTurnOnDate;             // HOOK-UP S/G 的 TURN ON 日
    public string Area = "";                  // TYPE 欄 (例 WET PROCESS、DRY ETCH) → 單線圖沒寫 AREA/DEPT 時用來挑設備負責人
    public DateTime? TurnOnDate;               // HOOK-UP B/G 的 TURN ON 日 (NG 施作期間 Turn on 用)
    public DateTime? ApplyDate, InspectDate;   // 申請日期 = PRE HOOK UP 會勘日；會勘日期 = HOOK-UP 主機台/附屬設備 會勘日(TURN OVER)
    public string InspectSource = "HOOK-UP 主機台/附屬設備 會勘日(TURN OVER)";
    public string Detail;
}

static class ControlTable
{
    public const string DefaultDir = @"S:\2200-專案事業處\00-共用\台中專區\工程共用\后里美光管控表";
    // 廠區 → 預設管控表資料夾 (TODO：銅鑼的位置待提供)
    public static readonly string[] Sites = { "后里", "銅鑼" };
    public static readonly Dictionary<string, string> SiteDirs = new Dictionary<string, string>
    {
        { "后里", DefaultDir },
        { "銅鑼", @"S:\2200-專案事業處\2210-工程\2212-工程二部\03-銅鑼區" },
    };
    public static string Site = "后里";
    // 施作廠商 (表頭用全名、步驟段「主承攬商」用簡稱)
    public static string ContractorFull { get { return Site == "銅鑼" ? "銳澤實業股份有限公司/錸恩帕斯科技股份有限公司" : "錸恩帕斯科技股份有限公司"; } }
    public static string ContractorShort { get { return Site == "銅鑼" ? "銳澤" : "錸恩帕斯"; } }
    public static string Dir { get { string d; return SiteDirs.TryGetValue(Site, out d) ? d : ""; } }
    static string N(string s) { return Regex.Replace((s ?? "").ToUpperInvariant(), @"\s+", ""); }

    public static string FindLatest(string dir)
    {
        if (!Directory.Exists(dir)) return null;
        Func<string, List<string>> scan = d => Directory.GetFiles(d, "*.xls*").Where(f => !Path.GetFileName(f).StartsWith("~$") && Path.GetFileName(f).Contains("管控表")).ToList();
        var files = scan(dir).Where(f => Path.GetFileName(f).Contains("工程管控表")).ToList();
        if (files.Count == 0) files = scan(dir);
        // 資料夾本身沒有 → 往下找一層子資料夾 (例：銅鑼區\管控表\…)
        if (files.Count == 0)
            foreach (var sub in Directory.GetDirectories(dir))
                try { files.AddRange(scan(sub)); } catch { }
        if (files.Count == 0) return null;
        return files.OrderByDescending(f => { var m = Regex.Match(Path.GetFileName(f), @"(20\d{6})"); return m.Success ? m.Groups[1].Value : "00000000"; })
                    .ThenByDescending(f => File.GetLastWriteTime(f)).First();
    }

    public static DateTime? ToDate(string v)
    {
        if (string.IsNullOrWhiteSpace(v)) return null;
        double d;
        if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d) && d > 20000 && d < 80000) return DateTime.FromOADate(d).Date;
        DateTime dt;
        if (DateTime.TryParse(v, CultureInfo.GetCultureInfo("zh-TW"), DateTimeStyles.None, out dt)) return dt.Date;
        return null;
    }

    public static ControlResult Lookup(string path, IEnumerable<string> codes, string micap, Action<string> log)
    {
        var x = new XlsxReader(path);
        var wantCodes = codes.Where(c => !string.IsNullOrWhiteSpace(c)).Select(N).Distinct().ToList();
        var sheets = x.SheetNames.Where(s => N(s).Contains("HOOKUP(裝機)") || N(s).Contains("FSR")).ToList();
        if (sheets.Count == 0) sheets = x.SheetNames.Where(s => s.Contains("美光")).ToList();
        ControlResult byMicap = null;
        foreach (var sh in sheets.OrderBy(s => N(s).Contains("裝機") ? 0 : 1))
        {
            var head = new List<KeyValuePair<int, Dictionary<int, string>>>();
            int eqCol = -1, micCol = -1, typeCol = -1, headerRow = -1; int preCol = -1, mainCol = -1, bgCol = -1, bgTurnCol = -1, sgTurnCol = -1;
            ControlResult found = null;
            foreach (var row in x.Rows(sh))
            {
                if (headerRow < 0)
                {
                    head.Add(row);
                    foreach (var kv in row.Value) { string v = N(kv.Value); if (v == "EQID" || v == "TOOLID") eqCol = kv.Key; if (v.Contains("MICAP")) micCol = kv.Key; if (v == "TYPE" && typeCol < 0) typeCol = kv.Key; }
                    if (eqCol >= 0) { headerRow = row.Key; FindDateCols(head, row.Value, ref preCol, ref mainCol, ref bgCol, ref bgTurnCol, ref sgTurnCol); }
                    if (row.Key > 15) break;
                    continue;
                }
                string eq; row.Value.TryGetValue(eqCol, out eq); eq = N(eq);
                string mic = null; if (micCol >= 0) row.Value.TryGetValue(micCol, out mic);
                bool hitCode = eq.Length > 0 && wantCodes.Contains(eq);
                bool hitMic = !string.IsNullOrWhiteSpace(micap) && mic != null && N(mic) == N(micap);
                if (!hitCode && !hitMic) continue;
                var r = new ControlResult { Sheet = sh, Row = row.Key, EqId = eq, Micap = mic };
                string dv;
                if (typeCol >= 0 && row.Value.TryGetValue(typeCol, out dv) && dv != null) r.Area = dv.Trim();
                if (preCol >= 0 && row.Value.TryGetValue(preCol, out dv)) r.ApplyDate = ToDate(dv);
                if (bgTurnCol >= 0 && row.Value.TryGetValue(bgTurnCol, out dv)) r.TurnOnDate = ToDate(dv);
                if (sgTurnCol >= 0 && row.Value.TryGetValue(sgTurnCol, out dv)) r.SgTurnOnDate = ToDate(dv);
                if (mainCol >= 0) { if (row.Value.TryGetValue(mainCol, out dv)) r.InspectDate = ToDate(dv); }
                // 美光FSR：會勘日期看 HOOK-UP B/G 的會勘日
                else { r.InspectSource = "HOOK-UP B/G 會勘日"; if (bgCol >= 0 && row.Value.TryGetValue(bgCol, out dv)) r.InspectDate = ToDate(dv); }
                if (hitCode) found = r; else if (byMicap == null || byMicap.Sheet == sh) byMicap = r;
            }
            if (headerRow < 0) { log("[" + sh + "] 找不到 EQ ID 欄"); continue; }
            if (found != null) { found.Detail = "以機台碼 " + found.EqId + " 找到"; return found; }
        }
        if (byMicap != null) { byMicap.Detail = "機台碼未找到，以 MiCAP " + micap + " 找到 (EQ ID=" + byMicap.EqId + ")"; return byMicap; }
        return null;
    }

    // 依群組標題 (第 2 列) 找各群組底下表頭含「會勘日」的欄
    static void FindDateCols(List<KeyValuePair<int, Dictionary<int, string>>> head, Dictionary<int, string> header, ref int pre, ref int main, ref int bg, ref int bgTurn, ref int sgTurn)
    {
        foreach (var hr in head)
        {
            var groups = hr.Value.Where(kv => !string.IsNullOrWhiteSpace(kv.Value)).OrderBy(kv => kv.Key).ToList();
            if (!groups.Any(g => N(g.Value).Contains("PREHOOKUP"))) continue;
            for (int i = 0; i < groups.Count; i++)
            {
                string g = N(groups[i].Value); int s = groups[i].Key, e = i + 1 < groups.Count ? groups[i + 1].Key : s + 12;
                int col = header.Where(kv => kv.Key >= s && kv.Key < e && N(kv.Value).Contains("會勘日")).Select(kv => kv.Key).DefaultIfEmpty(-1).First();
                if (g.Contains("PREHOOKUP")) pre = col;
                else if (g.Contains("主機台")) main = col;
                else if (g.Contains("HOOK-UPB/G") || g == "HOOKUPB/G")
                {
                    bg = col;
                    bgTurn = header.Where(kv => kv.Key >= s && kv.Key < e && N(kv.Value).Contains("TURNON")).Select(kv => kv.Key).DefaultIfEmpty(-1).First();
                }
                else if (g.Contains("HOOK-UPS/G") || g == "HOOKUPS/G")
                    sgTurn = header.Where(kv => kv.Key >= s && kv.Key < e && N(kv.Value).Contains("TURNON")).Select(kv => kv.Key).DefaultIfEmpty(-1).First();
            }
            return;
        }
    }
}

// ======================= 三種 Checklist 的欄位位置 =======================
class Layout
{
    public string Kind; public int FirstRow, TemplateLastRow;
    public string Project, Apply, Inspect, Tool, ToExt; public string[] ClearHeader = new string[0];
    public string Gas, Take, An2, Heat, Comp, Loc, Material, Floor, Size;
    public string[] HeatDetail = new string[0], GradeGNA = new string[0];
    public Dictionary<string, string> Fixed = new Dictionary<string, string>();   // 每列固定填的值 (欄 → 內容)
    public string PressBlank, FlowBlank;
    public string Tums;                   // TUMS Version 欄 (固定填 0)
    public string Contractor;             // 表頭「施作廠商」欄 (依廠區)   // 設備需求 壓力 / 流量：數字填進範本的 ____ 空格 (BG)
    public Func<string, string, string, string> LocText;

    public static Layout For(string kind)
    {
        switch (kind)
        {
            case "BG":   // MTF FA - TI Bulk Gas Hook up Checklist
                return new Layout
                {
                    Kind = "BG", FirstRow = 14, TemplateLastRow = 25,
                    Project = "E3", Apply = "AM3", Inspect = "AC4", Tums = "AC3", Contractor = "AC5", Tool = "E5", ToExt = "AM5", ClearHeader = new[] { "E4", "AM4", "U8", "U9" },
                    Gas = "A", Material = "D", Take = "J", An2 = "M", Loc = "U", GradeGNA = new[] { "O", "S" },
                    PressBlank = "X", FlowBlank = "AC", Size = "AG",
                    LocText = (f, col, tool) => "樓層 Floor：" + f + "    \n柱位 Column：" + col + "\n機台碼：" + tool
                };
            case "NG":   // MTF FA - TI Natural Gas Hook up Checklist
            case "BA":   // MTF FA - TI Breathe Air Hook up Checklist (版面與 NG 相同)
                var lay = new Layout
                {
                    Kind = kind, FirstRow = 12, TemplateLastRow = 16,
                    Project = "F3", Apply = "AL3", Inspect = null, Tums = "AB3", Contractor = "AB4", Tool = "F4", ToExt = null,
                    Gas = "B", Take = "E", Loc = "I", Material = "K", Comp = "Q", Floor = "U", Size = "W",
                    LocText = (f, col, tool) => "樓層: " + f + "\n柱位: " + col + "\n機台碼: " + tool
                };
                if (kind == "NG")
                {
                    // NG 固定值：Component = Abatement-Main；TMS 流量/壓力需求 (Z) = 壓力 1 kg/cm2、流量 50 LPM
                    lay.Fixed["Q"] = "Abatement-Main";
                    lay.Fixed["Z"] = "\n壓力:_____1_____kg/cm2\n\n流量:____50____LPM";
                }
                else
                {
                    // BA 同 NG 規則：Component = Abatement-Main (TMS壓力需求不填)
                    lay.Fixed["Q"] = "Abatement-Main";
                }
                return lay;
            default:     // MTF FA - TI Special Gas Hook up Checklist
                return new Layout
                {
                    Kind = "SG", FirstRow = 14, TemplateLastRow = 26,
                    Project = "E3", Apply = "AN3", Inspect = "AD4", Tums = "AD3", Contractor = "AD5", Tool = "E5", ToExt = "AN5",
                    Gas = "A", Take = "D", An2 = "J", Heat = "T", HeatDetail = new[] { "V", "W", "X" }, Comp = "Y", Loc = "AB", PressBlank = "AE", FlowBlank = "AE",
                    LocText = (f, col, tool) => "樓層 Floor：" + f + "    \n柱位 Column：" + col + "\n機台碼：" + tool
                };
        }
    }
    // Title 頁標題判斷是哪一種表單
    public static string KindOfTitle(string title)
    {
        title = title ?? "";
        if (title.Contains("Bulk Gas")) return "BG";
        if (title.Contains("Natural Gas")) return "NG";
        if (title.Contains("Breathe Air")) return "BA";
        return "SG";
    }
    // G 級氣體：PARTICLE / HE 測試填 NA
    public static bool IsGradeG(string gas) { var n = MethodTable.Norm(gas); return n == "CDA" || n == "PCDA" || n == "GN2" || n == "GO2"; }
    // 管路材質：圖面管材優先；否則照表單說明 (AP: CDA；BA: PCDA, GN2, GO2；EP: XCDA, AN2, AO2, AHe, AAr)
    public static string MaterialOf(GasLine g)
    {
        if (!string.IsNullOrEmpty(g.Material)) return g.Material;
        var n = MethodTable.Norm(g.Gas);
        if (n == "CDA" || n == "NG" || n == "BA" || n == "BREATHEAIR") return "AP";
        if (n == "PCDA" || n == "GN2" || n == "GO2") return "BA";
        if (n == "XCDA" || Regex.IsMatch(n, @"^[AP](N2|O2|HE|AR)$")) return "EP";
        return "";
    }
}

// ======================= Checklist 寫入 =======================
class ChecklistData
{
    public string Project, Tool, ToExt, An2Source, Column = "";
    public string GasTitle = "Special Gas";   // Title 頁標題：Special Gas / Bulk Gas / Natural Gas
    public string Kind = "SG";                // SG / BG / NG：決定用哪種表單的欄位位置
    public DateTime? ApplyDate, InspectDate, TurnOnDate, SgTurnOnDate, PressureDate;
    public string WelderSerial = "";   // 焊機序號 (依焊機廠商)   // PressureDate = 保壓日 (手填)
    public List<GasLine> Lines = new List<GasLine>();
}

static class ChecklistWriter
{
    const string NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    static XName X(string n) { return XName.Get(n, NS); }

    public static int Capacity(string template)
    {
        return 13;
    }

    public static void Write(string template, string output, ChecklistData data, Action<string> log)
    {
        // SG：V1 / V2 母版 AN2 source = 24HR，V3 = 4HR (預設值才改，手動填的不動)
        if (data.Kind == "SG" && (data.An2Source == "4HR" || data.An2Source == "24HR" || string.IsNullOrEmpty(data.An2Source)))
        {
            string ver; Master.KindOfFile(template, out ver); int vn;
            string want = int.TryParse((ver ?? "").TrimStart('V', 'v'), out vn) && vn < 3 ? "24HR" : "4HR";
            if (data.An2Source != want) { data.An2Source = want; log("SG 母版 " + ver + "：AN2 source = " + want); }
        }
        File.Copy(template, output, true);
        File.SetAttributes(output, FileAttributes.Normal);
        using (var z = ZipFile.Open(output, ZipArchiveMode.Update))
        {
            var L = Layout.For(data.Kind);
            string sheetPath = FindSheet(z, "supervisor");
            if (sheetPath == null) throw new Exception("Checklist 內找不到「check list for supervisor」工作表");
            var entry = z.GetEntry(sheetPath);
            XDocument xd; using (var s = entry.Open()) xd = XDocument.Load(s, LoadOptions.PreserveWhitespace);
            var sd = xd.Root.Element(X("sheetData"));

            // 表格範圍：L.FirstRow 起，到「填寫說明」之前
            int lastRow = FindLastDataRow(z, sd, L);
            int cap = lastRow - L.FirstRow + 1;
            // 空白列範本 = 母版表格的最後一列
            var proto = RowValues(z, sd, lastRow);
            if (data.Lines.Count > cap)
            {
                int add = data.Lines.Count - cap;
                InsertRows(z, sheetPath, xd, lastRow, add);
                log("管線 " + data.Lines.Count + " 條，表格原有 " + cap + " 列，已自動新增 " + add + " 列 (格式與原本相同)");
                lastRow += add; cap += add;
            }

            SetStr(sd, L.Project, data.Project);
            LoadDateStyles(z);
            if (L.Apply != null) SetDate(sd, L.Apply, data.ApplyDate);
            if (L.Inspect != null) SetDate(sd, L.Inspect, data.InspectDate);
            SetStr(sd, L.Tool, data.Tool);
            if (L.ToExt != null) SetStr(sd, L.ToExt, data.ToExt ?? "");
            foreach (var c in L.ClearHeader) SetStr(sd, c, "");
            if (L.Tums != null) SetStr(sd, L.Tums, "0");
            if (L.Contractor != null) SetStr(sd, L.Contractor, ControlTable.ContractorFull);
            if (data.Kind == "BG")
            {
                // 工程起訖日 = PRE HOOK UP 日 ~ TURN ON 日；Turn on 日期 = HOOK-UP B/G TURN ON
                if (data.ApplyDate != null)
                    SetStr(sd, "E4", data.ApplyDate.Value.ToString("yyyy/MM/dd") + " ~ " + (data.TurnOnDate == null ? "" : data.TurnOnDate.Value.ToString("yyyy/MM/dd")));
                if (data.TurnOnDate != null) SetDate(sd, "AM4", data.TurnOnDate);
            }

            string an2Style = L.An2 != null ? StyleOf(sd, L.An2 + L.FirstRow) : null;
            for (int i = 0; i < cap; i++)
            {
                int r = L.FirstRow + i;
                // 先把整列恢復成空白列 (清掉範本裡的範例資料)
                ResetRow(z, sd, r, proto);
                if (i >= data.Lines.Count) continue;
                var g = data.Lines[i];
                SetStr(sd, L.Gas + r, g.Gas);
                SetStr(sd, L.Take + r, string.IsNullOrWhiteSpace(g.TakeOff) ? "NA" : g.TakeOff);
                if (L.An2 != null) SetStr(sd, L.An2 + r, data.An2Source, an2Style);
                if (L.Heat != null)
                {
                    SetStr(sd, L.Heat + r, g.Heating == "Y" ? "Y" : "NA");
                    foreach (var hc in L.HeatDetail) SetStr(sd, hc + r, g.Heating == "Y" ? "" : "NA");
                }
                if (L.Comp != null) SetStr(sd, L.Comp + r, g.Component);
                if (L.Material != null) SetStr(sd, L.Material + r, Layout.MaterialOf(g));
                if (L.Floor != null) SetStr(sd, L.Floor + r, g.Floor);
                if (L.Size != null) SetStr(sd, L.Size + r, g.Size);
                if (Layout.IsGradeG(g.Gas)) foreach (var nc in L.GradeGNA) SetStr(sd, nc + r, "NA");
                if (L.Loc != null) SetStr(sd, L.Loc + r, L.LocText(g.Floor, data.Column ?? "", data.Tool));
                foreach (var fx in L.Fixed) SetStr(sd, fx.Key + r, fx.Value);
            }
            StepFill.Apply(z, sd, data, L, log);
            entry.Delete();
            var ne = z.CreateEntry(sheetPath, CompressionLevel.Optimal);
            using (var s = ne.Open())
            using (var w = XmlWriter.Create(s, new XmlWriterSettings { Encoding = new UTF8Encoding(false) }))
                xd.Save(w);

            // Title 頁標題：「MTF FA - TI Special Gas Hook up Checklist / 二次配Special Gas 系統安裝作業點檢表」依氣體種類替換
            if (!string.IsNullOrEmpty(data.GasTitle) && data.GasTitle != "Special Gas")
            {
                string tp = FindSheet(z, "title");
                var te = tp == null ? null : z.GetEntry(tp);
                if (te != null)
                {
                    XDocument tx; using (var st = te.Open()) tx = XDocument.Load(st, LoadOptions.PreserveWhitespace);
                    var tsd = tx.Root.Element(X("sheetData")); bool changed = false;
                    foreach (var c in tsd.Descendants(X("c")).ToList())
                    {
                        string txt = CellText(z, c);
                        if (txt == null || !txt.Contains("Special Gas") || !txt.Contains("Checklist")) continue;
                        SetStr(tsd, (string)c.Attribute("r"), txt.Replace("Special Gas", data.GasTitle)); changed = true;
                    }
                    if (changed)
                    {
                        te.Delete(); var tne = z.CreateEntry(tp, CompressionLevel.Optimal);
                        using (var st = tne.Open()) using (var w = XmlWriter.Create(st, new XmlWriterSettings { Encoding = new UTF8Encoding(false) })) tx.Save(w);
                    }
                }
            }
        }
    }

    // ---- 在 afterRow 之後插入 n 列：複製 afterRow-1 那一列 (含預先打好的文字、格式、列高、合併儲存格)，下方內容全部往下移 ----
    static readonly Regex rxRef = new Regex(@"^(\$?)([A-Z]{1,3})(\$?)(\d+)$");
    static string ShiftRef(string r, int after, int n)
    {
        var m = rxRef.Match(r); if (!m.Success) return r;
        int row = int.Parse(m.Groups[4].Value); if (row > after) row += n;
        return m.Groups[1].Value + m.Groups[2].Value + m.Groups[3].Value + row;
    }
    static string ShiftRange(string range, int after, int n)
    {
        return string.Join(" ", range.Split(' ').Select(part => string.Join(":", part.Split(':').Select(x => ShiftRef(x, after, n)))));
    }
    // 公式文字裡本工作表的 A1 參照 (不含「其他表!」、不在引號內) 列號 > after 的加 n
    static readonly Regex rxFormulaRef = new Regex(@"(""[^""]*"")|('[^']*'!|\b[A-Za-z_][\w.]*!)?(\$?[A-Z]{1,3}\$?)(\d+)(?![\w(])");
    static string ShiftFormula(string f, int after, int n)
    {
        return rxFormulaRef.Replace(f, m =>
        {
            if (m.Groups[1].Success || m.Groups[2].Success) return m.Value;   // 字串或其他工作表
            int row = int.Parse(m.Groups[4].Value);
            return m.Groups[3].Value + (row > after ? row + n : row);
        });
    }
    // 移除 calcChain (公式位置變了，讓 Excel 開檔時自己重建)
    static void RemoveCalcChain(ZipArchive z)
    {
        var e = z.GetEntry("xl/calcChain.xml"); if (e == null) return;
        e.Delete();
        foreach (var name in new[] { "[Content_Types].xml", "xl/_rels/workbook.xml.rels" })
        {
            var en = z.GetEntry(name); if (en == null) continue;
            XDocument d; using (var st = en.Open()) d = XDocument.Load(st);
            d.Root.Elements().Where(x => ((string)x.Attribute("PartName") ?? (string)x.Attribute("Target") ?? "").EndsWith("calcChain.xml")).Remove();
            en.Delete();
            var ne = z.CreateEntry(name, CompressionLevel.Optimal);
            using (var st = ne.Open()) d.Save(st);
        }
    }
    static void InsertRows(ZipArchive z, string sheetPath, XDocument xd, int after, int n)
    {
        var root = xd.Root; var sd = root.Element(X("sheetData"));
        int tplRow = after - 1;
        // 1. 下方列往下移
        foreach (var r in sd.Elements(X("row")).ToList())
        {
            int rn = (int)r.Attribute("r"); if (rn <= after) continue;
            r.SetAttributeValue("r", rn + n);
            foreach (var c in r.Elements(X("c"))) c.SetAttributeValue("r", ShiftRef((string)c.Attribute("r"), after, n));
        }
        // 1b. 公式：本表內的列參照、共用公式範圍一起往下移 (不然 Excel 會說檔案損毀要修復)
        foreach (var f in sd.Descendants(X("f")))
        {
            var ra = f.Attribute("ref"); if (ra != null) ra.Value = ShiftRange(ra.Value, after, n);
            if (!string.IsNullOrEmpty(f.Value)) f.Value = ShiftFormula(f.Value, after, n);
        }
        RemoveCalcChain(z);
        // 2. 合併儲存格
        var mcs = root.Element(X("mergeCells"));
        var tplMerges = new List<string>();
        if (mcs != null)
        {
            foreach (var mc in mcs.Elements(X("mergeCell")))
            {
                string rf = (string)mc.Attribute("ref");
                var parts = rf.Split(':');
                if (parts.Length == 2 && RowOf(parts[0]) == tplRow && RowOf(parts[1]) == tplRow) tplMerges.Add(rf);
                mc.SetAttributeValue("ref", ShiftRange(rf, after, n));
            }
        }
        // 3. 複製範本列
        var tpl = sd.Elements(X("row")).FirstOrDefault(r => (int)r.Attribute("r") == tplRow);
        var anchor = sd.Elements(X("row")).FirstOrDefault(r => (int)r.Attribute("r") == after);
        for (int i = n; i >= 1; i--)
        {
            int nr = after + i;
            var clone = tpl != null ? new XElement(tpl) : new XElement(X("row"));
            clone.SetAttributeValue("r", nr);
            foreach (var c in clone.Elements(X("c")))
            {
                string cr = (string)c.Attribute("r"); var m = rxRef.Match(cr);
                c.SetAttributeValue("r", m.Groups[2].Value + nr);
                var f = c.Element(X("f")); if (f != null) { f.Remove(); var v = c.Element(X("v")); if (v != null) v.Remove(); }
            }
            if (anchor != null) anchor.AddAfterSelf(clone); else sd.Add(clone);
            if (mcs != null)
                foreach (var rf in tplMerges)
                {
                    var parts = rf.Split(':');
                    mcs.Add(new XElement(X("mergeCell"), new XAttribute("ref", Regex.Replace(parts[0], @"\d+", nr.ToString()) + ":" + Regex.Replace(parts[1], @"\d+", nr.ToString()))));
                }
        }
        if (mcs != null) mcs.SetAttributeValue("count", mcs.Elements(X("mergeCell")).Count());
        // 3b. 手動分頁點 (列印排版)：插入點以下的分頁一起往下移
        var rb = root.Element(X("rowBreaks"));
        if (rb != null)
            foreach (var brk in rb.Elements(X("brk")))
            {
                int id = (int?)brk.Attribute("id") ?? 0;
                if (id >= after) brk.SetAttributeValue("id", id + n);
            }
        // 4. dimension / 其他範圍屬性
        var dim = root.Element(X("dimension")); if (dim != null) dim.SetAttributeValue("ref", ShiftRange((string)dim.Attribute("ref"), after, n));
        foreach (var e in root.Descendants().Where(e => e.Name.LocalName == "dataValidation" || e.Name.LocalName == "conditionalFormatting" || e.Name.LocalName == "hyperlink"))
        {
            var a = e.Attribute("sqref") ?? e.Attribute("ref"); if (a != null) a.Value = ShiftRange(a.Value, after, n);
        }
        // 5. 圖片位置 (drawing 錨點，列為 0 起算)
        var relsPath = Path.GetDirectoryName(sheetPath).Replace('\\', '/') + "/_rels/" + Path.GetFileName(sheetPath) + ".rels";
        var relEntry = z.GetEntry(relsPath);
        if (relEntry != null)
        {
            XDocument rels; using (var st = relEntry.Open()) rels = XDocument.Load(st);
            foreach (var rel in rels.Root.Elements().Where(r => ((string)r.Attribute("Type") ?? "").EndsWith("/drawing")))
            {
                string target = (string)rel.Attribute("Target");
                string dpath = target.StartsWith("/") ? target.Substring(1) : NormPath(Path.GetDirectoryName(sheetPath).Replace('\\', '/') + "/" + target);
                var de = z.GetEntry(dpath); if (de == null) continue;
                string txt; using (var st = new StreamReader(de.Open(), Encoding.UTF8)) txt = st.ReadToEnd();
                txt = Regex.Replace(txt, @"<xdr:row>(\d+)</xdr:row>", m => { int v = int.Parse(m.Groups[1].Value); return "<xdr:row>" + (v >= after ? v + n : v) + "</xdr:row>"; });
                de.Delete();
                var ne = z.CreateEntry(dpath, CompressionLevel.Optimal);
                using (var st = new StreamWriter(ne.Open(), new UTF8Encoding(false))) st.Write(txt);
            }
        }
        // 6. 列印範圍等定義名稱
        var wbEntry = z.GetEntry("xl/workbook.xml");
        string wb; using (var st = new StreamReader(wbEntry.Open(), Encoding.UTF8)) wb = st.ReadToEnd();
        string wb2 = Regex.Replace(wb, @"(<definedName[^>]*>)([^<]*supervisor[^<]*)(</definedName>)", m =>
            m.Groups[1].Value + Regex.Replace(m.Groups[2].Value, @"\$([A-Z]{1,3})\$(\d+)", mm => { int v = int.Parse(mm.Groups[2].Value); return "$" + mm.Groups[1].Value + "$" + (v > after ? v + n : v); }) + m.Groups[3].Value);
        if (wb2 != wb)
        {
            wbEntry.Delete(); var ne = z.CreateEntry("xl/workbook.xml", CompressionLevel.Optimal);
            using (var st = new StreamWriter(ne.Open(), new UTF8Encoding(false))) st.Write(wb2);
        }
    }
    static string NormPath(string p)
    {
        var stack = new List<string>();
        foreach (var part in p.Split('/')) { if (part == "..") { if (stack.Count > 0) stack.RemoveAt(stack.Count - 1); } else if (part != "." && part != "") stack.Add(part); }
        return string.Join("/", stack);
    }

    static int FindLastDataRow(ZipArchive z, XElement sd, Layout L)
    {
        foreach (var r in sd.Elements(X("row")))
        {
            int rn = (int)r.Attribute("r"); if (rn <= L.FirstRow) continue;
            foreach (var c in r.Elements(X("c")).Take(4))
            {
                string txt = CellText(z, c);
                if (txt != null && txt.Contains("填寫說明")) return rn - 1;
            }
        }
        return L.TemplateLastRow;
    }
    // 某一列每個有值的儲存格 (欄位參照 → 文字)
    // 從「7 kg/cm2」「1458 LPM」取出數字部分
    public static string Num(string s) { return Regex.Match(s ?? "", @"\d+(\.\d+)?(\s*[~\-]\s*\d+(\.\d+)?)?").Value; }
    static Dictionary<string, string> RowValues(ZipArchive z, XElement sd, int row)
    {
        var res = new Dictionary<string, string>();
        var r = sd.Elements(X("row")).FirstOrDefault(e => (int)e.Attribute("r") == row);
        if (r == null) return res;
        foreach (var c in r.Elements(X("c")))
        {
            string col = Regex.Match((string)c.Attribute("r"), "^[A-Z]+").Value;
            string t = CellText(z, c);
            if (!string.IsNullOrEmpty(t)) res[col] = t;
        }
        return res;
    }
    static void ResetRow(ZipArchive z, XElement sd, int row, Dictionary<string, string> proto)
    {
        var r = sd.Elements(X("row")).FirstOrDefault(e => (int)e.Attribute("r") == row);
        if (r != null)
            foreach (var c in r.Elements(X("c")).ToList())
            {
                string col = Regex.Match((string)c.Attribute("r"), "^[A-Z]+").Value;
                bool hasVal = c.Element(X("v")) != null || c.Element(X("is")) != null;
                if (hasVal && !proto.ContainsKey(col)) SetStr(sd, col + row, "");
            }
        foreach (var kv in proto)
        {
            var c = GetCell(sd, kv.Key + row, false);
            if (c == null || CellText(z, c) != kv.Value) SetStr(sd, kv.Key + row, kv.Value);
        }
    }

    static string FindSheet(ZipArchive z, string nameContains)
    {
        var rels = new Dictionary<string, string>();
        using (var s = z.GetEntry("xl/_rels/workbook.xml.rels").Open()) { var xd = XDocument.Load(s); foreach (var r in xd.Root.Elements()) rels[(string)r.Attribute("Id")] = (string)r.Attribute("Target"); }
        using (var s = z.GetEntry("xl/workbook.xml").Open())
        {
            var xd = XDocument.Load(s); XNamespace rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            foreach (var sh in xd.Descendants(X("sheet")))
            {
                string name = (string)sh.Attribute("name");
                if (name.ToLowerInvariant().Contains(nameContains)) { string t = rels[(string)sh.Attribute(rn + "id")]; return t.StartsWith("/") ? t.Substring(1) : "xl/" + t; }
            }
        }
        return null;
    }

    static List<string> sharedCache; static ZipArchive sharedZip;
    static string CellText(ZipArchive z, XElement c)
    {
        string t = (string)c.Attribute("t");
        if (t == "inlineStr") return string.Concat(c.Descendants(X("t")).Select(e => e.Value));
        var v = c.Element(X("v")); if (v == null) return null;
        if (t == "s")
        {
            if (sharedZip != z || sharedCache == null)
            {
                sharedZip = z; sharedCache = new List<string>();
                var e = z.GetEntry("xl/sharedStrings.xml");
                if (e != null) using (var s = e.Open()) { var xd = XDocument.Load(s); foreach (var si in xd.Root.Elements(X("si"))) sharedCache.Add(string.Concat(si.Elements().Where(el => el.Name.LocalName != "rPh").DescendantsAndSelf(X("t")).Select(el => el.Value))); }
            }
            int i; if (int.TryParse(v.Value, out i) && i < sharedCache.Count) return sharedCache[i];
            return null;
        }
        return v.Value;
    }

    static int RowOf(string r) { return int.Parse(Regex.Match(r, @"\d+").Value); }
    static XElement GetCell(XElement sd, string refName, bool create)
    {
        int rn = RowOf(refName); int ci = XlsxReader.ColIndex(refName);
        XElement row = null;
        foreach (var r in sd.Elements(X("row")))
        {
            int n = (int)r.Attribute("r");
            if (n == rn) { row = r; break; }
            if (n > rn) { if (!create) return null; row = new XElement(X("row"), new XAttribute("r", rn)); r.AddBeforeSelf(row); break; }
        }
        if (row == null) { if (!create) return null; row = new XElement(X("row"), new XAttribute("r", rn)); sd.Add(row); }
        foreach (var c in row.Elements(X("c")))
        {
            string cr = (string)c.Attribute("r"); int cc = XlsxReader.ColIndex(cr);
            if (cc == ci) return c;
            if (cc > ci) { if (!create) return null; var nc = new XElement(X("c"), new XAttribute("r", refName)); c.AddBeforeSelf(nc); return nc; }
        }
        if (!create) return null;
        var n2 = new XElement(X("c"), new XAttribute("r", refName)); row.Add(n2); return n2;
    }
    static string StyleOf(XElement sd, string refName) { var c = GetCell(sd, refName, false); return c == null ? null : (string)c.Attribute("s"); }
    static void Clear(XElement c) { c.Elements().Remove(); var t = c.Attribute("t"); if (t != null) t.Remove(); }
    static void SetStr(XElement sd, string refName, string val, string style = null)
    {
        var c = GetCell(sd, refName, true); Clear(c);
        if (style != null) c.SetAttributeValue("s", style);
        if (string.IsNullOrEmpty(val)) return;
        c.SetAttributeValue("t", "inlineStr");
        var tEl = new XElement(X("t"), val);
        if (val != val.Trim() || val.Contains("\n")) tEl.Add(new XAttribute(XNamespace.Xml + "space", "preserve"));
        c.Add(new XElement(X("is"), tEl));
    }
    // 儲存格格式是日期 → 寫日期數值；不是 (例 SG V3、BA 母版) → 寫文字 yyyy/MM/dd，避免顯示成 46235
    static HashSet<int> dateStyles;
    static void LoadDateStyles(ZipArchive z)
    {
        dateStyles = new HashSet<int>();
        var e = z.GetEntry("xl/styles.xml"); if (e == null) return;
        XDocument x; using (var st = e.Open()) x = XDocument.Load(st);
        var custom = new Dictionary<int, string>();
        var nf = x.Root.Element(X("numFmts"));
        if (nf != null) foreach (var f in nf.Elements(X("numFmt"))) custom[(int)f.Attribute("numFmtId")] = (string)f.Attribute("formatCode") ?? "";
        var xfs = x.Root.Element(X("cellXfs")); if (xfs == null) return;
        int i = 0;
        foreach (var xf in xfs.Elements(X("xf")))
        {
            int id = (int?)xf.Attribute("numFmtId") ?? 0; string code;
            bool isDate = (id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 50 && id <= 58)
                || (custom.TryGetValue(id, out code) && Regex.IsMatch(Regex.Replace(code, "\"[^\"]*\"|\\[[^\\]]*\\]", ""), "[yYdD]"));
            if (isDate) dateStyles.Add(i);
            i++;
        }
    }
    static void SetDate(XElement sd, string refName, DateTime? d)
    {
        var c = GetCell(sd, refName, true);
        int st; bool isDate = int.TryParse((string)c.Attribute("s"), out st) && dateStyles != null && dateStyles.Contains(st);
        if (d == null) { Clear(c); return; }
        if (!isDate) { SetStr(sd, refName, d.Value.ToString("yyyy/MM/dd")); return; }
        Clear(c);
        c.Add(new XElement(X("v"), d.Value.ToOADate().ToString(CultureInfo.InvariantCulture)));
    }
}
