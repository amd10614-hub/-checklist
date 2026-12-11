using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

// ===== 極簡 PDF 文字擷取 (含座標) =====
class PdfName { public string N; public PdfName(string n) { N = n; } public override string ToString() { return "/" + N; } }
class PdfRef { public int Num; public PdfRef(int n) { Num = n; } }
class PdfKw { public string K; public PdfKw(string k) { K = k; } public override string ToString() { return K; } }
class PdfStr { public byte[] B; public PdfStr(byte[] b) { B = b; } }
class PdfDict : Dictionary<string, object> { }
class PdfStream { public PdfDict Dict; public byte[] Raw; }

class PdfLexer
{
    readonly byte[] d; public int P; readonly int end;
    public PdfLexer(byte[] data, int start = 0, int endPos = -1) { d = data; P = start; end = endPos < 0 ? data.Length : endPos; }
    public bool Eof { get { SkipWs(); return P >= end; } }
    static bool IsWs(byte c) { return c == 0 || c == 9 || c == 10 || c == 12 || c == 13 || c == 32; }
    static bool IsDelim(byte c) { return c == '(' || c == ')' || c == '<' || c == '>' || c == '[' || c == ']' || c == '{' || c == '}' || c == '/' || c == '%'; }
    public void SkipWs()
    {
        while (P < end)
        {
            byte c = d[P];
            if (IsWs(c)) { P++; continue; }
            if (c == '%') { while (P < end && d[P] != 10 && d[P] != 13) P++; continue; }
            break;
        }
    }
    public object Next()
    {
        SkipWs();
        if (P >= end) return null;
        byte c = d[P];
        if (c == '/') { P++; var sb = new StringBuilder(); while (P < end && !IsWs(d[P]) && !IsDelim(d[P])) { if (d[P] == '#' && P + 2 < end) { try { sb.Append((char)Convert.ToByte(Encoding.ASCII.GetString(d, P + 1, 2), 16)); P += 3; continue; } catch { } } sb.Append((char)d[P]); P++; } return new PdfName(sb.ToString()); }
        if (c == '(') return ReadLiteral();
        if (c == '<')
        {
            if (P + 1 < end && d[P + 1] == '<') { P += 2; return ReadDict(); }
            P++; var hex = new StringBuilder();
            while (P < end && d[P] != '>') { char ch = (char)d[P]; if (Uri.IsHexDigit(ch)) hex.Append(ch); P++; }
            P++; if (hex.Length % 2 == 1) hex.Append('0');
            var b = new byte[hex.Length / 2]; for (int i = 0; i < b.Length; i++) b[i] = Convert.ToByte(hex.ToString(i * 2, 2), 16);
            return new PdfStr(b);
        }
        if (c == '[') { P++; var list = new List<object>(); while (true) { SkipWs(); if (P >= end) break; if (d[P] == ']') { P++; break; } var o = Next(); if (o == null) break; list.Add(o); } return list; }
        if (c == ']' || c == '>' || c == ')' || c == '{' || c == '}') { P++; return new PdfKw(((char)c).ToString()); }
        if ((c >= '0' && c <= '9') || c == '-' || c == '+' || c == '.')
        {
            double v = ReadNum();
            // int int R ?
            int save = P;
            if (v >= 0 && v == Math.Floor(v))
            {
                SkipWs();
                if (P < end && d[P] >= '0' && d[P] <= '9')
                {
                    int p2 = P; double g = ReadNum(); SkipWs();
                    if (P < end && d[P] == 'R' && (P + 1 >= end || IsWs(d[P + 1]) || IsDelim(d[P + 1]))) { P++; return new PdfRef((int)v); }
                }
                P = save;
            }
            return v;
        }
        var kw = new StringBuilder();
        while (P < end && !IsWs(d[P]) && !IsDelim(d[P])) { kw.Append((char)d[P]); P++; }
        if (kw.Length == 0) { P++; return new PdfKw("?"); }
        string k = kw.ToString();
        if (k == "true") return true; if (k == "false") return false; if (k == "null") return new PdfKw("null");
        return new PdfKw(k);
    }
    double ReadNum()
    {
        int s = P; while (P < end && ((d[P] >= '0' && d[P] <= '9') || d[P] == '-' || d[P] == '+' || d[P] == '.')) P++;
        string t = Encoding.ASCII.GetString(d, s, P - s);
        if (t.Length > 1 && t.LastIndexOf('-') > 0) t = t.Substring(0, 1) + t.Substring(1).Replace("-", "");
        double v; double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out v); return v;
    }
    PdfStr ReadLiteral()
    {
        P++; int depth = 1; var ms = new MemoryStream();
        while (P < end)
        {
            byte c = d[P++];
            if (c == '\\')
            {
                if (P >= end) break; byte e = d[P++];
                switch (e)
                {
                    case (byte)'n': ms.WriteByte(10); break; case (byte)'r': ms.WriteByte(13); break;
                    case (byte)'t': ms.WriteByte(9); break; case (byte)'b': ms.WriteByte(8); break; case (byte)'f': ms.WriteByte(12); break;
                    case 13: if (P < end && d[P] == 10) P++; break; case 10: break;
                    default:
                        if (e >= '0' && e <= '7') { int v = e - '0'; for (int i = 0; i < 2 && P < end && d[P] >= '0' && d[P] <= '7'; i++) v = v * 8 + (d[P++] - '0'); ms.WriteByte((byte)v); }
                        else ms.WriteByte(e); break;
                }
                continue;
            }
            if (c == '(') depth++;
            if (c == ')') { depth--; if (depth == 0) break; }
            ms.WriteByte(c);
        }
        return new PdfStr(ms.ToArray());
    }
    PdfDict ReadDict()
    {
        var dict = new PdfDict();
        while (true)
        {
            SkipWs(); if (P >= end) break;
            if (d[P] == '>' && P + 1 < end && d[P + 1] == '>') { P += 2; break; }
            var k = Next(); if (k == null) break;
            var kn = k as PdfName; if (kn == null) continue;
            var v = Next(); dict[kn.N] = v;
        }
        return dict;
    }
    // inline image: skip ID ... EI
    public void SkipInlineImage()
    {
        while (P + 2 < end)
        {
            if ((IsWs(d[P])) && d[P + 1] == 'E' && d[P + 2] == 'I' && (P + 3 >= end || IsWs(d[P + 3]))) { P += 3; return; }
            P++;
        }
        P = end;
    }
}

class PdfDoc
{
    public Dictionary<int, object> Objs = new Dictionary<int, object>();
    byte[] data;
    public PdfDoc(byte[] bytes)
    {
        data = bytes;
        string s = Encoding.GetEncoding(28591).GetString(bytes);
        if (s.Contains("/Encrypt")) throw new Exception("PDF 有加密，無法讀取");
        var rx = new Regex(@"(\d+)\s+(\d+)\s+obj\b");
        int pos = 0;
        while (true)
        {
            var m = rx.Match(s, pos); if (!m.Success) break;
            int num = int.Parse(m.Groups[1].Value);
            int after = m.Index + m.Length;
            pos = after;
            try
            {
                var lx = new PdfLexer(bytes, after);
                var o = lx.Next();
                int p2 = lx.P;
                var nx = lx.Next();
                if (nx is PdfKw && ((PdfKw)nx).K == "stream" && o is PdfDict)
                {
                    int st = lx.P; if (st < bytes.Length && bytes[st] == 13) st++; if (st < bytes.Length && bytes[st] == 10) st++;
                    var dict = (PdfDict)o; int len = -1;
                    if (dict.ContainsKey("Length") && dict["Length"] is double) len = (int)(double)dict["Length"];
                    int en;
                    if (len >= 0 && st + len <= bytes.Length && s.IndexOf("endstream", st + len, Math.Min(40, bytes.Length - st - len), StringComparison.Ordinal) >= 0) en = st + len;
                    else { en = s.IndexOf("endstream", st, StringComparison.Ordinal); if (en < 0) en = bytes.Length; int e2 = en; while (e2 > st && (bytes[e2 - 1] == 10 || bytes[e2 - 1] == 13)) e2--; en = e2; }
                    var raw = new byte[en - st]; Array.Copy(bytes, st, raw, 0, raw.Length);
                    Objs[num] = new PdfStream { Dict = dict, Raw = raw };
                    int es = s.IndexOf("endstream", en, StringComparison.Ordinal); pos = es > 0 ? es : en;
                }
                else { Objs[num] = o; pos = Math.Max(pos, p2); }
            }
            catch { }
        }
        // object streams
        foreach (var kv in Objs.ToList())
        {
            var st = kv.Value as PdfStream; if (st == null) continue;
            if (NameOf(st.Dict, "Type") != "ObjStm") continue;
            try
            {
                var dec = Decode(st); int n = (int)Num(st.Dict, "N"); int first = (int)Num(st.Dict, "First");
                var lx = new PdfLexer(dec); var pairs = new List<int[]>();
                for (int i = 0; i < n; i++) { var a = lx.Next(); var b = lx.Next(); pairs.Add(new[] { (int)(double)a, (int)(double)b }); }
                foreach (var pr in pairs)
                {
                    if (Objs.ContainsKey(pr[0]) && !(Objs[pr[0]] is PdfKw)) continue;
                    var l2 = new PdfLexer(dec, first + pr[1]); Objs[pr[0]] = l2.Next();
                }
            }
            catch { }
        }
    }
    public object R(object o) { int guard = 0; while (o is PdfRef && guard++ < 20) { object v; o = Objs.TryGetValue(((PdfRef)o).Num, out v) ? v : null; } return o; }
    public PdfDict D(object o) { o = R(o); if (o is PdfStream) return ((PdfStream)o).Dict; return o as PdfDict; }
    public static string NameOf(PdfDict d, string k) { object v; if (d != null && d.TryGetValue(k, out v) && v is PdfName) return ((PdfName)v).N; return null; }
    public double Num(PdfDict d, string k, double def = 0) { object v; if (d != null && d.TryGetValue(k, out v)) { v = R(v); if (v is double) return (double)v; } return def; }
    public object Get(PdfDict d, string k) { object v; if (d != null && d.TryGetValue(k, out v)) return R(v); return null; }

    public byte[] Decode(PdfStream s)
    {
        byte[] b = s.Raw;
        var f = Get(s.Dict, "Filter"); var filters = new List<string>();
        if (f is PdfName) filters.Add(((PdfName)f).N); else if (f is List<object>) foreach (var x in (List<object>)f) if (x is PdfName) filters.Add(((PdfName)x).N);
        var parms = Get(s.Dict, "DecodeParms");
        foreach (var fl in filters)
        {
            if (fl == "FlateDecode" || fl == "Fl") { b = Inflate(b); var pd = parms is List<object> ? D(((List<object>)parms).FirstOrDefault()) : D(parms); b = Predict(b, pd); }
            else if (fl == "ASCIIHexDecode" || fl == "AHx") { var h = new StringBuilder(); foreach (var c in b) { if (c == '>') break; if (Uri.IsHexDigit((char)c)) h.Append((char)c); } if (h.Length % 2 == 1) h.Append('0'); var o = new byte[h.Length / 2]; for (int i = 0; i < o.Length; i++) o[i] = Convert.ToByte(h.ToString(i * 2, 2), 16); b = o; }
            else if (fl == "ASCII85Decode" || fl == "A85") b = A85(b);
            else return new byte[0];
        }
        return b;
    }
    static byte[] Inflate(byte[] b)
    {
        foreach (int skip in new[] { 2, 0 })
        {
            if (b.Length <= skip) continue;
            var outp = new MemoryStream();
            try
            {
                using (var ds = new DeflateStream(new MemoryStream(b, skip, b.Length - skip), CompressionMode.Decompress))
                {
                    var buf = new byte[65536]; int n;
                    while (true) { try { n = ds.Read(buf, 0, buf.Length); } catch { break; } if (n <= 0) break; outp.Write(buf, 0, n); }
                }
            }
            catch { }
            if (outp.Length > 0) return outp.ToArray();
        }
        return new byte[0];
    }
    byte[] Predict(byte[] b, PdfDict p)
    {
        if (p == null) return b; int pred = (int)Num(p, "Predictor", 1); if (pred < 10) return b;
        int cols = (int)Num(p, "Columns", 1), colors = (int)Num(p, "Colors", 1), bpc = (int)Num(p, "BitsPerComponent", 8);
        int bpp = Math.Max(1, colors * bpc / 8); int rowLen = (cols * colors * bpc + 7) / 8;
        var outp = new MemoryStream(); var prev = new byte[rowLen];
        for (int i = 0; i + rowLen < b.Length + 1 && i < b.Length; i += rowLen + 1)
        {
            int t = b[i]; var row = new byte[rowLen]; int n = Math.Min(rowLen, b.Length - i - 1); Array.Copy(b, i + 1, row, 0, n);
            for (int x = 0; x < rowLen; x++)
            {
                int a = x >= bpp ? row[x - bpp] : 0, up = prev[x], c = x >= bpp ? prev[x - bpp] : 0;
                switch (t) { case 1: row[x] = (byte)(row[x] + a); break; case 2: row[x] = (byte)(row[x] + up); break; case 3: row[x] = (byte)(row[x] + (a + up) / 2); break; case 4: { int pp = a + up - c, pa = Math.Abs(pp - a), pb = Math.Abs(pp - up), pc = Math.Abs(pp - c); row[x] = (byte)(row[x] + (pa <= pb && pa <= pc ? a : pb <= pc ? up : c)); break; } }
            }
            outp.Write(row, 0, rowLen); prev = row;
        }
        return outp.ToArray();
    }
    static byte[] A85(byte[] b)
    {
        var o = new MemoryStream(); uint acc = 0; int cnt = 0;
        foreach (var c in b)
        {
            if (c == '~') break; if (c <= 32) continue;
            if (c == 'z' && cnt == 0) { o.Write(new byte[4], 0, 4); continue; }
            acc = acc * 85 + (uint)(c - 33); cnt++;
            if (cnt == 5) { o.WriteByte((byte)(acc >> 24)); o.WriteByte((byte)(acc >> 16)); o.WriteByte((byte)(acc >> 8)); o.WriteByte((byte)acc); acc = 0; cnt = 0; }
        }
        if (cnt > 1) { for (int i = cnt; i < 5; i++) acc = acc * 85 + 84; for (int i = 0; i < cnt - 1; i++) o.WriteByte((byte)(acc >> (24 - 8 * i))); }
        return o.ToArray();
    }

    public List<PdfDict> Pages()
    {
        var res = new List<PdfDict>();
        // via catalog
        foreach (var o in Objs.Values)
        {
            var d = o as PdfDict; if (d == null) continue;
            if (NameOf(d, "Type") == "Catalog") { Walk(D(d.ContainsKey("Pages") ? d["Pages"] : null), res, 0); if (res.Count > 0) return res; }
        }
        foreach (var kv in Objs.OrderBy(k => k.Key)) { var d = kv.Value as PdfDict; if (d != null && NameOf(d, "Type") == "Page") res.Add(d); }
        return res;
    }
    void Walk(PdfDict n, List<PdfDict> res, int depth)
    {
        if (n == null || depth > 30) return;
        string t = NameOf(n, "Type");
        if (t == "Page" || (t == null && n.ContainsKey("Contents"))) { res.Add(n); return; }
        var kids = Get(n, "Kids") as List<object>; if (kids == null) return;
        foreach (var k in kids) Walk(D(k), res, depth + 1);
    }
    public object Inherited(PdfDict page, string key)
    {
        var p = page; int g = 0;
        while (p != null && g++ < 30) { var v = Get(p, key); if (v != null) return v; p = D(p.ContainsKey("Parent") ? p["Parent"] : null); }
        return null;
    }
}

class PdfFont
{
    public Dictionary<uint, string> Uni = new Dictionary<uint, string>();
    public List<int[]> Space = new List<int[]>(); // [len, lo, hi]
    public bool TwoByte; public Dictionary<uint, double> W = new Dictionary<uint, double>(); public double DW = 500;
    public bool HasToUnicode;
    public string[] Diff = new string[256];
    static readonly Encoding cp1252 = Encoding.GetEncoding(1252);

    public PdfFont(PdfDoc doc, PdfDict f)
    {
        string sub = PdfDoc.NameOf(f, "Subtype");
        TwoByte = sub == "Type0";
        var tu = doc.R(f.ContainsKey("ToUnicode") ? f["ToUnicode"] : null) as PdfStream;
        if (tu != null) { try { ParseCMap(Encoding.GetEncoding(28591).GetString(doc.Decode(tu))); HasToUnicode = Uni.Count > 0; } catch { } }
        if (TwoByte)
        {
            var df = doc.Get(f, "DescendantFonts") as List<object>;
            var cid = df != null && df.Count > 0 ? doc.D(df[0]) : null;
            if (cid != null)
            {
                DW = doc.Num(cid, "DW", 1000);
                var w = doc.Get(cid, "W") as List<object>;
                if (w != null)
                {
                    int i = 0;
                    while (i < w.Count)
                    {
                        var a = doc.R(w[i]); if (!(a is double)) { i++; continue; }
                        uint c0 = (uint)(double)a; if (i + 1 >= w.Count) break;
                        var b = doc.R(w[i + 1]);
                        if (b is List<object>) { uint c = c0; foreach (var x in (List<object>)b) { var xv = doc.R(x); if (xv is double) W[c] = (double)xv; c++; } i += 2; }
                        else if (b is double && i + 2 < w.Count) { var wv = doc.R(w[i + 2]); double ww = wv is double ? (double)wv : DW; for (uint c = c0; c <= (uint)(double)b && c - c0 < 70000; c++) W[c] = ww; i += 3; }
                        else i++;
                    }
                }
            }
            if (Space.Count == 0) Space.Add(new[] { 2, 0, 0xFFFF });
        }
        else
        {
            DW = 500;
            var fd = doc.D(f.ContainsKey("FontDescriptor") ? f["FontDescriptor"] : null);
            if (fd != null) { double mw = doc.Num(fd, "MissingWidth", 0); if (mw > 0) DW = mw; }
            var ws = doc.Get(f, "Widths") as List<object>; int fc = (int)doc.Num(f, "FirstChar", 0);
            if (ws != null) for (int i = 0; i < ws.Count; i++) { var v = doc.R(ws[i]); if (v is double) W[(uint)(fc + i)] = (double)v; }
            var enc = doc.Get(f, "Encoding") as PdfDict;
            if (enc != null)
            {
                var dif = doc.Get(enc, "Differences") as List<object>;
                if (dif != null) { int code = 0; foreach (var x in dif) { var xv = doc.R(x); if (xv is double) code = (int)(double)xv; else if (xv is PdfName && code < 256) { Diff[code] = ((PdfName)xv).N; code++; } } }
            }
            if (Space.Count == 0) Space.Add(new[] { 1, 0, 0xFF });
        }
    }
    void ParseCMap(string s)
    {
        foreach (Match m in Regex.Matches(s, @"begincodespacerange(.*?)endcodespacerange", RegexOptions.Singleline))
            foreach (Match r in Regex.Matches(m.Groups[1].Value, @"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>"))
                Space.Add(new[] { r.Groups[1].Value.Length / 2, Convert.ToInt32(r.Groups[1].Value, 16), Convert.ToInt32(r.Groups[2].Value, 16) });
        Space.Sort((a, b) => a[0].CompareTo(b[0]));
        foreach (Match m in Regex.Matches(s, @"beginbfchar(.*?)endbfchar", RegexOptions.Singleline))
            foreach (Match r in Regex.Matches(m.Groups[1].Value, @"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>"))
                Uni[Convert.ToUInt32(r.Groups[1].Value, 16)] = Utf16(r.Groups[2].Value);
        foreach (Match m in Regex.Matches(s, @"beginbfrange(.*?)endbfrange", RegexOptions.Singleline))
            foreach (Match r in Regex.Matches(m.Groups[1].Value, @"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(\[[^\]]*\]|<[0-9A-Fa-f]*>)"))
            {
                uint lo = Convert.ToUInt32(r.Groups[1].Value, 16), hi = Convert.ToUInt32(r.Groups[2].Value, 16);
                string dst = r.Groups[3].Value;
                if (dst.StartsWith("["))
                {
                    var items = Regex.Matches(dst, @"<([0-9A-Fa-f]*)>"); uint c = lo;
                    foreach (Match it in items) { if (c > hi) break; Uni[c++] = Utf16(it.Groups[1].Value); }
                }
                else
                {
                    string h = dst.Trim('<', '>'); if (h.Length == 0) continue;
                    var bytes = new byte[h.Length / 2]; for (int i = 0; i < bytes.Length; i++) bytes[i] = Convert.ToByte(h.Substring(i * 2, 2), 16);
                    for (uint c = lo; c <= hi && c - lo < 70000; c++)
                    {
                        var bb = (byte[])bytes.Clone(); uint add = c - lo; int k = bb.Length - 1;
                        while (add > 0 && k >= 0) { uint v = bb[k] + add; bb[k] = (byte)(v & 0xFF); add = v >> 8; k--; }
                        Uni[c] = Encoding.BigEndianUnicode.GetString(bb);
                    }
                }
            }
    }
    static string Utf16(string hex)
    {
        if (hex.Length % 4 != 0) hex = hex.PadLeft((hex.Length + 3) / 4 * 4, '0');
        var b = new byte[hex.Length / 2]; for (int i = 0; i < b.Length; i++) b[i] = Convert.ToByte(hex.Substring(i * 2, 2), 16);
        return Encoding.BigEndianUnicode.GetString(b);
    }
    public IEnumerable<Tuple<uint, string, double, bool>> Glyphs(byte[] s)
    {
        int i = 0;
        while (i < s.Length)
        {
            int len = TwoByte ? 2 : 1;
            foreach (var sp in Space)
            {
                int l = sp[0]; if (i + l > s.Length) continue;
                uint v = 0; for (int k = 0; k < l; k++) v = (v << 8) | s[i + k];
                if (v >= sp[1] && v <= sp[2]) { len = l; break; }
            }
            if (i + len > s.Length) len = s.Length - i;
            uint code = 0; for (int k = 0; k < len; k++) code = (code << 8) | s[i + k];
            i += len;
            string u;
            if (!Uni.TryGetValue(code, out u))
            {
                if (TwoByte) u = HasToUnicode ? "" : "";
                else if (Diff[code & 0xFF] != null) u = GlyphName(Diff[code & 0xFF]);
                else u = cp1252.GetString(new[] { (byte)code });
            }
            double w; if (!W.TryGetValue(code, out w)) w = DW;
            yield return Tuple.Create(code, u, w, len == 1 && code == 32);
        }
    }
    static string GlyphName(string n)
    {
        if (n.StartsWith("uni") && n.Length >= 7) { try { return ((char)Convert.ToInt32(n.Substring(3, 4), 16)).ToString(); } catch { } }
        if (n.Length == 1) return n;
        switch (n)
        {
            case "space": return " "; case "zero": return "0"; case "one": return "1"; case "two": return "2"; case "three": return "3"; case "four": return "4";
            case "five": return "5"; case "six": return "6"; case "seven": return "7"; case "eight": return "8"; case "nine": return "9";
            case "period": return "."; case "comma": return ","; case "hyphen": case "minus": return "-"; case "slash": return "/"; case "underscore": return "_";
            case "parenleft": return "("; case "parenright": return ")"; case "colon": return ":"; case "percent": return "%"; case "quotedbl": return "\"";
            case "quotesingle": return "'"; case "plus": return "+"; case "equal": return "="; case "bracketleft": return "["; case "bracketright": return "]";
            case "numbersign": return "#"; case "ampersand": return "&"; case "asterisk": return "*"; case "degree": return "°"; case "semicolon": return ";";
        }
        return "";
    }
}

class TextRun { public double X, Y, X1, Size; public string Text; public override string ToString() { return string.Format("({0:0},{1:0} s{2:0.#}) {3}", X, Y, Size, Text); } }

class PdfTextExtractor
{
    PdfDoc doc; Dictionary<object, PdfFont> fontCache = new Dictionary<object, PdfFont>();
    List<TextRun> runs; double pgX0, pgY0, pgX1, pgY1; int rotate;
    public double PageW, PageH;

    class GS { public double[] Ctm = { 1, 0, 0, 1, 0, 0 }; public PdfFont Font; public double Fs = 1, Tc, Tw, Th = 1, TL, Ts; public GS Clone() { var g = (GS)MemberwiseClone(); g.Ctm = (double[])Ctm.Clone(); return g; } }

    public static List<List<TextRun>> Extract(string path, out List<double[]> sizes)
    {
        var doc = new PdfDoc(File.ReadAllBytes(path));
        var ex = new PdfTextExtractor { doc = doc };
        var pages = new List<List<TextRun>>(); sizes = new List<double[]>();
        foreach (var pg in doc.Pages())
        {
            ex.runs = new List<TextRun>();
            var mb = doc.Inherited(pg, "MediaBox") as List<object>;
            double[] box = { 0, 0, 595, 842 };
            if (mb != null && mb.Count == 4) for (int i = 0; i < 4; i++) { var v = doc.R(mb[i]); if (v is double) box[i] = (double)v; }
            ex.pgX0 = Math.Min(box[0], box[2]); ex.pgX1 = Math.Max(box[0], box[2]); ex.pgY0 = Math.Min(box[1], box[3]); ex.pgY1 = Math.Max(box[1], box[3]);
            var rv = doc.Inherited(pg, "Rotate"); ex.rotate = rv is double ? (((int)(double)rv % 360) + 360) % 360 : 0;
            ex.PageW = ex.rotate % 180 == 0 ? ex.pgX1 - ex.pgX0 : ex.pgY1 - ex.pgY0;
            ex.PageH = ex.rotate % 180 == 0 ? ex.pgY1 - ex.pgY0 : ex.pgX1 - ex.pgX0;
            var res = doc.D(doc.Inherited(pg, "Resources"));
            var contents = doc.Get(pg, "Contents");
            var ms = new MemoryStream();
            var list = contents is List<object> ? (List<object>)contents : new List<object> { contents };
            foreach (var c in list) { var st = doc.R(c) as PdfStream; if (st != null) { var b = doc.Decode(st); ms.Write(b, 0, b.Length); ms.WriteByte(10); } }
            try { ex.Run(ms.ToArray(), res, new GS(), 0); } catch { }
            pages.Add(ex.runs); sizes.Add(new[] { ex.PageW, ex.PageH });
        }
        return pages;
    }

    static double[] Mul(double[] a, double[] b) // a x b
    {
        return new[] { a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3], a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3], a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5] };
    }
    void ToPage(double x, double y, out double px, out double py)
    {
        switch (rotate)
        {
            case 90: px = y - pgY0; py = x - pgX0; break;
            case 180: px = pgX1 - x; py = y - pgY0; break;
            case 270: px = pgY1 - y; py = pgX1 - x; break;
            default: px = x - pgX0; py = pgY1 - y; break;
        }
    }

    PdfFont GetFont(PdfDict res, string name)
    {
        var fonts = doc.D(doc.Get(res, "Font")); if (fonts == null) return null;
        object fr; if (!fonts.TryGetValue(name, out fr)) return null;
        object key = fr is PdfRef ? (object)((PdfRef)fr).Num : fr;
        PdfFont f; if (fontCache.TryGetValue(key, out f)) return f;
        var fd = doc.D(fr); if (fd == null) return null;
        try { f = new PdfFont(doc, fd); } catch { f = null; }
        fontCache[key] = f; return f;
    }

    void Run(byte[] content, PdfDict res, GS gs, int depth)
    {
        if (depth > 8) return;
        var lx = new PdfLexer(content); var ops = new List<object>(); var stack = new Stack<GS>();
        double[] tm = { 1, 0, 0, 1, 0, 0 }, tlm = { 1, 0, 0, 1, 0, 0 };
        while (true)
        {
            object o; try { o = lx.Next(); } catch { break; }
            if (o == null) break;
            var kw = o as PdfKw;
            if (kw == null || kw.K == "null") { ops.Add(o); continue; }
            string k = kw.K;
            try
            {
                switch (k)
                {
                    case "q": stack.Push(gs.Clone()); break;
                    case "Q": if (stack.Count > 0) gs = stack.Pop(); break;
                    case "cm": if (ops.Count >= 6) gs.Ctm = Mul(Mat(ops), gs.Ctm); break;
                    case "BT": tm = new double[] { 1, 0, 0, 1, 0, 0 }; tlm = (double[])tm.Clone(); break;
                    case "Tf": if (ops.Count >= 2) { var nm = ops[ops.Count - 2] as PdfName; if (nm != null) gs.Font = GetFont(res, nm.N); gs.Fs = D(ops[ops.Count - 1]); } break;
                    case "Tc": gs.Tc = D(ops.LastOrDefault()); break;
                    case "Tw": gs.Tw = D(ops.LastOrDefault()); break;
                    case "Tz": gs.Th = D(ops.LastOrDefault()) / 100.0; break;
                    case "TL": gs.TL = D(ops.LastOrDefault()); break;
                    case "Ts": gs.Ts = D(ops.LastOrDefault()); break;
                    case "Td": if (ops.Count >= 2) { tlm = Mul(new[] { 1, 0, 0, 1, D(ops[ops.Count - 2]), D(ops[ops.Count - 1]) }, tlm); tm = (double[])tlm.Clone(); } break;
                    case "TD": if (ops.Count >= 2) { gs.TL = -D(ops[ops.Count - 1]); tlm = Mul(new[] { 1, 0, 0, 1, D(ops[ops.Count - 2]), D(ops[ops.Count - 1]) }, tlm); tm = (double[])tlm.Clone(); } break;
                    case "Tm": if (ops.Count >= 6) { tlm = Mat(ops); tm = (double[])tlm.Clone(); } break;
                    case "T*": tlm = Mul(new[] { 1, 0, 0, 1, 0, -gs.TL }, tlm); tm = (double[])tlm.Clone(); break;
                    case "Tj": if (ops.Count >= 1 && ops[ops.Count - 1] is PdfStr) Show(new List<object> { ops[ops.Count - 1] }, gs, ref tm); break;
                    case "'": tlm = Mul(new[] { 1, 0, 0, 1, 0, -gs.TL }, tlm); tm = (double[])tlm.Clone(); if (ops.Count >= 1) Show(new List<object> { ops[ops.Count - 1] }, gs, ref tm); break;
                    case "\"": if (ops.Count >= 3) { gs.Tw = D(ops[ops.Count - 3]); gs.Tc = D(ops[ops.Count - 2]); } tlm = Mul(new[] { 1, 0, 0, 1, 0, -gs.TL }, tlm); tm = (double[])tlm.Clone(); if (ops.Count >= 1) Show(new List<object> { ops[ops.Count - 1] }, gs, ref tm); break;
                    case "TJ": if (ops.Count >= 1 && ops[ops.Count - 1] is List<object>) Show((List<object>)ops[ops.Count - 1], gs, ref tm); break;
                    case "Do":
                        {
                            var nm = ops.LastOrDefault() as PdfName; if (nm == null) break;
                            var xo = doc.D(doc.Get(res, "XObject")); if (xo == null || !xo.ContainsKey(nm.N)) break;
                            var st = doc.R(xo[nm.N]) as PdfStream; if (st == null || PdfDoc.NameOf(st.Dict, "Subtype") != "Form") break;
                            var g2 = gs.Clone(); var mx = doc.Get(st.Dict, "Matrix") as List<object>;
                            if (mx != null && mx.Count == 6) g2.Ctm = Mul(Mat(mx.Select(x => doc.R(x)).ToList()), g2.Ctm);
                            var r2 = doc.D(doc.Get(st.Dict, "Resources")) ?? res;
                            Run(doc.Decode(st), r2, g2, depth + 1);
                        }
                        break;
                    case "ID": lx.SkipInlineImage(); break;
                }
            }
            catch { }
            ops.Clear();
        }
    }
    static double D(object o) { return o is double ? (double)o : 0; }
    static double[] Mat(List<object> ops) { int n = ops.Count; return new[] { D(ops[n - 6]), D(ops[n - 5]), D(ops[n - 4]), D(ops[n - 3]), D(ops[n - 2]), D(ops[n - 1]) }; }

    void Show(List<object> arr, GS gs, ref double[] tm)
    {
        if (gs.Font == null) return;
        var sb = new StringBuilder(); double sx = 0, sy = 0, size = 0; bool started = false; double lastX = 0, lastY = 0;
        foreach (var it in arr)
        {
            if (it is double)
            {
                double adj = (double)it; double tx = -adj / 1000.0 * gs.Fs * gs.Th;
                tm = Mul(new[] { 1, 0, 0, 1, tx, 0 }, tm);
                if (adj < -300 && sb.Length > 0 && sb[sb.Length - 1] != ' ') sb.Append(' ');
                continue;
            }
            var ps = it as PdfStr; if (ps == null) continue;
            foreach (var g in gs.Font.Glyphs(ps.B))
            {
                var trm = Mul(new[] { gs.Fs * gs.Th, 0, 0, gs.Fs, 0, gs.Ts }, Mul(tm, gs.Ctm));
                if (!started)
                {
                    started = true; ToPage(trm[4], trm[5], out sx, out sy);
                    size = Math.Sqrt(trm[2] * trm[2] + trm[3] * trm[3]);
                }
                sb.Append(g.Item2);
                double tx = ((g.Item3 / 1000.0) * gs.Fs + gs.Tc + (g.Item4 ? gs.Tw : 0)) * gs.Th;
                tm = Mul(new[] { 1, 0, 0, 1, tx, 0 }, tm);
                var t2 = Mul(tm, gs.Ctm); ToPage(t2[4], t2[5], out lastX, out lastY);
            }
        }
        string text = sb.ToString();
        if (!started || text.Trim().Length == 0) return;
        runs.Add(new TextRun { X = sx, Y = sy, X1 = Math.Max(lastX, sx), Size = Math.Max(size, 0.1), Text = text });
    }
}
