# Built-in PDF writer, so PDFs are made without Word, a web browser or any
# other program.
# - Word documents: used when Microsoft Word is not installed. It reads the
#   .docx that Autodoc writes (paragraphs, headings, tables, pictures, footer)
#   and lays the pages out itself; the table of contents gets its page numbers
#   and the headings become PDF bookmarks.
# - SVG maps: drawn as vectors on one page the size of the map. Links between
#   the maps point to the PDF copies of the other maps.
# Text is drawn with the standard PDF fonts Helvetica / Helvetica-Bold, which
# every PDF reader has.

$script:AdPdfNativeSource = @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace AutodocPdf
{
    public class Border
    {
        public double W; public string Color; public double Space;
        public Border(double w, string c, double s) { W = w; Color = c; Space = s; }
    }

    public class RStyle
    {
        public bool Bold; public double Size = 11; public string Color = "000000";
        public RStyle Clone() { RStyle r = new RStyle(); r.Bold = Bold; r.Size = Size; r.Color = Color; return r; }
        public bool Same(RStyle o) { return o != null && o.Bold == Bold && o.Size == Size && o.Color == Color; }
    }

    public class PdfImage
    {
        public int Id; public int SMaskId; public int W; public int H;
        public byte[] Data; public string Filter; public string ColorSpace; public byte[] Alpha;
        public string Key;
        public string Name { get { return Key ?? ("Im" + Id.ToString(CultureInfo.InvariantCulture)); } }
    }

    public class PdfForm { public int Id; public string Key; public Page P; }

    public class Atom
    {
        public int Kind;          // 0 text, 1 space, 2 image, 3 PAGE, 4 NUMPAGES, 5 line break
        public string Text; public RStyle St; public PdfImage Img; public double IW, IH; public PdfForm Form;
    }

    public abstract class Block { }
    public class PageBreakBlock : Block { }

    public class Para : Block
    {
        public List<Atom> Atoms = new List<Atom>();
        public string Jc = "left"; public double Before, After; public double LineVal = 240; public string LineRule = "auto";
        public double IndLeft, IndFirst, IndRight; public Border Bottom; public bool KeepNext; public int Outline = -1;
        public RStyle Mark = new RStyle(); public int HeadingIndex = -1;
        public bool IsTocField; public string TocPage; public int TocTarget = -1;
    }

    public class Cell
    {
        public int Span = 1; public double W; public string Fill;
        public Border[] B = new Border[4];                         // top, left, bottom, right (null = not set)
        public double[] Mar = new double[] { double.NaN, double.NaN, double.NaN, double.NaN };
        public string VAlign = "top"; public List<Block> Content = new List<Block>();
    }

    public class Row { public bool Header; public double MinH; public bool Exact; public List<Cell> Cells = new List<Cell>(); }

    public class Table : Block
    {
        public List<double> Grid = new List<double>();
        public Border[] B = new Border[6];                         // top, left, bottom, right, insideH, insideV
        public double[] Mar = new double[] { 0, 5.4, 0, 5.4 };     // top, left, bottom, right
        public List<Row> Rows = new List<Row>();
    }

    public class Op
    {
        public int Kind;          // 0 text, 1 filled rect, 2 line, 3 image, 4 missing image box
        public double X, Y, W, H; public string Text; public bool Bold; public double Size; public string Color; public PdfImage Img; public PdfForm Form;
    }

    public class LinkAnn { public double X, Y, W, H; public int Target = -1; public string File; public string Uri; }
    public class Page
    {
        public List<Op> Ops = new List<Op>(); public List<LinkAnn> Links = new List<LinkAnn>();
        public string Raw; public double W, H;                     // Raw: ready content stream (SVG maps), W/H: own page size
        public Dictionary<string, string> GStates = new Dictionary<string, string>();
    }
    public class Heading { public string Text; public int Level; public int Page = -1; public double Y; }

    class Seg { public double X; public string Text; public RStyle St; public PdfImage Img; public double IW, IH; public bool IsImg; public PdfForm Form; }
    class Line { public List<Seg> Segs = new List<Seg>(); public double W; public double H; public double Asc; public double Avail; public double X0; }

    class PP
    {
        public double Before, After, Line = 240; public string LineRule = "auto"; public string Jc = "left";
        public double IndLeft, IndFirst, IndRight; public Border Bottom; public bool KeepNext; public int Ilvl = -1; public int NumId = 0; public int Outline = -1;
        public RStyle R = new RStyle();
    }

    public static class DocxPdf
    {
        // a small one-colour PNG (fallback picture for an SVG in a Word document)
        public static byte[] PlainPng(int w, int h, byte r, byte g, byte b)
        {
            w = Math.Max(1, w); h = Math.Max(1, h);
            byte[] raw = new byte[(w * 3 + 1) * h];
            for (int y = 0; y < h; y++) { int o = y * (w * 3 + 1) + 1; for (int x = 0; x < w; x++) { raw[o + 3 * x] = r; raw[o + 3 * x + 1] = g; raw[o + 3 * x + 2] = b; } }
            uint[] table = new uint[256];
            for (uint n = 0; n < 256; n++) { uint c = n; for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1; table[n] = c; }
            using (MemoryStream m = new MemoryStream())
            {
                m.Write(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }, 0, 8);
                byte[] ihdr = new byte[] { (byte)(w >> 24), (byte)(w >> 16), (byte)(w >> 8), (byte)w, (byte)(h >> 24), (byte)(h >> 16), (byte)(h >> 8), (byte)h, 8, 2, 0, 0, 0 };
                Chunk(m, "IHDR", ihdr, table);
                Chunk(m, "IDAT", Writer.Zlib(raw), table);
                Chunk(m, "IEND", new byte[0], table);
                return m.ToArray();
            }
        }
        static void Chunk(MemoryStream m, string type, byte[] data, uint[] table)
        {
            byte[] t = Encoding.ASCII.GetBytes(type);
            int len = data.Length;
            m.Write(new byte[] { (byte)(len >> 24), (byte)(len >> 16), (byte)(len >> 8), (byte)len }, 0, 4);
            m.Write(t, 0, 4); m.Write(data, 0, data.Length);
            uint crc = 0xFFFFFFFFu;
            foreach (byte x in t) crc = table[(crc ^ x) & 0xFF] ^ (crc >> 8);
            foreach (byte x in data) crc = table[(crc ^ x) & 0xFF] ^ (crc >> 8);
            crc ^= 0xFFFFFFFFu;
            m.Write(new byte[] { (byte)(crc >> 24), (byte)(crc >> 16), (byte)(crc >> 8), (byte)crc }, 0, 4);
        }

        public static int ConvertSvg(string svgPath, string pdfPath, string title)
        {
            return SvgPdf.Convert(svgPath, pdfPath, title);
        }

        public static int Convert(string docxPath, string pdfPath, string title)
        {
            Converter c = new Converter();
            return c.Run(docxPath, pdfPath, title);
        }
    }

    class Converter
    {
        // Helvetica / Helvetica-Bold advance widths for WinAnsi codes 32..255 (1/1000 em)
        internal static readonly int[] WR = new int[] { 278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,334,260,334,584,500,556,500,222,556,333,1000,556,556,333,1000,667,333,1000,500,611,500,500,222,222,333,333,350,556,1000,333,1000,500,333,944,500,500,667,278,333,556,556,556,556,260,556,333,737,370,556,584,333,737,552,400,549,333,333,333,576,537,333,333,333,365,556,834,834,834,611,667,667,667,667,667,667,1000,722,667,667,667,667,278,278,278,278,722,722,778,778,778,778,778,584,778,722,722,722,722,667,667,611,556,556,556,556,556,556,889,500,556,556,556,556,278,278,278,278,556,556,556,556,556,556,556,549,611,556,556,556,556,500,556,500 };
        internal static readonly int[] WB = new int[] { 278,333,474,556,556,889,722,238,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,333,333,584,584,584,611,975,722,722,722,722,667,611,778,722,278,556,722,611,833,722,778,667,778,722,667,611,722,667,944,667,667,611,333,278,333,584,556,333,556,611,556,611,556,333,611,611,278,278,556,278,889,611,611,611,611,389,556,333,611,556,778,556,556,500,389,280,389,584,500,556,500,278,556,500,1000,556,556,333,1000,667,333,1000,500,611,500,500,278,278,500,500,350,556,1000,333,1000,556,333,944,500,500,667,278,333,556,556,556,556,280,556,333,737,370,556,584,333,737,552,400,549,333,333,333,576,556,333,333,333,365,556,834,834,834,611,722,722,722,722,722,722,1000,722,667,667,667,667,278,278,278,278,722,722,778,778,778,778,778,584,778,722,722,722,722,667,667,611,556,556,556,556,556,556,889,556,556,556,556,556,278,278,278,278,611,611,611,611,611,611,611,549,611,611,611,611,611,556,611,556 };

        ZipArchive zip;
        Dictionary<string, XmlElement> styles = new Dictionary<string, XmlElement>();
        string defaultParaStyle = "Normal";
        XmlElement defPPr, defRPr;
        Dictionary<int, int> numToAbs = new Dictionary<int, int>();
        Dictionary<int, Dictionary<int, string[]>> absLevels = new Dictionary<int, Dictionary<int, string[]>>();
        Dictionary<int, int[]> counters = new Dictionary<int, int[]>();
        Dictionary<string, string> rels = new Dictionary<string, string>();
        Dictionary<string, PdfImage> imgCache = new Dictionary<string, PdfImage>();
        List<PdfImage> images = new List<PdfImage>();
        List<PdfForm> forms = new List<PdfForm>();
        Dictionary<string, PdfForm> formCache = new Dictionary<string, PdfForm>();
        List<Heading> headings = new List<Heading>();

        double PW = 595.3, PH = 841.9, ML = 70.85, MR = 70.85, MT = 70.85, MB = 70.85, FootDist = 35.4;
        bool titlePg;
        List<Block> body = new List<Block>();
        List<Block> footer;
        double footerH;

        List<Page> pages; Page pg; double y; double bottom; bool rowOnPage;
        int pageNo = 99, numPages = 99;
        double tocNumW;

        // ---------------------------------------------------------------- helpers
        static string A(XmlElement e, string name)
        {
            if (e == null) return null;
            foreach (XmlAttribute a in e.Attributes) if (a.LocalName == name) return a.Value;
            return null;
        }
        static XmlElement C(XmlElement e, string name)
        {
            if (e == null) return null;
            foreach (XmlNode n in e.ChildNodes) { XmlElement x = n as XmlElement; if (x != null && x.LocalName == name) return x; }
            return null;
        }
        static List<XmlElement> Kids(XmlElement e)
        {
            List<XmlElement> l = new List<XmlElement>();
            if (e == null) return l;
            foreach (XmlNode n in e.ChildNodes) { XmlElement x = n as XmlElement; if (x != null) l.Add(x); }
            return l;
        }
        static XmlElement Find(XmlElement e, string name)
        {
            if (e == null) return null;
            foreach (XmlNode n in e.ChildNodes)
            {
                XmlElement x = n as XmlElement; if (x == null) continue;
                if (x.LocalName == name) return x;
                XmlElement f = Find(x, name); if (f != null) return f;
            }
            return null;
        }
        static double Num(string s, double def)
        {
            double v;
            if (s != null && double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return v;
            return def;
        }
        static bool OnOff(XmlElement e)
        {
            if (e == null) return false;
            string v = A(e, "val");
            return v == null || !(v == "0" || v == "false" || v == "off");
        }
        static string Col(string c) { if (string.IsNullOrEmpty(c) || c == "auto" || c.Length != 6) return "000000"; return c; }
        static Border ParseBorder(XmlElement e)
        {
            if (e == null) return null;
            string v = A(e, "val");
            if (v == null || v == "nil" || v == "none") return new Border(0, null, 0);
            double w = Num(A(e, "sz"), 4) / 8.0; if (w < 0.25) w = 0.25;
            return new Border(w, Col(A(e, "color")), Num(A(e, "space"), 0));
        }
        static string F(double v) { return Math.Round(v, 3).ToString("0.###", CultureInfo.InvariantCulture); }

        // ---------------------------------------------------------------- text encoding and metrics
        static int Enc(char c)
        {
            if (c >= 32 && c < 127) return c;
            if (c >= 0xA0 && c <= 0xFF) return c;
            switch ((int)c)
            {
                case 0x20AC: return 0x80; case 0x201A: return 0x82; case 0x0192: return 0x83; case 0x201E: return 0x84;
                case 0x2026: return 0x85; case 0x2020: return 0x86; case 0x2021: return 0x87; case 0x02C6: return 0x88;
                case 0x2030: return 0x89; case 0x0160: return 0x8A; case 0x2039: return 0x8B; case 0x0152: return 0x8C;
                case 0x017D: return 0x8E; case 0x2018: return 0x91; case 0x2019: return 0x92; case 0x201C: return 0x93;
                case 0x201D: return 0x94; case 0x2022: return 0x95; case 0x2013: return 0x96; case 0x2014: return 0x97;
                case 0x02DC: return 0x98; case 0x2122: return 0x99; case 0x0161: return 0x9A; case 0x203A: return 0x9B;
                case 0x0153: return 0x9C; case 0x017E: return 0x9E; case 0x0178: return 0x9F;
            }
            return -1;
        }
        internal static string Norm(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder b = new StringBuilder(s.Length);
            foreach (char c in s)
            {
                if (Enc(c) >= 0) { b.Append(c); continue; }
                switch ((int)c)
                {
                    case 0x09: b.Append(' '); break;
                    case 0x2192: b.Append("->"); break;
                    case 0x2190: b.Append("<-"); break;
                    case 0x2194: b.Append("<->"); break;
                    case 0x21D2: b.Append("=>"); break;
                    case 0x2264: b.Append("<="); break;
                    case 0x2265: b.Append(">="); break;
                    case 0x2260: b.Append("!="); break;
                    case 0x2212: case 0x2010: case 0x2011: b.Append('-'); break;
                    case 0x2713: case 0x2714: b.Append('v'); break;
                    case 0x2717: case 0x2718: case 0x2715: b.Append('x'); break;
                    case 0x2009: case 0x200A: case 0x202F: case 0x2002: case 0x2003: b.Append(' '); break;
                    case 0x200B: case 0x200C: case 0x200D: case 0xFEFF: case 0xFE0F: break;
                    case 0x25CF: case 0x25AA: case 0x25A0: b.Append((char)0x2022); break;
                    case 0x2032: b.Append('\''); break;
                    case 0x2033: b.Append('"'); break;
                    default:
                        if (c < 32) break;
                        if (char.IsSurrogate(c)) { if (char.IsHighSurrogate(c)) b.Append('?'); break; }
                        string d = c.ToString().Normalize(NormalizationForm.FormD);
                        if (d.Length > 0 && Enc(d[0]) >= 0) b.Append(d[0]); else b.Append('?');
                        break;
                }
            }
            return b.ToString();
        }
        static double TextW(string s, bool bold, double size)
        {
            int[] t = bold ? WB : WR; double w = 0;
            foreach (char c in s) { int k = Enc(c); if (k >= 32 && k <= 255) w += t[k - 32]; }
            return w * size * HScale / 1000.0;
        }
        // Text is drawn slightly condensed so lines break close to where Word breaks Calibri
        public const double HScale = 0.92;

        // ---------------------------------------------------------------- reading the package
        XmlDocument Part(string name)
        {
            ZipArchiveEntry e = zip.GetEntry(name);
            if (e == null) return null;
            XmlDocument d = new XmlDocument();
            d.PreserveWhitespace = true;
            d.XmlResolver = null;
            using (Stream s = e.Open()) { d.Load(s); }
            return d;
        }
        byte[] Bytes(string name)
        {
            ZipArchiveEntry e = zip.GetEntry(name);
            if (e == null) return null;
            using (Stream s = e.Open()) using (MemoryStream m = new MemoryStream()) { s.CopyTo(m); return m.ToArray(); }
        }
        static string PartPath(string target)
        {
            if (target.StartsWith("/")) return target.Substring(1);
            string p = "word/" + target;
            while (p.Contains("/../")) { int i = p.IndexOf("/../"); int j = p.LastIndexOf('/', i - 1); p = (j < 0 ? "" : p.Substring(0, j + 1)) + p.Substring(i + 4); }
            return p;
        }

        void LoadStyles()
        {
            XmlDocument d = Part("word/styles.xml");
            if (d == null) return;
            XmlElement root = d.DocumentElement;
            XmlElement dd = C(root, "docDefaults");
            defPPr = C(C(dd, "pPrDefault"), "pPr");
            defRPr = C(C(dd, "rPrDefault"), "rPr");
            foreach (XmlElement s in Kids(root))
            {
                if (s.LocalName != "style") continue;
                string id = A(s, "styleId"); if (id == null) continue;
                styles[id] = s;
                if (A(s, "type") == "paragraph" && (A(s, "default") == "1" || A(s, "default") == "true")) defaultParaStyle = id;
            }
        }

        void LoadNumbering()
        {
            XmlDocument d = Part("word/numbering.xml");
            if (d == null) return;
            foreach (XmlElement e in Kids(d.DocumentElement))
            {
                if (e.LocalName == "abstractNum")
                {
                    int aid = (int)Num(A(e, "abstractNumId"), 0);
                    Dictionary<int, string[]> lv = new Dictionary<int, string[]>();
                    foreach (XmlElement l in Kids(e))
                    {
                        if (l.LocalName != "lvl") continue;
                        int il = (int)Num(A(l, "ilvl"), 0);
                        string fmt = A(C(l, "numFmt"), "val") ?? "decimal";
                        string txt = A(C(l, "lvlText"), "val") ?? "";
                        string suff = A(C(l, "suff"), "val") ?? "tab";
                        string start = A(C(l, "start"), "val") ?? "1";
                        lv[il] = new string[] { fmt, txt, suff, start };
                    }
                    absLevels[aid] = lv;
                }
                else if (e.LocalName == "num")
                {
                    numToAbs[(int)Num(A(e, "numId"), 0)] = (int)Num(A(C(e, "abstractNumId"), "val"), 0);
                }
            }
        }

        void LoadRels()
        {
            XmlDocument d = Part("word/_rels/document.xml.rels");
            if (d == null) return;
            foreach (XmlElement r in Kids(d.DocumentElement))
            {
                string id = A(r, "Id"), t = A(r, "Target");
                if (id != null && t != null && A(r, "TargetMode") != "External") rels[id] = PartPath(t);
            }
        }

        // ---------------------------------------------------------------- properties
        static void ApplyR(RStyle r, XmlElement rPr)
        {
            if (rPr == null) return;
            foreach (XmlElement e in Kids(rPr))
            {
                switch (e.LocalName)
                {
                    case "b": r.Bold = OnOff(e); break;
                    case "sz": r.Size = Num(A(e, "val"), r.Size * 2) / 2.0; break;
                    case "color": r.Color = Col(A(e, "val")); break;
                }
            }
        }
        static void ApplyP(PP p, XmlElement pPr)
        {
            if (pPr == null) return;
            foreach (XmlElement e in Kids(pPr))
            {
                switch (e.LocalName)
                {
                    case "spacing":
                        p.Before = Num(A(e, "before"), p.Before * 20) / 20.0;
                        p.After = Num(A(e, "after"), p.After * 20) / 20.0;
                        p.Line = Num(A(e, "line"), p.Line);
                        if (A(e, "lineRule") != null) p.LineRule = A(e, "lineRule");
                        break;
                    case "jc":
                        string j = A(e, "val") ?? "left";
                        p.Jc = (j == "center") ? "center" : (j == "right" || j == "end") ? "right" : "left";
                        break;
                    case "ind":
                        p.IndLeft = Num(A(e, "left") ?? A(e, "start"), p.IndLeft * 20) / 20.0;
                        p.IndRight = Num(A(e, "right") ?? A(e, "end"), p.IndRight * 20) / 20.0;
                        if (A(e, "hanging") != null) p.IndFirst = -Num(A(e, "hanging"), 0) / 20.0;
                        else if (A(e, "firstLine") != null) p.IndFirst = Num(A(e, "firstLine"), 0) / 20.0;
                        break;
                    case "pBdr":
                        XmlElement bb = C(e, "bottom");
                        if (bb != null) { Border b = ParseBorder(bb); p.Bottom = (b != null && b.W > 0) ? b : null; }
                        break;
                    case "keepNext": p.KeepNext = OnOff(e); break;
                    case "outlineLvl": p.Outline = (int)Num(A(e, "val"), -1); break;
                    case "numPr":
                        XmlElement il = C(e, "ilvl"), ni = C(e, "numId");
                        if (il != null) p.Ilvl = (int)Num(A(il, "val"), 0);
                        if (ni != null) p.NumId = (int)Num(A(ni, "val"), 0);
                        if (p.Ilvl < 0 && p.NumId > 0) p.Ilvl = 0;
                        break;
                }
            }
        }
        void ApplyStyle(PP p, string id, int depth)
        {
            XmlElement s; if (id == null || depth > 12 || !styles.TryGetValue(id, out s)) return;
            string basedOn = A(C(s, "basedOn"), "val");
            if (basedOn != null) ApplyStyle(p, basedOn, depth + 1);
            ApplyP(p, C(s, "pPr"));
            ApplyR(p.R, C(s, "rPr"));
        }
        PP ResolvePara(XmlElement pPr)
        {
            PP p = new PP();
            ApplyP(p, defPPr); ApplyR(p.R, defRPr);
            string sid = A(C(pPr, "pStyle"), "val") ?? defaultParaStyle;
            ApplyStyle(p, sid, 0);
            ApplyP(p, pPr);
            return p;
        }
        void ApplyCharStyle(RStyle r, string id, int depth)
        {
            XmlElement s; if (id == null || depth > 12 || !styles.TryGetValue(id, out s)) return;
            string basedOn = A(C(s, "basedOn"), "val");
            if (basedOn != null) ApplyCharStyle(r, basedOn, depth + 1);
            ApplyR(r, C(s, "rPr"));
        }

        string NumberText(PP p)
        {
            if (p.NumId <= 0 || p.Ilvl < 0) return null;
            int aid; if (!numToAbs.TryGetValue(p.NumId, out aid)) return null;
            Dictionary<int, string[]> lv; if (!absLevels.TryGetValue(aid, out lv)) return null;
            string[] me; if (!lv.TryGetValue(p.Ilvl, out me)) return null;
            int[] cnt; if (!counters.TryGetValue(p.NumId, out cnt)) { cnt = new int[9]; counters[p.NumId] = cnt; }
            int lvl = Math.Min(p.Ilvl, 8);
            if (cnt[lvl] == 0) cnt[lvl] = (int)Num(me[3], 1); else cnt[lvl]++;
            for (int k = lvl + 1; k < 9; k++) cnt[k] = 0;
            if (me[0] == "none") return null;
            string t = me[1];
            for (int k = 0; k < 9; k++)
            {
                string key = "%" + (k + 1).ToString(CultureInfo.InvariantCulture);
                if (!t.Contains(key)) continue;
                string[] o; int start = (lv.TryGetValue(k, out o)) ? (int)Num(o[3], 1) : 1;
                int v = cnt[k] == 0 ? start : cnt[k];
                string fmt = (o != null) ? o[0] : "decimal";
                string sv = v.ToString(CultureInfo.InvariantCulture);
                if (fmt == "lowerLetter") sv = ((char)('a' + (v - 1) % 26)).ToString();
                else if (fmt == "upperLetter") sv = ((char)('A' + (v - 1) % 26)).ToString();
                else if (fmt == "bullet") sv = "";
                t = t.Replace(key, sv);
            }
            if (me[0] == "bullet") t = "\u2022";
            return t + (me[2] == "nothing" ? "" : me[2] == "space" ? " " : "  ");
        }

        // ---------------------------------------------------------------- images
        PdfImage LoadImage(string rid)
        {
            PdfImage im;
            if (imgCache.TryGetValue(rid, out im)) return im;
            im = null;
            try
            {
                string path; byte[] b = null;
                if (rels.TryGetValue(rid, out path)) b = Bytes(path);
                if (b != null && b.Length > 8)
                {
                    if (b[0] == 0x89 && b[1] == 0x50 && b[2] == 0x4E && b[3] == 0x47) im = Png.Decode(b);
                    else if (b[0] == 0xFF && b[1] == 0xD8) im = Jpeg(b);
                }
            }
            catch { im = null; }
            if (im != null) images.Add(im);
            imgCache[rid] = im;
            return im;
        }
        // an SVG picture (Word's svgBlip) drawn as vectors through a form XObject
        PdfForm LoadSvgForm(string rid)
        {
            PdfForm f;
            if (formCache.TryGetValue(rid, out f)) return f;
            f = null;
            try
            {
                string path; byte[] b = null;
                if (rels.TryGetValue(rid, out path)) b = Bytes(path);
                if (b != null && b.Length > 20)
                {
                    string text = Encoding.UTF8.GetString(b);
                    Page pgf = SvgPdf.Render(text, images);
                    f = new PdfForm(); f.P = pgf; f.Key = "Fm" + (forms.Count + 1).ToString(CultureInfo.InvariantCulture);
                    forms.Add(f);
                }
            }
            catch { f = null; }
            formCache[rid] = f;
            return f;
        }

        static PdfImage Jpeg(byte[] b)
        {
            int i = 2;
            while (i + 9 < b.Length)
            {
                if (b[i] != 0xFF) { i++; continue; }
                int m = b[i + 1];
                if (m == 0xD8 || m == 0x01 || (m >= 0xD0 && m <= 0xD7)) { i += 2; continue; }
                int len = (b[i + 2] << 8) | b[i + 3];
                if ((m >= 0xC0 && m <= 0xC3) || (m >= 0xC5 && m <= 0xC7) || (m >= 0xC9 && m <= 0xCB) || (m >= 0xCD && m <= 0xCF))
                {
                    PdfImage im = new PdfImage();
                    im.H = (b[i + 5] << 8) | b[i + 6]; im.W = (b[i + 7] << 8) | b[i + 8];
                    int comp = b[i + 9];
                    im.ColorSpace = comp == 1 ? "/DeviceGray" : comp == 4 ? "/DeviceCMYK" : "/DeviceRGB";
                    im.Filter = "/DCTDecode"; im.Data = b;
                    return im;
                }
                i += 2 + len;
            }
            return null;
        }

        // ---------------------------------------------------------------- parsing the body
        void ParseBlocks(XmlElement container, List<Block> outList, bool inBody)
        {
            foreach (XmlElement e in Kids(container))
            {
                switch (e.LocalName)
                {
                    case "p": ParsePara(e, outList, inBody); break;
                    case "tbl": outList.Add(ParseTable(e)); break;
                    case "sdt": ParseBlocks(C(e, "sdtContent"), outList, inBody); break;
                    case "customXml": ParseBlocks(e, outList, inBody); break;
                }
            }
        }

        Para NewPara(PP pp)
        {
            Para p = new Para();
            p.Jc = pp.Jc; p.Before = pp.Before; p.After = pp.After; p.LineVal = pp.Line; p.LineRule = pp.LineRule;
            p.IndLeft = pp.IndLeft; p.IndFirst = pp.IndFirst; p.IndRight = pp.IndRight; p.Bottom = pp.Bottom;
            p.KeepNext = pp.KeepNext; p.Outline = pp.Outline; p.Mark = pp.R.Clone();
            return p;
        }

        static void AddText(Para p, string s, RStyle st)
        {
            s = Norm(s);
            int i = 0;
            while (i < s.Length)
            {
                bool sp = s[i] == ' ';
                int j = i;
                while (j < s.Length && ((s[j] == ' ') == sp)) j++;
                Atom a = new Atom(); a.Kind = sp ? 1 : 0; a.Text = s.Substring(i, j - i); a.St = st;
                p.Atoms.Add(a);
                i = j;
            }
        }

        void CollectRuns(XmlElement e, List<XmlElement> runs)
        {
            foreach (XmlElement k in Kids(e))
            {
                if (k.LocalName == "r") runs.Add(k);
                else if (k.LocalName == "hyperlink" || k.LocalName == "smartTag" || k.LocalName == "ins" || k.LocalName == "customXml" || k.LocalName == "fldSimple") CollectRuns(k, runs);
                else if (k.LocalName == "sdt") CollectRuns(C(k, "sdtContent"), runs);
            }
        }

        void ParsePara(XmlElement pe, List<Block> outList, bool inBody)
        {
            XmlElement pPr = C(pe, "pPr");
            PP pp = ResolvePara(pPr);
            Para cur = NewPara(pp);
            bool hadBreak = false;
            string num = NumberText(pp);
            if (num != null) AddText(cur, num, pp.R.Clone());

            int depth = 0; int fstate = 0; StringBuilder instr = new StringBuilder(); string fkind = null; bool isToc = false;
            List<XmlElement> runs = new List<XmlElement>();
            CollectRuns(pe, runs);
            foreach (XmlElement r in runs)
            {
                RStyle rs = pp.R.Clone();
                XmlElement rPr = C(r, "rPr");
                ApplyCharStyle(rs, A(C(rPr, "rStyle"), "val"), 0);
                ApplyR(rs, rPr);
                foreach (XmlElement c in Kids(r))
                {
                    switch (c.LocalName)
                    {
                        case "fldChar":
                            string ft = A(c, "fldCharType");
                            if (ft == "begin") { depth++; if (depth == 1) { fstate = 1; instr.Length = 0; fkind = null; } }
                            else if (ft == "separate") { if (depth == 1) { fstate = 2; fkind = FieldKind(instr.ToString()); if (fkind == "TOC") isToc = true; } }
                            else if (ft == "end")
                            {
                                if (depth == 1)
                                {
                                    if (fkind == null) fkind = FieldKind(instr.ToString());
                                    if (fkind == "PAGE" || fkind == "NUMPAGES") { Atom a = new Atom(); a.Kind = fkind == "PAGE" ? 3 : 4; a.St = rs; cur.Atoms.Add(a); }
                                    if (fkind == "TOC") isToc = true;
                                    fstate = 0; fkind = null;
                                }
                                if (depth > 0) depth--;
                            }
                            break;
                        case "instrText":
                            if (fstate == 1 && depth == 1) instr.Append(c.InnerText);
                            break;
                        case "t":
                            if (fstate == 1) break;
                            if (fstate == 2 && (fkind == "PAGE" || fkind == "NUMPAGES" || fkind == "TOC")) break;
                            AddText(cur, c.InnerText, rs);
                            break;
                        case "tab": case "ptab":
                            if (fstate == 0) AddText(cur, "    ", rs);
                            break;
                        case "noBreakHyphen":
                            if (fstate == 0) AddText(cur, "-", rs);
                            break;
                        case "br": case "cr":
                            if (fstate == 1) break;
                            string bt = A(c, "type");
                            if (bt == "page" || bt == "column")
                            {
                                if (inBody)
                                {
                                    if (cur.Atoms.Count > 0) { outList.Add(cur); Para np = NewPara(pp); np.Before = 0; cur = np; }
                                    outList.Add(new PageBreakBlock());
                                    hadBreak = true;
                                }
                            }
                            else { Atom a = new Atom(); a.Kind = 5; a.St = rs; cur.Atoms.Add(a); }
                            break;
                        case "drawing": case "pict":
                            if (fstate == 1) break;
                            XmlElement ext = Find(c, "extent"); XmlElement blip = Find(c, "blip");
                            if (ext != null)
                            {
                                Atom a = new Atom(); a.Kind = 2; a.St = rs;
                                a.IW = Num(A(ext, "cx"), 0) / 12700.0; a.IH = Num(A(ext, "cy"), 0) / 12700.0;
                                string rid = blip != null ? A(blip, "embed") : null;
                                XmlElement svgBlip = Find(c, "svgBlip");
                                string srid = svgBlip != null ? A(svgBlip, "embed") : null;
                                if (srid != null) a.Form = LoadSvgForm(srid);
                                if (a.Form == null) a.Img = rid != null ? LoadImage(rid) : null;
                                if (a.IW > 0 && a.IH > 0) cur.Atoms.Add(a);
                            }
                            break;
                    }
                }
            }
            if (isToc) { cur.IsTocField = true; cur.Atoms.Clear(); }
            if (inBody && !isToc && pp.Outline >= 0 && pp.Outline <= 2)
            {
                StringBuilder ht = new StringBuilder();
                foreach (Atom a in cur.Atoms) if (a.Kind == 0 || a.Kind == 1) ht.Append(a.Text);
                string h = ht.ToString().Trim();
                if (h.Length > 0)
                {
                    Heading hd = new Heading(); hd.Text = h; hd.Level = pp.Outline;
                    headings.Add(hd); cur.HeadingIndex = headings.Count - 1;
                }
            }
            if (cur.Atoms.Count > 0 || !hadBreak || cur.IsTocField) outList.Add(cur);
        }

        static string FieldKind(string instr)
        {
            string t = instr.Trim();
            int sp = t.IndexOf(' ');
            string k = (sp < 0 ? t : t.Substring(0, sp)).ToUpperInvariant();
            return k;
        }

        static void ApplyMar(double[] mar, XmlElement m)
        {
            if (m == null) return;
            foreach (XmlElement e in Kids(m))
            {
                double v = Num(A(e, "w"), double.NaN) / 20.0;
                if (double.IsNaN(v)) continue;
                switch (e.LocalName)
                {
                    case "top": mar[0] = v; break;
                    case "left": case "start": mar[1] = v; break;
                    case "bottom": mar[2] = v; break;
                    case "right": case "end": mar[3] = v; break;
                }
            }
        }

        Table ParseTable(XmlElement te)
        {
            Table t = new Table();
            XmlElement pr = C(te, "tblPr");
            XmlElement bd = C(pr, "tblBorders");
            if (bd != null)
            {
                foreach (XmlElement e in Kids(bd))
                {
                    int ix = -1;
                    switch (e.LocalName)
                    {
                        case "top": ix = 0; break; case "left": case "start": ix = 1; break;
                        case "bottom": ix = 2; break; case "right": case "end": ix = 3; break;
                        case "insideH": ix = 4; break; case "insideV": ix = 5; break;
                    }
                    if (ix >= 0) t.B[ix] = ParseBorder(e);
                }
            }
            ApplyMar(t.Mar, C(pr, "tblCellMar"));
            foreach (XmlElement g in Kids(C(te, "tblGrid"))) if (g.LocalName == "gridCol") t.Grid.Add(Num(A(g, "w"), 0) / 20.0);
            foreach (XmlElement tr in Kids(te))
            {
                if (tr.LocalName != "tr") continue;
                Row row = new Row();
                XmlElement trPr = C(tr, "trPr");
                if (trPr != null)
                {
                    row.Header = OnOff(C(trPr, "tblHeader"));
                    XmlElement h = C(trPr, "trHeight");
                    if (h != null) { row.MinH = Num(A(h, "val"), 0) / 20.0; row.Exact = A(h, "hRule") == "exact"; }
                }
                foreach (XmlElement tc in Kids(tr))
                {
                    if (tc.LocalName != "tc") continue;
                    Cell cell = new Cell();
                    XmlElement tcPr = C(tc, "tcPr");
                    if (tcPr != null)
                    {
                        cell.W = Num(A(C(tcPr, "tcW"), "w"), 0) / 20.0;
                        cell.Span = Math.Max(1, (int)Num(A(C(tcPr, "gridSpan"), "val"), 1));
                        string fill = A(C(tcPr, "shd"), "fill");
                        if (fill != null && fill != "auto" && fill.Length == 6) cell.Fill = fill;
                        XmlElement cb = C(tcPr, "tcBorders");
                        foreach (XmlElement e in Kids(cb))
                        {
                            int ix = -1;
                            switch (e.LocalName)
                            {
                                case "top": ix = 0; break; case "left": case "start": ix = 1; break;
                                case "bottom": ix = 2; break; case "right": case "end": ix = 3; break;
                            }
                            if (ix >= 0) cell.B[ix] = ParseBorder(e);
                        }
                        ApplyMar(cell.Mar, C(tcPr, "tcMar"));
                        string va = A(C(tcPr, "vAlign"), "val"); if (va != null) cell.VAlign = va;
                    }
                    ParseBlocks(tc, cell.Content, false);
                    row.Cells.Add(cell);
                }
                t.Rows.Add(row);
            }
            if (t.Grid.Count == 0 && t.Rows.Count > 0) foreach (Cell c in t.Rows[0].Cells) t.Grid.Add(c.W);
            return t;
        }

        // ---------------------------------------------------------------- line building
        double LineHeight(Para p, double size)
        {
            double nat = size * 1.15;
            if (p.LineRule == "exact") return p.LineVal / 20.0;
            if (p.LineRule == "atLeast") return Math.Max(nat, p.LineVal / 20.0);
            return nat * p.LineVal / 240.0;
        }

        class Word { public List<Atom> Parts = new List<Atom>(); public double W; }

        string FieldText(Atom a)
        {
            return (a.Kind == 3 ? pageNo : numPages).ToString(CultureInfo.InvariantCulture);
        }

        static double AtomW(Atom a, string text)
        {
            if (a.Kind == 2) return a.IW;
            return TextW(text, a.St.Bold, a.St.Size);
        }

        List<Line> BuildLines(Para p, double width, double reserveRight)
        {
            List<Line> lines = new List<Line>();
            // tokens: words (groups of non-space atoms), spaces, breaks
            List<object> toks = new List<object>();
            Word w = null;
            foreach (Atom a0 in p.Atoms)
            {
                Atom a = a0;
                if (a.Kind == 3 || a.Kind == 4) { a = new Atom(); a.Kind = 0; a.Text = FieldText(a0); a.St = a0.St; }
                if (a.Kind == 0 || a.Kind == 2)
                {
                    if (w == null) { w = new Word(); toks.Add(w); }
                    w.Parts.Add(a); w.W += AtomW(a, a.Text);
                }
                else { w = null; toks.Add(a); }
            }
            double availFirst = width - p.IndLeft - p.IndFirst - p.IndRight - reserveRight;
            double availRest = width - p.IndLeft - p.IndRight - reserveRight;
            Line ln = NewLine(lines, p, availFirst, p.IndLeft + p.IndFirst);
            bool hasWord = false;
            foreach (object o in toks)
            {
                Atom sa = o as Atom;
                if (sa != null)
                {
                    if (sa.Kind == 5) { FinishLine(ln, p); ln = NewLine(lines, p, availRest, p.IndLeft); hasWord = false; continue; }
                    // space
                    AddSeg(ln, sa.Text, sa.St);
                    continue;
                }
                Word wd = (Word)o;
                double trimmed = TrimmedWidth(ln);
                if (hasWord && ln.W + wd.W > ln.Avail + 0.01)
                {
                    FinishLine(ln, p); ln = NewLine(lines, p, availRest, p.IndLeft); hasWord = false;
                }
                if (!hasWord) DropLeadingSpaces(ln);
                if (wd.W > ln.Avail + 0.01 && !(wd.Parts.Count == 1 && wd.Parts[0].Kind == 2))
                {
                    // break a long word over several lines, character by character
                    foreach (Atom part in wd.Parts)
                    {
                        if (part.Kind == 2) { if (ln.W + part.IW > ln.Avail && hasWord) { FinishLine(ln, p); ln = NewLine(lines, p, availRest, p.IndLeft); } AddImg(ln, part); hasWord = true; continue; }
                        StringBuilder chunk = new StringBuilder();
                        foreach (char ch in part.Text)
                        {
                            double cw = TextW(ch.ToString(), part.St.Bold, part.St.Size);
                            if (ln.W + TextW(chunk.ToString(), part.St.Bold, part.St.Size) + cw > ln.Avail + 0.01 && (chunk.Length > 0 || hasWord))
                            {
                                if (chunk.Length > 0) AddSeg(ln, chunk.ToString(), part.St);
                                chunk.Length = 0;
                                FinishLine(ln, p); ln = NewLine(lines, p, availRest, p.IndLeft); hasWord = false;
                            }
                            chunk.Append(ch); hasWord = true;
                        }
                        if (chunk.Length > 0) AddSeg(ln, chunk.ToString(), part.St);
                    }
                    continue;
                }
                foreach (Atom part in wd.Parts) { if (part.Kind == 2) AddImg(ln, part); else AddSeg(ln, part.Text, part.St); }
                hasWord = true;
            }
            FinishLine(ln, p);
            return lines;
        }

        Line NewLine(List<Line> lines, Para p, double avail, double x0)
        {
            Line l = new Line(); l.Avail = Math.Max(10, avail); l.X0 = x0; lines.Add(l); return l;
        }
        static void AddSeg(Line ln, string text, RStyle st)
        {
            Seg last = ln.Segs.Count > 0 ? ln.Segs[ln.Segs.Count - 1] : null;
            if (last != null && !last.IsImg && last.St.Same(st)) last.Text += text;
            else { Seg s = new Seg(); s.X = ln.W; s.Text = text; s.St = st; ln.Segs.Add(s); }
            ln.W += TextW(text, st.Bold, st.Size);
        }
        static void AddImg(Line ln, Atom a)
        {
            Seg s = new Seg(); s.X = ln.W; s.IsImg = true; s.Img = a.Img; s.Form = a.Form; s.IW = a.IW; s.IH = a.IH; s.St = a.St;
            ln.Segs.Add(s); ln.W += a.IW;
        }
        static double TrimmedWidth(Line ln) { return ln.W; }
        static void DropLeadingSpaces(Line ln)
        {
            if (ln.Segs.Count == 0) return;
            bool allSpace = true;
            foreach (Seg s in ln.Segs) if (s.IsImg || s.Text.Trim(' ').Length > 0) { allSpace = false; break; }
            if (allSpace && ln.X0 >= 0 && ln.Segs.Count > 0 && ln.Segs[0].X > 0) { }
        }
        void FinishLine(Line ln, Para p)
        {
            // trim trailing spaces
            while (ln.Segs.Count > 0)
            {
                Seg s = ln.Segs[ln.Segs.Count - 1];
                if (s.IsImg) break;
                string t = s.Text.TrimEnd(' ');
                if (t.Length == 0 && ln.Segs.Count > 1) { ln.Segs.RemoveAt(ln.Segs.Count - 1); continue; }
                s.Text = t; break;
            }
            double w = 0;
            foreach (Seg s in ln.Segs) w = s.X + (s.IsImg ? s.IW : TextW(s.Text, s.St.Bold, s.St.Size));
            ln.W = w;
            double maxSize = 0, imgH = 0;
            foreach (Seg s in ln.Segs)
            {
                if (s.IsImg) imgH = Math.Max(imgH, s.IH);
                else if (s.Text.Length > 0 || ln.Segs.Count == 1) maxSize = Math.Max(maxSize, s.St.Size);
            }
            if (maxSize == 0 && imgH == 0) maxSize = p.Mark.Size;
            double h = maxSize > 0 ? LineHeight(p, maxSize) : 0;
            double asc = maxSize * 0.93 + (maxSize > 0 && p.LineRule == "exact" ? (h - maxSize * 1.15) / 2 : 0);
            if (imgH > 0)
            {
                double ih = imgH + (maxSize > 0 ? maxSize * 0.22 : 1);
                if (ih > h) h = ih;
                if (imgH > asc) asc = imgH;
            }
            ln.H = h; ln.Asc = asc;
        }

        // ---------------------------------------------------------------- measuring
        double ParaHeight(Para p, double width)
        {
            List<Line> lines = BuildLines(p, width, 0);
            double h = p.Before + p.After;
            foreach (Line l in lines) h += l.H;
            if (p.Bottom != null) h += p.Bottom.Space + p.Bottom.W;
            return h;
        }
        double BlocksHeight(List<Block> blocks, double width)
        {
            double h = 0;
            foreach (Block b in blocks)
            {
                Para p = b as Para; if (p != null) { h += ParaHeight(p, width); continue; }
                Table t = b as Table; if (t != null) { foreach (Row r in t.Rows) h += RowHeight(t, r, width); }
            }
            return h;
        }

        double[] GridFor(Table t, double width)
        {
            double sum = 0; foreach (double g in t.Grid) sum += g;
            double scale = (sum > width * 1.02 && sum > 0) ? width / sum : 1;
            double[] g2 = new double[t.Grid.Count];
            for (int i = 0; i < g2.Length; i++) g2[i] = t.Grid[i] * scale;
            return g2;
        }
        void CellGeom(Table t, Row r, double width, out double[] xs, out double[] ws)
        {
            double[] g = GridFor(t, width);
            xs = new double[r.Cells.Count]; ws = new double[r.Cells.Count];
            int col = 0; double x = 0;
            for (int i = 0; i < r.Cells.Count; i++)
            {
                Cell c = r.Cells[i]; double w = 0;
                for (int k = 0; k < c.Span; k++) { if (col + k < g.Length) w += g[col + k]; }
                if (w <= 0) w = c.W;
                for (int k = 0; k < col && k < g.Length; k++) { }
                xs[i] = x; ws[i] = w; x += w; col += c.Span;
            }
        }
        double M(Cell c, Table t, int i) { return double.IsNaN(c.Mar[i]) ? t.Mar[i] : c.Mar[i]; }
        double RowHeight(Table t, Row r, double width)
        {
            double[] xs, ws; CellGeom(t, r, width, out xs, out ws);
            double h = 0;
            for (int i = 0; i < r.Cells.Count; i++)
            {
                Cell c = r.Cells[i];
                double ch = BlocksHeight(c.Content, ws[i] - M(c, t, 1) - M(c, t, 3)) + M(c, t, 0) + M(c, t, 2);
                if (ch > h) h = ch;
            }
            if (r.Exact) return r.MinH;
            return Math.Max(h, r.MinH);
        }

        // ---------------------------------------------------------------- drawing
        void DrawLine(Page page, Line ln, Para p, double x, double top)
        {
            double off = 0;
            if (p.Jc == "center") off = (ln.Avail - ln.W) / 2;
            else if (p.Jc == "right") off = ln.Avail - ln.W;
            if (off < 0) off = 0;
            double baseY = top + ln.Asc;
            foreach (Seg s in ln.Segs)
            {
                double sx = x + ln.X0 + off + s.X;
                if (s.IsImg)
                {
                    Op o = new Op(); o.Kind = s.Form != null ? 5 : s.Img != null ? 3 : 4; o.Img = s.Img; o.Form = s.Form; o.X = sx; o.Y = baseY - s.IH; o.W = s.IW; o.H = s.IH; page.Ops.Add(o);
                }
                else if (s.Text.Trim(' ').Length > 0)
                {
                    string t = s.Text; double lead = 0;
                    int k = 0; while (k < t.Length && t[k] == ' ') k++;
                    if (k > 0) { lead = TextW(t.Substring(0, k), s.St.Bold, s.St.Size); t = t.Substring(k); }
                    Op o = new Op(); o.Kind = 0; o.X = sx + lead; o.Y = baseY; o.Text = t; o.Bold = s.St.Bold; o.Size = s.St.Size; o.Color = s.St.Color; page.Ops.Add(o);
                }
            }
        }
        static void Rect(Page page, double x, double y, double w, double h, string color)
        {
            Op o = new Op(); o.Kind = 1; o.X = x; o.Y = y; o.W = w; o.H = h; o.Color = color; page.Ops.Add(o);
        }
        static void HLine(Page page, double x1, double x2, double y, Border b)
        {
            if (b == null || b.W <= 0) return;
            Op o = new Op(); o.Kind = 2; o.X = x1; o.Y = y; o.W = x2 - x1; o.H = 0; o.Size = b.W; o.Color = b.Color; page.Ops.Add(o);
        }
        static void VLine(Page page, double x, double y1, double y2, Border b)
        {
            if (b == null || b.W <= 0) return;
            Op o = new Op(); o.Kind = 2; o.X = x; o.Y = y1; o.W = 0; o.H = y2 - y1; o.Size = b.W; o.Color = b.Color; page.Ops.Add(o);
        }

        // static (non-flowing) block drawing, used in table cells and the footer
        double DrawBlocks(Page page, List<Block> blocks, double x, double top, double width)
        {
            double yy = top;
            foreach (Block b in blocks)
            {
                Para p = b as Para;
                if (p != null)
                {
                    yy += p.Before;
                    foreach (Line l in BuildLines(p, width, 0)) { DrawLine(page, l, p, x, yy); yy += l.H; }
                    if (p.Bottom != null) { yy += p.Bottom.Space; HLine(page, x + p.IndLeft, x + width - p.IndRight, yy + p.Bottom.W / 2, p.Bottom); yy += p.Bottom.W; }
                    yy += p.After;
                    continue;
                }
                Table t = b as Table;
                if (t != null)
                {
                    for (int i = 0; i < t.Rows.Count; i++)
                    {
                        double rh = RowHeight(t, t.Rows[i], width);
                        DrawRow(page, t, t.Rows[i], x, yy, width, rh, i == 0, i == t.Rows.Count - 1);
                        yy += rh;
                    }
                }
            }
            return yy - top;
        }

        void DrawRow(Page page, Table t, Row r, double x, double top, double width, double rh, bool firstOnPage, bool last)
        {
            double[] xs, ws; CellGeom(t, r, width, out xs, out ws);
            for (int i = 0; i < r.Cells.Count; i++)
                if (r.Cells[i].Fill != null) Rect(page, x + xs[i], top, ws[i], rh, r.Cells[i].Fill);
            for (int i = 0; i < r.Cells.Count; i++)
            {
                Cell c = r.Cells[i];
                double ml = M(c, t, 1), mr = M(c, t, 3), mt = M(c, t, 0), mb = M(c, t, 2);
                double cw = ws[i] - ml - mr;
                double off = 0;
                if (c.VAlign == "center" || c.VAlign == "bottom")
                {
                    double ch = BlocksHeight(c.Content, cw);
                    double free = rh - mt - mb - ch;
                    if (free > 0) off = c.VAlign == "center" ? free / 2 : free;
                }
                DrawBlocks(page, c.Content, x + xs[i] + ml, top + mt + off, cw);
            }
            for (int i = 0; i < r.Cells.Count; i++)
            {
                Cell c = r.Cells[i];
                double cx = x + xs[i], cw = ws[i];
                Border bt = c.B[0] ?? (firstOnPage ? t.B[0] : t.B[4]);
                Border bb = c.B[2] ?? (last ? t.B[2] : t.B[4]);
                Border bl = c.B[1] ?? (i == 0 ? t.B[1] : t.B[5]);
                Border br = c.B[3] ?? (i == r.Cells.Count - 1 ? t.B[3] : t.B[5]);
                VLine(page, cx, top, top + rh, bl);
                VLine(page, cx + cw, top, top + rh, br);
                HLine(page, cx, cx + cw, top, bt);
                HLine(page, cx, cx + cw, top + rh, bb);
            }
        }

        // ---------------------------------------------------------------- page flow
        double BottomFor(int idx)
        {
            if (footer == null || (titlePg && idx == 0)) return PH - MB;
            return Math.Min(PH - MB, PH - FootDist - footerH - 6);
        }
        void NewPage()
        {
            pg = new Page(); pages.Add(pg); y = MT; bottom = BottomFor(pages.Count - 1); rowOnPage = false;
        }
        double CW { get { return PW - ML - MR; } }

        void Flow(int[] tocPages)
        {
            pages = new List<Page>();
            foreach (Heading h in headings) { h.Page = -1; }
            NewPage();
            for (int i = 0; i < body.Count; i++)
            {
                Block b = body[i];
                if (b is PageBreakBlock) { if (pg.Ops.Count > 0 || y > MT + 0.01) NewPage(); continue; }
                Para p = b as Para;
                if (p != null)
                {
                    if (p.IsTocField)
                    {
                        for (int k = 0; k < headings.Count; k++)
                        {
                            Para e = TocEntry(k, tocPages);
                            FlowPara(e, null);
                        }
                        continue;
                    }
                    FlowPara(p, i + 1 < body.Count ? body[i + 1] : null);
                    continue;
                }
                Table t = b as Table;
                if (t != null) FlowTable(t);
            }
        }

        Para TocEntry(int k, int[] tocPages)
        {
            Heading h = headings[k];
            Para e = new Para();
            e.IndLeft = h.Level * 11; e.After = h.Level == 0 ? 4 : 2; e.Before = h.Level == 0 ? 3 : 0;
            RStyle st = new RStyle(); st.Size = 11; st.Bold = h.Level == 0; st.Color = h.Level == 0 ? "1B1F24" : "333333";
            AddText(e, h.Text, st);
            e.Mark = st;
            e.TocTarget = k;
            e.TocPage = (tocPages != null && k < tocPages.Length && tocPages[k] >= 0) ? (tocPages[k] + 1).ToString(CultureInfo.InvariantCulture) : "";
            return e;
        }

        double NextNeed(Block next)
        {
            Para np = next as Para;
            if (np != null)
            {
                if (np.IsTocField || np.Atoms.Count == 0 && np.HeadingIndex < 0) return 0;
                List<Line> l = BuildLines(np, CW, 0);
                return np.Before + (l.Count > 0 ? l[0].H : 0) + (l.Count > 1 ? l[1].H : 0);
            }
            Table t = next as Table;
            if (t != null && t.Rows.Count > 0)
            {
                double h = 0; int n = 0;
                foreach (Row r in t.Rows) { h += RowHeight(t, r, CW); n++; if (!r.Header || n >= 3) break; }
                return Math.Min(h, 200);
            }
            return 0;
        }

        void FlowPara(Para p, Block next)
        {
            double reserve = p.TocTarget >= 0 ? tocNumW + 14 : 0;
            List<Line> lines = BuildLines(p, CW, reserve);
            double linesH = 0; foreach (Line l in lines) linesH += l.H;
            double border = p.Bottom != null ? p.Bottom.Space + p.Bottom.W : 0;
            bool atTop = y <= MT + 0.01;
            double before = p.Before;
            if (p.KeepNext && !atTop)
            {
                double need = before + linesH + border + p.After + NextNeed(next);
                if (y + need > bottom) { NewPage(); atTop = true; }
            }
            else if (!atTop && lines.Count > 0 && y + before + lines[0].H > bottom) { NewPage(); atTop = true; }
            y += before;
            bool first = true;
            for (int i = 0; i < lines.Count; i++)
            {
                Line l = lines[i];
                if (y + l.H > bottom + 0.01 && y > MT + 0.01) NewPage();
                double lineTop = y;
                DrawLine(pg, l, p, ML, y);
                if (first && p.HeadingIndex >= 0) { headings[p.HeadingIndex].Page = pages.Count - 1; headings[p.HeadingIndex].Y = y; }
                if (p.TocTarget >= 0)
                {
                    if (i == lines.Count - 1 && p.TocPage.Length > 0) DrawTocNumber(p, l, y);
                    LinkAnn a = new LinkAnn(); a.X = ML + l.X0; a.Y = y; a.W = CW - l.X0; a.H = l.H; a.Target = p.TocTarget; pg.Links.Add(a);
                }
                first = false;
                y += l.H;
            }
            if (p.Bottom != null) { y += p.Bottom.Space; HLine(pg, ML + p.IndLeft, ML + CW - p.IndRight, y + p.Bottom.W / 2, p.Bottom); y += p.Bottom.W; }
            y += p.After;
        }

        void DrawTocNumber(Para p, Line l, double top)
        {
            RStyle st = p.Mark;
            double nw = TextW(p.TocPage, st.Bold, st.Size);
            double baseY = top + l.Asc;
            double right = ML + CW;
            Op o = new Op(); o.Kind = 0; o.X = right - nw; o.Y = baseY; o.Text = p.TocPage; o.Bold = st.Bold; o.Size = st.Size; o.Color = st.Color; pg.Ops.Add(o);
            double dotW = TextW(".", false, st.Size) + TextW(" ", false, st.Size) * 0.6;
            double start = ML + l.X0 + l.W + 6, end = right - nw - 4;
            if (end - start > dotW * 2)
            {
                int n = (int)((end - start) / dotW);
                StringBuilder sb = new StringBuilder();
                for (int i = 0; i < n; i++) sb.Append('.');
                double dw = TextW(sb.ToString(), false, st.Size);
                double gap = n > 1 ? ((end - start) - dw) / (n - 1) : 0;
                for (int i = 0; i < n; i++)
                {
                    Op d = new Op(); d.Kind = 0; d.X = end - (n - i) * (TextW(".", false, st.Size) + gap) + gap; d.Y = baseY; d.Text = "."; d.Bold = false; d.Size = st.Size; d.Color = "8A939E"; pg.Ops.Add(d);
                }
            }
        }

        void FlowTable(Table t)
        {
            List<Row> header = new List<Row>();
            foreach (Row r in t.Rows) { if (r.Header) header.Add(r); else break; }
            rowOnPage = false;
            for (int i = 0; i < t.Rows.Count; i++)
            {
                Row r = t.Rows[i];
                double rh = RowHeight(t, r, CW);
                // a heading row is not left alone at the bottom of a page: it needs the next row with it
                double need = rh;
                if (r.Header && i + 1 < t.Rows.Count && !t.Rows[i + 1].Header) need += RowHeight(t, t.Rows[i + 1], CW);
                if (y + need > bottom + 0.01 && (rowOnPage || y > MT + 0.01))
                {
                    NewPage();
                    if (!r.Header && header.Count > 0)
                    {
                        bool firstH = true;
                        foreach (Row hr in header)
                        {
                            double hh = RowHeight(t, hr, CW);
                            DrawRow(pg, t, hr, ML, y, CW, hh, firstH, false); firstH = false; y += hh; rowOnPage = true;
                        }
                    }
                }
                DrawRow(pg, t, r, ML, y, CW, rh, !rowOnPage, i == t.Rows.Count - 1);
                rowOnPage = true;
                y += rh;
            }
            rowOnPage = false;
        }

        // ---------------------------------------------------------------- main
        public int Run(string docxPath, string pdfPath, string title)
        {
            using (FileStream fs = new FileStream(docxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                LoadStyles(); LoadNumbering(); LoadRels();
                XmlDocument doc = Part("word/document.xml");
                if (doc == null) throw new InvalidDataException("word/document.xml is missing");
                XmlElement bodyEl = C(doc.DocumentElement, "body");
                XmlElement sect = C(bodyEl, "sectPr");
                if (sect != null)
                {
                    XmlElement sz = C(sect, "pgSz"), mar = C(sect, "pgMar");
                    PW = Num(A(sz, "w"), 11906) / 20.0; PH = Num(A(sz, "h"), 16838) / 20.0;
                    if (mar != null)
                    {
                        MT = Num(A(mar, "top"), 1417) / 20.0; MB = Num(A(mar, "bottom"), 1417) / 20.0;
                        ML = Num(A(mar, "left"), 1417) / 20.0; MR = Num(A(mar, "right"), 1417) / 20.0;
                        FootDist = Num(A(mar, "footer"), 708) / 20.0;
                    }
                    titlePg = OnOff(C(sect, "titlePg"));
                    foreach (XmlElement fr in Kids(sect))
                    {
                        if (fr.LocalName != "footerReference") continue;
                        string ty = A(fr, "type") ?? "default";
                        if (ty != "default") continue;
                        string target;
                        if (rels.TryGetValue(A(fr, "id") ?? "", out target))
                        {
                            XmlDocument fd = Part(target);
                            if (fd != null) { footer = new List<Block>(); ParseBlocks(fd.DocumentElement, footer, false); }
                        }
                    }
                }
                ParseBlocks(bodyEl, body, true);
                if (footer != null) footerH = BlocksHeight(footer, CW);
                tocNumW = TextW("999", false, 11);

                int[] tp = null;
                for (int pass = 0; pass < 4; pass++)
                {
                    Flow(tp);
                    int[] now = new int[headings.Count];
                    bool same = tp != null;
                    for (int k = 0; k < headings.Count; k++) { now[k] = headings[k].Page; if (tp == null || tp[k] != now[k]) same = false; }
                    tp = now;
                    if (same) break;
                }
                while (pages.Count > 1 && pages[pages.Count - 1].Ops.Count == 0 && pages[pages.Count - 1].Links.Count == 0) pages.RemoveAt(pages.Count - 1);
                numPages = pages.Count;
                if (footer != null)
                {
                    for (int i = 0; i < pages.Count; i++)
                    {
                        if (titlePg && i == 0) continue;
                        pageNo = i + 1;
                        DrawBlocks(pages[i], footer, ML, PH - FootDist - footerH, CW);
                    }
                }
                Writer.Write(pdfPath, pages, images, headings, PW, PH, title, WR, WB, forms);
                return pages.Count;
            }
        }
    }

    // ---------------------------------------------------------------- SVG maps -> PDF
    static class SvgPdf
    {
        const double PX = 0.75;          // 1 CSS pixel = 0.75 pt
        const double HS = 0.94;          // text slightly condensed (the maps are laid out for Segoe UI)

        class St
        {
            public string Fill = "#000000", Stroke = "none", Dash, FillRule = "nonzero", Anchor = "start", Baseline;
            public double SW = 1, FO = 1, SO = 1, Op = 1, FontSize = 16; public bool Bold;
            public St Clone() { return (St)MemberwiseClone(); }
        }

        class Ctx
        {
            public StringBuilder C = new StringBuilder();
            public Page P;
            public Dictionary<string, XmlElement> Ids = new Dictionary<string, XmlElement>();
            public double[] M = new double[] { 1, 0, 0, 1, 0, 0 };
            public List<double[]> Boxes = new List<double[]>();
            public List<PdfImage> Images;
            public int Depth;
        }

        static string F(double v) { return Writer.F(v); }
        static string A(XmlElement e, string name) { foreach (XmlAttribute a in e.Attributes) if (a.LocalName == name) return a.Value; return null; }
        static double N(string s, double def)
        {
            if (string.IsNullOrEmpty(s)) return def;
            s = s.Trim();
            if (s.EndsWith("px")) s = s.Substring(0, s.Length - 2);
            if (s.EndsWith("%")) return def;
            double v;
            return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v : def;
        }
        static double First(string s, double def)
        {
            if (string.IsNullOrEmpty(s)) return def;
            string[] p = s.Trim().Split(new char[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
            return p.Length > 0 ? N(p[0], def) : def;
        }
        static double[] Mul(double[] m, double[] n)
        {
            // apply n first, then m (m * n)
            return new double[] {
                m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
                m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
                m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5] };
        }

        public static int Convert(string svgPath, string pdfPath, string title)
        {
            List<PdfImage> imgs = new List<PdfImage>();
            Page p = Render(File.ReadAllText(svgPath), imgs);
            List<Page> pages = new List<Page>(); pages.Add(p);
            Writer.Write(pdfPath, pages, imgs, new List<Heading>(), p.W, p.H, title, Converter.WR, Converter.WB, null);
            return 1;
        }

        // the whole SVG as one page (content, size, transparency states, link areas)
        public static Page Render(string svgText, List<PdfImage> images)
        {
            XmlDocument d = Load(svgText.TrimStart('\uFEFF'));
            XmlElement root = d.DocumentElement;
            double[] vb = ViewBox(root);
            double w = N(A(root, "width"), vb != null ? vb[2] : 800), h = N(A(root, "height"), vb != null ? vb[3] : 600);
            Ctx c = new Ctx(); c.Images = images;
            c.P = new Page(); c.P.W = w * PX; c.P.H = h * PX;
            CollectIds(root, c.Ids);
            c.C.Append("1 1 1 rg 0 0 ").Append(F(c.P.W)).Append(' ').Append(F(c.P.H)).Append(" re f\n");
            double[] m0 = new double[] { PX, 0, 0, -PX, 0, c.P.H };
            Cm(c, m0, true);
            c.M = new double[] { PX, 0, 0, PX, 0, 0 };      // top-down page coordinates, used for the link areas
            if (vb != null && vb[2] > 0 && vb[3] > 0)
            {
                double sx = w / vb[2], sy = h / vb[3];
                Cm(c, new double[] { sx, 0, 0, sy, -vb[0] * sx, -vb[1] * sy }, false);
            }
            St st = new St();
            Kids(root, st, c);
            c.P.Raw = c.C.ToString();
            return c.P;
        }

        static XmlDocument Load(string text)
        {
            XmlDocument d = new XmlDocument();
            d.XmlResolver = null;
            XmlReaderSettings s = new XmlReaderSettings(); s.DtdProcessing = DtdProcessing.Ignore; s.XmlResolver = null;
            using (StringReader sr = new StringReader(text)) using (XmlReader r = XmlReader.Create(sr, s)) d.Load(r);
            return d;
        }
        static double[] ViewBox(XmlElement e)
        {
            string v = A(e, "viewBox"); if (v == null) return null;
            string[] p = v.Trim().Split(new char[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
            if (p.Length != 4) return null;
            return new double[] { N(p[0], 0), N(p[1], 0), N(p[2], 0), N(p[3], 0) };
        }
        static void CollectIds(XmlElement e, Dictionary<string, XmlElement> ids)
        {
            string id = A(e, "id"); if (id != null) ids[id] = e;
            foreach (XmlNode n in e.ChildNodes) { XmlElement x = n as XmlElement; if (x != null) CollectIds(x, ids); }
        }
        static void Cm(Ctx c, double[] m, bool emitOnly)
        {
            c.C.Append(F(m[0])).Append(' ').Append(F(m[1])).Append(' ').Append(F(m[2])).Append(' ').Append(F(m[3])).Append(' ').Append(F(m[4])).Append(' ').Append(F(m[5])).Append(" cm\n");
            if (!emitOnly) c.M = Mul(c.M, m);
        }

        static double[] Transform(string t)
        {
            double[] m = new double[] { 1, 0, 0, 1, 0, 0 };
            if (string.IsNullOrEmpty(t)) return null;
            int i = 0;
            while (i < t.Length)
            {
                int open = t.IndexOf('(', i); if (open < 0) break;
                int close = t.IndexOf(')', open); if (close < 0) break;
                string name = t.Substring(i, open - i).Trim(' ', ',', '\t', '\n', '\r');
                string[] a = t.Substring(open + 1, close - open - 1).Split(new char[] { ' ', ',', '\t', '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);
                double[] v = new double[a.Length]; for (int k = 0; k < a.Length; k++) v[k] = N(a[k], 0);
                double[] n = null;
                switch (name)
                {
                    case "matrix": if (v.Length == 6) n = v; break;
                    case "translate": n = new double[] { 1, 0, 0, 1, v.Length > 0 ? v[0] : 0, v.Length > 1 ? v[1] : 0 }; break;
                    case "scale": { double sx = v.Length > 0 ? v[0] : 1, sy = v.Length > 1 ? v[1] : sx; n = new double[] { sx, 0, 0, sy, 0, 0 }; } break;
                    case "rotate":
                        if (v.Length > 0)
                        {
                            double r = v[0] * Math.PI / 180, cs = Math.Cos(r), sn = Math.Sin(r);
                            n = new double[] { cs, sn, -sn, cs, 0, 0 };
                            if (v.Length == 3) n = Mul(Mul(new double[] { 1, 0, 0, 1, v[1], v[2] }, n), new double[] { 1, 0, 0, 1, -v[1], -v[2] });
                        }
                        break;
                    case "skewX": if (v.Length > 0) n = new double[] { 1, 0, Math.Tan(v[0] * Math.PI / 180), 1, 0, 0 }; break;
                    case "skewY": if (v.Length > 0) n = new double[] { 1, Math.Tan(v[0] * Math.PI / 180), 0, 1, 0, 0 }; break;
                }
                if (n != null) m = Mul(m, n);
                i = close + 1;
            }
            return m;
        }

        static St Style(XmlElement e, St parent)
        {
            St s = parent.Clone();
            Dictionary<string, string> p = new Dictionary<string, string>();
            foreach (XmlAttribute a in e.Attributes) p[a.LocalName] = a.Value;
            string style; if (p.TryGetValue("style", out style))
                foreach (string part in style.Split(';'))
                {
                    int k = part.IndexOf(':'); if (k <= 0) continue;
                    p[part.Substring(0, k).Trim()] = part.Substring(k + 1).Trim();
                }
            string v;
            if (p.TryGetValue("fill", out v)) s.Fill = v.Trim();
            if (p.TryGetValue("stroke", out v)) s.Stroke = v.Trim();
            if (p.TryGetValue("stroke-width", out v)) s.SW = N(v, s.SW);
            if (p.TryGetValue("fill-opacity", out v)) s.FO = N(v, 1);
            if (p.TryGetValue("stroke-opacity", out v)) s.SO = N(v, 1);
            s.Op = parent.Op * (p.TryGetValue("opacity", out v) ? N(v, 1) : 1);
            if (p.TryGetValue("font-size", out v)) s.FontSize = N(v, s.FontSize);
            if (p.TryGetValue("font-weight", out v)) { v = v.Trim(); double fw; s.Bold = v == "bold" || v == "bolder" || (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out fw) && fw >= 600); }
            if (p.TryGetValue("text-anchor", out v)) s.Anchor = v.Trim();
            if (p.TryGetValue("dominant-baseline", out v)) s.Baseline = v.Trim();
            if (p.TryGetValue("stroke-dasharray", out v)) s.Dash = v.Trim() == "none" ? null : v.Trim();
            if (p.TryGetValue("fill-rule", out v)) s.FillRule = v.Trim();
            return s;
        }
        static bool Hidden(XmlElement e)
        {
            string d = A(e, "display"), v = A(e, "visibility"), st = A(e, "style");
            if (d == "none" || v == "hidden") return true;
            if (st != null) { string x = st.Replace(" ", ""); if (x.Contains("display:none") || x.Contains("visibility:hidden")) return true; }
            return false;
        }

        // colour -> "r g b" (0..1) or null for none
        static string Color(string v, Ctx c)
        {
            if (v == null) return null;
            v = v.Trim();
            if (v.Length == 0 || v == "none" || v == "transparent") return null;
            if (v.StartsWith("url("))
            {
                int a = v.IndexOf('#'), b = v.IndexOf(')');
                if (a < 0 || b < a) return null;
                return Gradient(v.Substring(a + 1, b - a - 1).Trim('\'', '"'), c, 0);
            }
            int r = 0, g = 0, bl = 0;
            if (v.StartsWith("#"))
            {
                string h = v.Substring(1);
                if (h.Length == 3) h = new string(new char[] { h[0], h[0], h[1], h[1], h[2], h[2] });
                if (h.Length < 6) return "0 0 0";
                try { r = System.Convert.ToInt32(h.Substring(0, 2), 16); g = System.Convert.ToInt32(h.Substring(2, 2), 16); bl = System.Convert.ToInt32(h.Substring(4, 2), 16); }
                catch { return "0 0 0"; }
            }
            else if (v.StartsWith("rgb"))
            {
                int o = v.IndexOf('('), e = v.IndexOf(')');
                if (o < 0 || e < o) return "0 0 0";
                string[] p = v.Substring(o + 1, e - o - 1).Split(',');
                int[] x = new int[3];
                for (int i = 0; i < 3 && i < p.Length; i++) { string t = p[i].Trim(); x[i] = t.EndsWith("%") ? (int)(N(t.TrimEnd('%'), 0) * 2.55) : (int)N(t, 0); }
                r = x[0]; g = x[1]; bl = x[2];
            }
            else
            {
                switch (v.ToLowerInvariant())
                {
                    case "white": r = g = bl = 255; break;
                    case "red": r = 255; break;
                    case "green": g = 128; break;
                    case "blue": bl = 255; break;
                    case "gray": case "grey": r = g = bl = 128; break;
                    case "silver": r = g = bl = 192; break;
                    case "orange": r = 255; g = 165; break;
                    case "yellow": r = 255; g = 255; break;
                    default: break;              // black, currentColor and unknown names
                }
            }
            return F(r / 255.0) + " " + F(g / 255.0) + " " + F(bl / 255.0);
        }
        // gradients are drawn as one colour: the average of their stops
        static string Gradient(string id, Ctx c, int depth)
        {
            XmlElement g; if (depth > 5 || !c.Ids.TryGetValue(id, out g)) return null;
            double r = 0, gg = 0, b = 0; int n = 0;
            foreach (XmlNode k in g.ChildNodes)
            {
                XmlElement s = k as XmlElement; if (s == null || s.LocalName != "stop") continue;
                St tmp = Style(s, new St());
                string col = A(s, "stop-color");
                string sty = A(s, "style");
                if (col == null && sty != null) foreach (string part in sty.Split(';')) { int i = part.IndexOf(':'); if (i > 0 && part.Substring(0, i).Trim() == "stop-color") col = part.Substring(i + 1).Trim(); }
                string rgb = Color(col ?? "#000000", c); if (rgb == null) continue;
                string[] p = rgb.Split(' ');
                r += N(p[0], 0); gg += N(p[1], 0); b += N(p[2], 0); n++;
            }
            if (n == 0)
            {
                string href = A(g, "href");
                if (href != null && href.StartsWith("#")) return Gradient(href.Substring(1), c, depth + 1);
                return null;
            }
            return F(r / n) + " " + F(gg / n) + " " + F(b / n);
        }

        static void Alpha(Ctx c, double fa, double sa)
        {
            fa = Math.Round(Math.Max(0, Math.Min(1, fa)), 3); sa = Math.Round(Math.Max(0, Math.Min(1, sa)), 3);
            if (fa >= 1 && sa >= 1) return;
            string name = "GS" + ((int)(fa * 1000)).ToString(CultureInfo.InvariantCulture) + "_" + ((int)(sa * 1000)).ToString(CultureInfo.InvariantCulture);
            c.P.GStates[name] = "<< /ca " + F(fa) + " /CA " + F(sa) + " >>";
            c.C.Append('/').Append(name).Append(" gs ");
        }

        static void AddBox(Ctx c, double x1, double y1, double x2, double y2)
        {
            if (c.Boxes.Count == 0) return;
            double[] m = c.M;
            double[] xs = new double[] { x1, x2, x1, x2 }, ys = new double[] { y1, y1, y2, y2 };
            foreach (double[] b in c.Boxes)
                for (int i = 0; i < 4; i++)
                {
                    double X = m[0] * xs[i] + m[2] * ys[i] + m[4], Y = m[1] * xs[i] + m[3] * ys[i] + m[5];
                    if (X < b[0]) b[0] = X; if (Y < b[1]) b[1] = Y; if (X > b[2]) b[2] = X; if (Y > b[3]) b[3] = Y;
                }
        }

        static void Kids(XmlElement e, St st, Ctx c)
        {
            foreach (XmlNode n in e.ChildNodes) { XmlElement x = n as XmlElement; if (x != null) Node(x, st, c); }
        }

        static void Node(XmlElement e, St parent, Ctx c)
        {
            string name = e.LocalName;
            switch (name)
            {
                case "style": case "script": case "defs": case "title": case "desc": case "metadata": case "clipPath": case "mask":
                case "linearGradient": case "radialGradient": case "pattern": case "symbol": case "marker": case "filter": case "foreignObject":
                    return;
            }
            if (Hidden(e)) return;
            St st = Style(e, parent);
            double[] tm = Transform(A(e, "transform"));
            double[] saveM = c.M;
            bool q = tm != null;
            if (q) { c.C.Append("q\n"); Cm(c, tm, false); }
            try
            {
                switch (name)
                {
                    case "g": case "switch": Kids(e, st, c); break;
                    case "a":
                        {
                            string href = A(e, "href");
                            double[] box = null;
                            if (href != null) { box = new double[] { double.MaxValue, double.MaxValue, double.MinValue, double.MinValue }; c.Boxes.Add(box); }
                            Kids(e, st, c);
                            if (box != null)
                            {
                                c.Boxes.Remove(box);
                                if (box[2] > box[0] && box[3] > box[1]) Link(c, href, box);
                            }
                        }
                        break;
                    case "svg": NestedSvg(e, N(A(e, "x"), 0), N(A(e, "y"), 0), N(A(e, "width"), double.NaN), N(A(e, "height"), double.NaN), c); break;
                    case "use":
                        {
                            string href = A(e, "href"); XmlElement target;
                            if (href != null && href.StartsWith("#") && c.Depth < 8 && c.Ids.TryGetValue(href.Substring(1), out target))
                            {
                                c.Depth++;
                                c.C.Append("q\n"); double[] sm = c.M;
                                Cm(c, new double[] { 1, 0, 0, 1, N(A(e, "x"), 0), N(A(e, "y"), 0) }, false);
                                Node(target, st, c);
                                c.C.Append("Q\n"); c.M = sm; c.Depth--;
                            }
                        }
                        break;
                    case "image": Image(e, c); break;
                    case "text": Text(e, st, c); break;
                    default:
                        Path pb = new Path();
                        bool closedShape = true;
                        switch (name)
                        {
                            case "rect": RectPath(pb, e); break;
                            case "circle": { double r = N(A(e, "r"), 0); Ellipse(pb, N(A(e, "cx"), 0), N(A(e, "cy"), 0), r, r); } break;
                            case "ellipse": Ellipse(pb, N(A(e, "cx"), 0), N(A(e, "cy"), 0), N(A(e, "rx"), 0), N(A(e, "ry"), 0)); break;
                            case "line": pb.M(N(A(e, "x1"), 0), N(A(e, "y1"), 0)); pb.L(N(A(e, "x2"), 0), N(A(e, "y2"), 0)); closedShape = false; break;
                            case "polyline": case "polygon": Poly(pb, A(e, "points"), name == "polygon"); break;
                            case "path": PathData(pb, A(e, "d") ?? ""); break;
                            default: return;
                        }
                        Paint(c, st, pb, closedShape);
                        break;
                }
            }
            finally
            {
                if (q) { c.C.Append("Q\n"); c.M = saveM; }
            }
        }

        static void Link(Ctx c, string href, double[] box)
        {
            LinkAnn a = new LinkAnn(); a.X = box[0]; a.Y = box[1]; a.W = box[2] - box[0]; a.H = box[3] - box[1];
            string h = href.Trim();
            if (h.StartsWith("#") || h.StartsWith("javascript:")) return;
            if (h.StartsWith("http://") || h.StartsWith("https://") || h.StartsWith("mailto:")) a.Uri = h;
            else
            {
                string f; try { f = Uri.UnescapeDataString(h); } catch { f = h; }
                int hash = f.IndexOf('#'); if (hash >= 0) f = f.Substring(0, hash);
                if (f.EndsWith(".svg", StringComparison.OrdinalIgnoreCase)) f = f.Substring(0, f.Length - 4) + ".pdf";
                if (f.Length == 0) return;
                a.File = f;
            }
            c.P.Links.Add(a);
        }

        // ------------------------------------------------ geometry
        class Path
        {
            public StringBuilder S = new StringBuilder();
            public double X0 = double.MaxValue, Y0 = double.MaxValue, X1 = double.MinValue, Y1 = double.MinValue;
            public double CX, CY, SX, SY; public bool Any;
            void P(double x, double y) { if (x < X0) X0 = x; if (y < Y0) Y0 = y; if (x > X1) X1 = x; if (y > Y1) Y1 = y; }
            public void M(double x, double y) { S.Append(F(x)).Append(' ').Append(F(y)).Append(" m\n"); P(x, y); CX = SX = x; CY = SY = y; Any = true; }
            public void L(double x, double y) { S.Append(F(x)).Append(' ').Append(F(y)).Append(" l\n"); P(x, y); CX = x; CY = y; }
            public void C(double a, double b, double c, double d, double x, double y)
            {
                S.Append(F(a)).Append(' ').Append(F(b)).Append(' ').Append(F(c)).Append(' ').Append(F(d)).Append(' ').Append(F(x)).Append(' ').Append(F(y)).Append(" c\n");
                P(a, b); P(c, d); P(x, y); CX = x; CY = y;
            }
            public void Z() { S.Append("h\n"); CX = SX; CY = SY; }
        }

        static void RectPath(Path p, XmlElement e)
        {
            double x = N(A(e, "x"), 0), y = N(A(e, "y"), 0), w = N(A(e, "width"), 0), h = N(A(e, "height"), 0);
            if (w <= 0 || h <= 0) return;
            string srx = A(e, "rx"), sry = A(e, "ry");
            double rx = N(srx, double.NaN), ry = N(sry, double.NaN);
            if (double.IsNaN(rx)) rx = double.IsNaN(ry) ? 0 : ry;
            if (double.IsNaN(ry)) ry = rx;
            rx = Math.Min(Math.Max(rx, 0), w / 2); ry = Math.Min(Math.Max(ry, 0), h / 2);
            if (rx <= 0 || ry <= 0) { p.M(x, y); p.L(x + w, y); p.L(x + w, y + h); p.L(x, y + h); p.Z(); return; }
            double k = 0.5523, kx = rx * k, ky = ry * k;
            p.M(x + rx, y); p.L(x + w - rx, y);
            p.C(x + w - rx + kx, y, x + w, y + ry - ky, x + w, y + ry);
            p.L(x + w, y + h - ry);
            p.C(x + w, y + h - ry + ky, x + w - rx + kx, y + h, x + w - rx, y + h);
            p.L(x + rx, y + h);
            p.C(x + rx - kx, y + h, x, y + h - ry + ky, x, y + h - ry);
            p.L(x, y + ry);
            p.C(x, y + ry - ky, x + rx - kx, y, x + rx, y);
            p.Z();
        }
        static void Ellipse(Path p, double cx, double cy, double rx, double ry)
        {
            if (rx <= 0 || ry <= 0) return;
            double k = 0.5523, kx = rx * k, ky = ry * k;
            p.M(cx + rx, cy);
            p.C(cx + rx, cy + ky, cx + kx, cy + ry, cx, cy + ry);
            p.C(cx - kx, cy + ry, cx - rx, cy + ky, cx - rx, cy);
            p.C(cx - rx, cy - ky, cx - kx, cy - ry, cx, cy - ry);
            p.C(cx + kx, cy - ry, cx + rx, cy - ky, cx + rx, cy);
            p.Z();
        }
        static void Poly(Path p, string pts, bool close)
        {
            if (pts == null) return;
            string[] a = pts.Split(new char[] { ' ', ',', '\t', '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i + 1 < a.Length; i += 2)
            {
                double x = N(a[i], 0), y = N(a[i + 1], 0);
                if (i == 0) p.M(x, y); else p.L(x, y);
            }
            if (close && p.Any) p.Z();
        }

        // path data tokenizer
        class Tok
        {
            string s; int i;
            public Tok(string d) { s = d; i = 0; }
            void Skip() { while (i < s.Length && (char.IsWhiteSpace(s[i]) || s[i] == ',')) i++; }
            public bool End { get { Skip(); return i >= s.Length; } }
            public bool IsCmd { get { Skip(); return i < s.Length && char.IsLetter(s[i]) && s[i] != 'e' && s[i] != 'E'; } }
            public char Cmd() { Skip(); return s[i++]; }
            public bool HasNum { get { Skip(); return i < s.Length && (char.IsDigit(s[i]) || s[i] == '-' || s[i] == '+' || s[i] == '.'); } }
            public double Num()
            {
                Skip();
                int st = i;
                if (i < s.Length && (s[i] == '-' || s[i] == '+')) i++;
                bool dot = false;
                while (i < s.Length && (char.IsDigit(s[i]) || (s[i] == '.' && !dot))) { if (s[i] == '.') dot = true; i++; }
                if (i < s.Length && (s[i] == 'e' || s[i] == 'E'))
                {
                    int save = i; i++;
                    if (i < s.Length && (s[i] == '-' || s[i] == '+')) i++;
                    if (i < s.Length && char.IsDigit(s[i])) { while (i < s.Length && char.IsDigit(s[i])) i++; } else i = save;
                }
                if (i == st) { i++; return 0; }
                return N(s.Substring(st, i - st), 0);
            }
            public double Flag() { Skip(); if (i < s.Length && (s[i] == '0' || s[i] == '1')) return s[i++] - '0'; return Num(); }
        }

        static void PathData(Path p, string d)
        {
            Tok t = new Tok(d);
            char cmd = 'M'; double lcx = 0, lcy = 0; char last = ' ';
            while (!t.End)
            {
                if (t.IsCmd) cmd = t.Cmd();
                else if (!t.HasNum) { t.Cmd(); continue; }
                bool rel = char.IsLower(cmd);
                double ox = rel ? p.CX : 0, oy = rel ? p.CY : 0;
                char C = char.ToUpperInvariant(cmd);
                switch (C)
                {
                    case 'M':
                        { double x = t.Num() + ox, y = t.Num() + oy; p.M(x, y); cmd = rel ? 'l' : 'L'; }
                        break;
                    case 'L': { double x = t.Num() + ox, y = t.Num() + oy; p.L(x, y); } break;
                    case 'H': { double x = t.Num() + ox; p.L(x, p.CY); } break;
                    case 'V': { double y = t.Num() + oy; p.L(p.CX, y); } break;
                    case 'C':
                        {
                            double a = t.Num() + ox, b = t.Num() + oy, c2 = t.Num() + ox, d2 = t.Num() + oy, x = t.Num() + ox, y = t.Num() + oy;
                            p.C(a, b, c2, d2, x, y); lcx = c2; lcy = d2;
                        }
                        break;
                    case 'S':
                        {
                            double a = p.CX, b = p.CY;
                            if (last == 'C' || last == 'S') { a = 2 * p.CX - lcx; b = 2 * p.CY - lcy; }
                            double c2 = t.Num() + ox, d2 = t.Num() + oy, x = t.Num() + ox, y = t.Num() + oy;
                            p.C(a, b, c2, d2, x, y); lcx = c2; lcy = d2;
                        }
                        break;
                    case 'Q':
                        {
                            double qx = t.Num() + ox, qy = t.Num() + oy, x = t.Num() + ox, y = t.Num() + oy;
                            Quad(p, qx, qy, x, y); lcx = qx; lcy = qy;
                        }
                        break;
                    case 'T':
                        {
                            double qx = p.CX, qy = p.CY;
                            if (last == 'Q' || last == 'T') { qx = 2 * p.CX - lcx; qy = 2 * p.CY - lcy; }
                            double x = t.Num() + ox, y = t.Num() + oy;
                            Quad(p, qx, qy, x, y); lcx = qx; lcy = qy;
                        }
                        break;
                    case 'A':
                        {
                            double rx = t.Num(), ry = t.Num(), rot = t.Num(), large = t.Flag(), sweep = t.Flag(), x = t.Num() + ox, y = t.Num() + oy;
                            Arc(p, rx, ry, rot, large != 0, sweep != 0, x, y);
                        }
                        break;
                    case 'Z': p.Z(); break;
                    default: break;
                }
                last = C;
                if (C == 'Z') { while (!t.End && !t.IsCmd) t.Num(); }
            }
        }
        static void Quad(Path p, double qx, double qy, double x, double y)
        {
            double x0 = p.CX, y0 = p.CY;
            p.C(x0 + 2.0 / 3 * (qx - x0), y0 + 2.0 / 3 * (qy - y0), x + 2.0 / 3 * (qx - x), y + 2.0 / 3 * (qy - y), x, y);
        }
        static void Arc(Path p, double rx, double ry, double rotDeg, bool large, bool sweep, double x, double y)
        {
            double x0 = p.CX, y0 = p.CY;
            if (rx == 0 || ry == 0 || (x0 == x && y0 == y)) { p.L(x, y); return; }
            rx = Math.Abs(rx); ry = Math.Abs(ry);
            double phi = rotDeg * Math.PI / 180, cp = Math.Cos(phi), sp = Math.Sin(phi);
            double dx = (x0 - x) / 2, dy = (y0 - y) / 2;
            double x1 = cp * dx + sp * dy, y1 = -sp * dx + cp * dy;
            double lam = (x1 * x1) / (rx * rx) + (y1 * y1) / (ry * ry);
            if (lam > 1) { double s = Math.Sqrt(lam); rx *= s; ry *= s; }
            double num = rx * rx * ry * ry - rx * rx * y1 * y1 - ry * ry * x1 * x1;
            double den = rx * rx * y1 * y1 + ry * ry * x1 * x1;
            double co = den == 0 ? 0 : Math.Sqrt(Math.Max(0, num / den));
            if (large == sweep) co = -co;
            double cxp = co * rx * y1 / ry, cyp = -co * ry * x1 / rx;
            double cx = cp * cxp - sp * cyp + (x0 + x) / 2, cy = sp * cxp + cp * cyp + (y0 + y) / 2;
            double t1 = Math.Atan2((y1 - cyp) / ry, (x1 - cxp) / rx);
            double t2 = Math.Atan2((-y1 - cyp) / ry, (-x1 - cxp) / rx);
            double dt = t2 - t1;
            if (sweep && dt < 0) dt += 2 * Math.PI;
            if (!sweep && dt > 0) dt -= 2 * Math.PI;
            int segs = (int)Math.Ceiling(Math.Abs(dt) / (Math.PI / 2));
            double step = dt / segs;
            double k = 4.0 / 3 * Math.Tan(step / 4);
            for (int i = 0; i < segs; i++)
            {
                double a1 = t1 + i * step, a2 = a1 + step;
                double c1 = Math.Cos(a1), s1 = Math.Sin(a1), c2 = Math.Cos(a2), s2 = Math.Sin(a2);
                double ex1 = c1 - k * s1, ey1 = s1 + k * c1, ex2 = c2 + k * s2, ey2 = s2 - k * c2;
                p.C(cx + rx * cp * ex1 - ry * sp * ey1, cy + rx * sp * ex1 + ry * cp * ey1,
                    cx + rx * cp * ex2 - ry * sp * ey2, cy + rx * sp * ex2 + ry * cp * ey2,
                    cx + rx * cp * c2 - ry * sp * s2, cy + rx * sp * c2 + ry * cp * s2);
            }
        }

        static void Paint(Ctx c, St st, Path p, bool fillable)
        {
            if (!p.Any) return;
            string fc = fillable ? Color(st.Fill, c) : null;
            string sc = st.SW > 0 ? Color(st.Stroke, c) : null;
            if (fc == null && sc == null) return;
            c.C.Append("q ");
            Alpha(c, st.Op * st.FO, st.Op * st.SO);
            if (fc != null) c.C.Append(fc).Append(" rg ");
            if (sc != null)
            {
                c.C.Append(sc).Append(" RG ").Append(F(st.SW)).Append(" w ");
                if (st.Dash != null)
                {
                    string[] dd = st.Dash.Split(new char[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
                    StringBuilder ds = new StringBuilder();
                    foreach (string x in dd) ds.Append(F(N(x, 0))).Append(' ');
                    c.C.Append('[').Append(ds.ToString().Trim()).Append("] 0 d ");
                }
            }
            c.C.Append('\n').Append(p.S);
            bool eo = st.FillRule == "evenodd";
            if (fc != null && sc != null) c.C.Append(eo ? "B*" : "B");
            else if (fc != null) c.C.Append(eo ? "f*" : "f");
            else c.C.Append("S");
            c.C.Append(" Q\n");
            double pad = sc != null ? st.SW / 2 : 0;
            AddBox(c, p.X0 - pad, p.Y0 - pad, p.X1 + pad, p.Y1 + pad);
        }

        static double TW(string s, bool bold, double size)
        {
            int[] t = bold ? Converter.WB : Converter.WR; double w = 0;
            foreach (char ch in s) { int k = Writer.EncChar(ch); if (k >= 32 && k <= 255) w += t[k - 32]; }
            return w * size * HS / 1000.0;
        }

        static void Text(XmlElement e, St st, Ctx c)
        {
            string raw = e.InnerText;
            if (A(e, "space") != "preserve")
            {
                StringBuilder b = new StringBuilder(); bool sp = false;
                foreach (char ch in raw)
                {
                    bool ws = ch == ' ' || ch == '\n' || ch == '\r' || ch == '\t';
                    if (ws) { if (!sp) b.Append(' '); sp = true; } else { b.Append(ch); sp = false; }
                }
                raw = b.ToString().Trim();
            }
            string text = Converter.Norm(raw);
            if (text.Length == 0) return;
            string fc = Color(st.Fill, c);
            if (fc == null) return;
            double x = First(A(e, "x"), 0) + First(A(e, "dx"), 0), y = First(A(e, "y"), 0) + First(A(e, "dy"), 0);
            double size = st.FontSize;
            double w = TW(text, st.Bold, size);
            if (st.Anchor == "middle") x -= w / 2; else if (st.Anchor == "end") x -= w;
            if (st.Baseline == "middle" || st.Baseline == "central") y += size * 0.35;
            else if (st.Baseline == "hanging" || st.Baseline == "text-before-edge") y += size * 0.8;
            c.C.Append("q ");
            Alpha(c, st.Op * st.FO, 1);
            c.C.Append("BT /").Append(st.Bold ? "F2 " : "F1 ").Append(F(size)).Append(" Tf ").Append(F(HS * 100)).Append(" Tz ").Append(fc).Append(" rg 1 0 0 -1 ").Append(F(x)).Append(' ').Append(F(y)).Append(" Tm ");
            Writer.PdfString(c.C, text);
            c.C.Append(" Tj ET Q\n");
            AddBox(c, x, y - size * 0.9, x + w, y + size * 0.25);
        }

        static void Image(XmlElement e, Ctx c)
        {
            string href = A(e, "href"); if (href == null) return;
            double x = N(A(e, "x"), 0), y = N(A(e, "y"), 0), w = N(A(e, "width"), 0), h = N(A(e, "height"), 0);
            if (w <= 0 || h <= 0 || !href.StartsWith("data:")) return;
            int comma = href.IndexOf(','); if (comma < 0) return;
            string meta = href.Substring(5, comma - 5); string payload = href.Substring(comma + 1);
            byte[] data;
            try { data = meta.Contains(";base64") ? System.Convert.FromBase64String(payload) : Encoding.UTF8.GetBytes(Uri.UnescapeDataString(payload)); }
            catch { return; }
            if (meta.StartsWith("image/svg"))
            {
                if (c.Depth > 4) return;
                XmlDocument d;
                try { d = Load(Encoding.UTF8.GetString(data).TrimStart('\uFEFF')); } catch { return; }
                Dictionary<string, XmlElement> saveIds = c.Ids;
                c.Ids = new Dictionary<string, XmlElement>(); CollectIds(d.DocumentElement, c.Ids);
                c.Depth++;
                NestedSvg(d.DocumentElement, x, y, w, h, c);
                c.Depth--;
                c.Ids = saveIds;
                return;
            }
            PdfImage im = null;
            try { if (meta.StartsWith("image/png")) im = Png.Decode(data); } catch { im = null; }
            if (im == null) return;
            c.Images.Add(im);
            int idx = c.Images.Count;
            im.Key = "IMG" + idx.ToString(CultureInfo.InvariantCulture);   // object numbers are given by the writer
            c.C.Append("q ").Append(F(w)).Append(" 0 0 ").Append(F(-h)).Append(' ').Append(F(x)).Append(' ').Append(F(y + h)).Append(" cm /IMG").Append(idx).Append(" Do Q\n");
            AddBox(c, x, y, x + w, y + h);
        }

        static void NestedSvg(XmlElement root, double x, double y, double w, double h, Ctx c)
        {
            double[] vb = ViewBox(root);
            double vw = vb != null ? vb[2] : N(A(root, "width"), double.NaN), vh = vb != null ? vb[3] : N(A(root, "height"), double.NaN);
            if (double.IsNaN(w)) w = double.IsNaN(vw) ? 100 : vw;
            if (double.IsNaN(h)) h = double.IsNaN(vh) ? 100 : vh;
            if (double.IsNaN(vw) || vw <= 0) vw = w; if (double.IsNaN(vh) || vh <= 0) vh = h;
            double s = Math.Min(w / vw, h / vh);
            double tx = x + (w - vw * s) / 2 - (vb != null ? vb[0] * s : 0), ty = y + (h - vh * s) / 2 - (vb != null ? vb[1] * s : 0);
            c.C.Append("q\n"); double[] sm = c.M;
            Cm(c, new double[] { s, 0, 0, s, tx, ty }, false);
            Kids(root, Style(root, new St()), c);
            c.C.Append("Q\n"); c.M = sm;
        }
    }

    // ---------------------------------------------------------------- PNG decoding
    static class Png
    {
        static int BE(byte[] b, int i) { return (b[i] << 24) | (b[i + 1] << 16) | (b[i + 2] << 8) | b[i + 3]; }

        public static PdfImage Decode(byte[] b)
        {
            int pos = 8; int w = 0, h = 0, depth = 8, ctype = 0, interlace = 0;
            byte[] plte = null, trns = null; MemoryStream idat = new MemoryStream();
            while (pos + 8 <= b.Length)
            {
                int len = BE(b, pos); string type = Encoding.ASCII.GetString(b, pos + 4, 4);
                int data = pos + 8;
                if (data + len > b.Length) break;
                if (type == "IHDR") { w = BE(b, data); h = BE(b, data + 4); depth = b[data + 8]; ctype = b[data + 9]; interlace = b[data + 12]; }
                else if (type == "PLTE") { plte = new byte[len]; Array.Copy(b, data, plte, 0, len); }
                else if (type == "tRNS") { trns = new byte[len]; Array.Copy(b, data, trns, 0, len); }
                else if (type == "IDAT") idat.Write(b, data, len);
                else if (type == "IEND") break;
                pos = data + len + 4;
            }
            if (w <= 0 || h <= 0 || interlace != 0) return null;
            int ch = ctype == 2 ? 3 : ctype == 4 ? 2 : ctype == 6 ? 4 : 1;
            int bitsPP = ch * depth;
            int bpp = Math.Max(1, bitsPP / 8);
            int stride = (w * bitsPP + 7) / 8;
            byte[] raw;
            byte[] z = idat.ToArray();
            using (MemoryStream src = new MemoryStream(z, 2, z.Length - 2))
            using (DeflateStream ds = new DeflateStream(src, CompressionMode.Decompress))
            using (MemoryStream o = new MemoryStream()) { ds.CopyTo(o); raw = o.ToArray(); }
            if (raw.Length < (stride + 1) * h) return null;
            byte[] img = new byte[stride * h];
            byte[] prev = new byte[stride];
            for (int r = 0; r < h; r++)
            {
                int f = raw[r * (stride + 1)];
                int src = r * (stride + 1) + 1, dst = r * stride;
                for (int i = 0; i < stride; i++)
                {
                    int x = raw[src + i];
                    int a = i >= bpp ? img[dst + i - bpp] : 0;
                    int up = prev[i];
                    int c = i >= bpp ? prev[i - bpp] : 0;
                    int v;
                    switch (f)
                    {
                        case 1: v = x + a; break;
                        case 2: v = x + up; break;
                        case 3: v = x + ((a + up) >> 1); break;
                        case 4:
                            int pp = a + up - c, pa = Math.Abs(pp - a), pb = Math.Abs(pp - up), pc = Math.Abs(pp - c);
                            v = x + ((pa <= pb && pa <= pc) ? a : (pb <= pc ? up : c)); break;
                        default: v = x; break;
                    }
                    img[dst + i] = (byte)v;
                }
                Array.Copy(img, dst, prev, 0, stride);
            }
            // samples as 8-bit values
            int n = w * h;
            byte[] color; byte[] alpha = null; string cs;
            Func<int, int, int> sample = delegate (int row, int idx)
            {
                int bitPos = idx * depth; int byteI = row * stride + (bitPos >> 3);
                if (depth == 8) return img[byteI];
                if (depth == 16) return img[byteI];
                int shift = 8 - depth - (bitPos & 7);
                return (img[byteI] >> shift) & ((1 << depth) - 1);
            };
            if (ctype == 3)
            {
                if (plte == null) return null;
                color = new byte[n * 3]; cs = "/DeviceRGB";
                bool anyA = false; if (trns != null) alpha = new byte[n];
                for (int r = 0; r < h; r++) for (int i = 0; i < w; i++)
                    {
                        int k = sample(r, i); int p = r * w + i;
                        if (k * 3 + 2 < plte.Length) { color[p * 3] = plte[k * 3]; color[p * 3 + 1] = plte[k * 3 + 1]; color[p * 3 + 2] = plte[k * 3 + 2]; }
                        if (alpha != null) { byte av = k < trns.Length ? trns[k] : (byte)255; alpha[p] = av; if (av != 255) anyA = true; }
                    }
                if (!anyA) alpha = null;
            }
            else if (ctype == 0 || ctype == 4)
            {
                color = new byte[n]; cs = "/DeviceGray";
                if (ctype == 4) alpha = new byte[n];
                int maxV = (1 << Math.Min(depth, 8)) - 1;
                for (int r = 0; r < h; r++) for (int i = 0; i < w; i++)
                    {
                        int p = r * w + i;
                        if (ctype == 0) { int v = sample(r, i); color[p] = (byte)(depth < 8 ? v * 255 / maxV : v); }
                        else { int step = depth == 16 ? 2 : 1; int bi = r * stride + i * 2 * step; color[p] = img[bi]; alpha[p] = img[bi + step]; }
                    }
            }
            else
            {
                int step = depth == 16 ? 2 : 1;
                color = new byte[n * 3]; cs = "/DeviceRGB";
                if (ctype == 6) alpha = new byte[n];
                for (int r = 0; r < h; r++) for (int i = 0; i < w; i++)
                    {
                        int p = r * w + i; int bi = r * stride + i * ch * step;
                        color[p * 3] = img[bi]; color[p * 3 + 1] = img[bi + step]; color[p * 3 + 2] = img[bi + 2 * step];
                        if (alpha != null) alpha[p] = img[bi + 3 * step];
                    }
            }
            if (alpha != null) { bool any = false; foreach (byte a in alpha) if (a != 255) { any = true; break; } if (!any) alpha = null; }
            PdfImage im = new PdfImage();
            im.W = w; im.H = h; im.ColorSpace = cs; im.Filter = "/FlateDecode";
            im.Data = Writer.Zlib(color);
            if (alpha != null) im.Alpha = Writer.Zlib(alpha);
            return im;
        }
    }

    // ---------------------------------------------------------------- PDF writing
    static class Writer
    {
        public static byte[] Zlib(byte[] data)
        {
            using (MemoryStream m = new MemoryStream())
            {
                m.WriteByte(0x78); m.WriteByte(0x9C);
                using (DeflateStream d = new DeflateStream(m, CompressionMode.Compress, true)) { d.Write(data, 0, data.Length); }
                uint a = 1, b = 0;
                foreach (byte x in data) { a = (a + x) % 65521; b = (b + a) % 65521; }
                uint ad = (b << 16) | a;
                m.WriteByte((byte)(ad >> 24)); m.WriteByte((byte)(ad >> 16)); m.WriteByte((byte)(ad >> 8)); m.WriteByte((byte)ad);
                return m.ToArray();
            }
        }

        internal static string F(double v) { return Math.Round(v, 3).ToString("0.###", CultureInfo.InvariantCulture); }
        internal static string RGB(string hex)
        {
            if (hex == null || hex.Length != 6) hex = "000000";
            int r = System.Convert.ToInt32(hex.Substring(0, 2), 16), g = System.Convert.ToInt32(hex.Substring(2, 2), 16), b = System.Convert.ToInt32(hex.Substring(4, 2), 16);
            return F(r / 255.0) + " " + F(g / 255.0) + " " + F(b / 255.0);
        }
        internal static void PdfString(StringBuilder sb, string s)
        {
            sb.Append('(');
            foreach (char c in s)
            {
                int k = EncChar(c);
                if (k == '(' || k == ')' || k == '\\') { sb.Append('\\'); sb.Append((char)k); }
                else if (k >= 32 && k < 127) sb.Append((char)k);
                else { sb.Append('\\'); sb.Append(System.Convert.ToString(k, 8).PadLeft(3, '0')); }
            }
            sb.Append(')');
        }
        internal static int EncChar(char c)
        {
            if (c >= 32 && c < 127) return c;
            if (c >= 0xA0 && c <= 0xFF) return c;
            string map = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";
            int i = map.IndexOf(c);
            return i >= 0 ? 0x80 + i : '?';
        }
        static string Utf16Hex(string s)
        {
            StringBuilder sb = new StringBuilder("<FEFF");
            foreach (char c in s) sb.Append(((int)c).ToString("X4"));
            sb.Append('>');
            return sb.ToString();
        }

        class Out
        {
            public Stream S; public List<long> Off = new List<long>();
            public void Raw(string s) { byte[] b = Encoding.ASCII.GetBytes(s); S.Write(b, 0, b.Length); }
            public void Bytes(byte[] b) { S.Write(b, 0, b.Length); }
            public void Obj(int id, string dict)
            {
                while (Off.Count <= id) Off.Add(0);
                Off[id] = S.Position;
                Raw(id.ToString(CultureInfo.InvariantCulture) + " 0 obj\n" + dict + "\nendobj\n");
            }
            public void Stream(int id, string dict, byte[] data)
            {
                while (Off.Count <= id) Off.Add(0);
                Off[id] = S.Position;
                Raw(id.ToString(CultureInfo.InvariantCulture) + " 0 obj\n<<" + dict + " /Length " + data.Length.ToString(CultureInfo.InvariantCulture) + ">>\nstream\n");
                Bytes(data);
                Raw("\nendstream\nendobj\n");
            }
        }

        public static void Write(string path, List<Page> pages, List<PdfImage> images, List<Heading> headings, double PW, double PH, string title, int[] WR, int[] WB, List<PdfForm> forms)
        {
            if (forms == null) forms = new List<PdfForm>();
            // object numbers
            int next = 1;
            int catalog = next++, pagesId = next++, f1 = next++, f2 = next++, info = next++, outlines = next++;
            foreach (PdfImage im in images) { im.Id = next++; if (im.Alpha != null) im.SMaskId = next++; }
            foreach (PdfForm fm in forms) fm.Id = next++;
            int[] pageIds = new int[pages.Count], contentIds = new int[pages.Count];
            for (int i = 0; i < pages.Count; i++) { pageIds[i] = next++; contentIds[i] = next++; }
            List<Heading> outl = new List<Heading>();
            foreach (Heading h in headings) if (h.Page >= 0) outl.Add(h);
            int[] outIds = new int[outl.Count];
            for (int i = 0; i < outl.Count; i++) outIds[i] = next++;

            using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write))
            {
                Out o = new Out(); o.S = fs;
                o.Raw("%PDF-1.5\n%"); o.Bytes(new byte[] { 0xE2, 0xE3, 0xCF, 0xD3, 0x0A });
                bool hasOut = outl.Count > 0;
                o.Obj(catalog, "<< /Type /Catalog /Pages " + pagesId + " 0 R" + (hasOut ? " /Outlines " + outlines + " 0 R /PageMode /UseOutlines" : "") + " >>");
                StringBuilder kids = new StringBuilder();
                foreach (int id in pageIds) kids.Append(id).Append(" 0 R ");
                o.Obj(pagesId, "<< /Type /Pages /Count " + pages.Count + " /Kids [" + kids.ToString().Trim() + "] >>");
                o.Obj(f1, FontDict("Helvetica", WR));
                o.Obj(f2, FontDict("Helvetica-Bold", WB));
                string date = "D:" + DateTime.Now.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture);
                o.Obj(info, "<< /Title " + Utf16Hex(title ?? "") + " /Producer (Autodoc) /Creator (Autodoc) /CreationDate (" + date + ") >>");

                // outlines (headings as bookmarks)
                if (hasOut)
                {
                    int n = outl.Count;
                    int[] parent = new int[n];
                    int[] stack = new int[] { -1, -1, -1 };
                    for (int i = 0; i < n; i++)
                    {
                        int lv = Math.Max(0, Math.Min(2, outl[i].Level));
                        int par = -1;
                        for (int k = lv - 1; k >= 0; k--) if (stack[k] >= 0) { par = stack[k]; break; }
                        parent[i] = par;
                        stack[lv] = i; for (int k = lv + 1; k < 3; k++) stack[k] = -1;
                    }
                    List<int>[] children = new List<int>[n + 1];
                    for (int i = 0; i <= n; i++) children[i] = new List<int>();
                    for (int i = 0; i < n; i++) children[parent[i] < 0 ? n : parent[i]].Add(i);
                    List<int> top = children[n];
                    o.Obj(outlines, "<< /Type /Outlines /First " + outIds[top[0]] + " 0 R /Last " + outIds[top[top.Count - 1]] + " 0 R /Count " + top.Count + " >>");
                    for (int i = 0; i < n; i++)
                    {
                        List<int> sib = children[parent[i] < 0 ? n : parent[i]];
                        int si = sib.IndexOf(i);
                        StringBuilder d = new StringBuilder("<< /Title " + Utf16Hex(outl[i].Text));
                        d.Append(" /Parent " + (parent[i] < 0 ? outlines : outIds[parent[i]]) + " 0 R");
                        if (si > 0) d.Append(" /Prev " + outIds[sib[si - 1]] + " 0 R");
                        if (si < sib.Count - 1) d.Append(" /Next " + outIds[sib[si + 1]] + " 0 R");
                        List<int> ch = children[i];
                        if (ch.Count > 0) d.Append(" /First " + outIds[ch[0]] + " 0 R /Last " + outIds[ch[ch.Count - 1]] + " 0 R /Count -" + ch.Count);
                        d.Append(" /Dest [" + pageIds[outl[i].Page] + " 0 R /XYZ null " + F(PH - outl[i].Y + 6) + " null] >>");
                        o.Obj(outIds[i], d.ToString());
                    }
                }
                else o.Obj(outlines, "<< /Type /Outlines /Count 0 >>");

                foreach (PdfImage im in images)
                {
                    string d = " /Type /XObject /Subtype /Image /Width " + im.W + " /Height " + im.H + " /ColorSpace " + im.ColorSpace + " /BitsPerComponent 8 /Filter " + im.Filter;
                    if (im.Alpha != null) d += " /SMask " + im.SMaskId + " 0 R";
                    o.Stream(im.Id, d, im.Data);
                    if (im.Alpha != null) o.Stream(im.SMaskId, " /Type /XObject /Subtype /Image /Width " + im.W + " /Height " + im.H + " /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode", im.Alpha);
                }

                StringBuilder xo = new StringBuilder();
                foreach (PdfImage im in images) xo.Append("/" + im.Name + " " + im.Id + " 0 R ");
                string imgRes = xo.ToString();
                foreach (PdfForm fm in forms) xo.Append("/" + fm.Key + " " + fm.Id + " 0 R ");
                string fonts = "/Font << /F1 " + f1 + " 0 R /F2 " + f2 + " 0 R >>";
                foreach (PdfForm fm in forms)
                {
                    StringBuilder fgs = new StringBuilder();
                    foreach (KeyValuePair<string, string> kv in fm.P.GStates) fgs.Append("/" + kv.Key + " " + kv.Value + " ");
                    string fres = "<< " + fonts + (imgRes.Length > 0 ? " /XObject << " + imgRes + ">>" : "") + (fgs.Length > 0 ? " /ExtGState << " + fgs.ToString() + ">>" : "") + " >>";
                    o.Stream(fm.Id, " /Type /XObject /Subtype /Form /BBox [0 0 " + F(fm.P.W) + " " + F(fm.P.H) + "] /Resources " + fres + " /Filter /FlateDecode", Zlib(Encoding.ASCII.GetBytes(fm.P.Raw ?? "")));
                }

                for (int i = 0; i < pages.Count; i++)
                {
                    Page p = pages[i];
                    double pageW = p.W > 0 ? p.W : PW, pageH = p.H > 0 ? p.H : PH;
                    StringBuilder gs = new StringBuilder();
                    foreach (KeyValuePair<string, string> kv in p.GStates) gs.Append("/" + kv.Key + " " + kv.Value + " ");
                    string res = "<< /Font << /F1 " + f1 + " 0 R /F2 " + f2 + " 0 R >>" + (xo.Length > 0 ? " /XObject << " + xo.ToString() + ">>" : "") + (gs.Length > 0 ? " /ExtGState << " + gs.ToString() + ">>" : "") + " >>";
                    StringBuilder c = new StringBuilder();
                    if (p.Raw != null) c.Append(p.Raw);
                    foreach (Op op in p.Ops)
                    {
                        switch (op.Kind)
                        {
                            case 1:
                                c.Append("q ").Append(RGB(op.Color)).Append(" rg ").Append(F(op.X)).Append(' ').Append(F(PH - op.Y - op.H)).Append(' ').Append(F(op.W)).Append(' ').Append(F(op.H)).Append(" re f Q\n");
                                break;
                            case 2:
                                c.Append("q ").Append(RGB(op.Color)).Append(" RG ").Append(F(op.Size)).Append(" w ").Append(F(op.X)).Append(' ').Append(F(PH - op.Y)).Append(" m ").Append(F(op.X + op.W)).Append(' ').Append(F(PH - op.Y - op.H)).Append(" l S Q\n");
                                break;
                            case 3:
                                c.Append("q ").Append(F(op.W)).Append(" 0 0 ").Append(F(op.H)).Append(' ').Append(F(op.X)).Append(' ').Append(F(PH - op.Y - op.H)).Append(" cm /").Append(op.Img.Name).Append(" Do Q\n");
                                break;
                            case 5:
                                c.Append("q ").Append(F(op.W / op.Form.P.W)).Append(" 0 0 ").Append(F(op.H / op.Form.P.H)).Append(' ').Append(F(op.X)).Append(' ').Append(F(PH - op.Y - op.H)).Append(" cm /").Append(op.Form.Key).Append(" Do Q\n");
                                break;
                            case 4:
                                c.Append("q 0.957 0.965 0.976 rg 0.8 0.82 0.85 RG 0.5 w ").Append(F(op.X)).Append(' ').Append(F(PH - op.Y - op.H)).Append(' ').Append(F(op.W)).Append(' ').Append(F(op.H)).Append(" re B Q\n");
                                break;
                            default:
                                c.Append("BT /").Append(op.Bold ? "F2 " : "F1 ").Append(F(op.Size)).Append(" Tf 92 Tz ").Append(RGB(op.Color)).Append(" rg ").Append(F(op.X)).Append(' ').Append(F(PH - op.Y)).Append(" Td ");
                                PdfString(c, op.Text);
                                c.Append(" Tj ET\n");
                                break;
                        }
                    }
                    byte[] content = Zlib(Encoding.ASCII.GetBytes(c.ToString()));
                    o.Stream(contentIds[i], " /Filter /FlateDecode", content);
                    StringBuilder annots = new StringBuilder();
                    foreach (LinkAnn a in p.Links)
                    {
                        string rect = "/Rect [" + F(a.X) + " " + F(pageH - a.Y - a.H) + " " + F(a.X + a.W) + " " + F(pageH - a.Y) + "]";
                        if (a.File != null || a.Uri != null)
                        {
                            StringBuilder fs2 = new StringBuilder();
                            if (a.File != null) { fs2.Append("/A << /S /GoToR /F "); PdfString(fs2, a.File); fs2.Append(" /D [0 /Fit] /NewWindow false >>"); }
                            else { fs2.Append("/A << /S /URI /URI "); PdfString(fs2, a.Uri); fs2.Append(" >>"); }
                            annots.Append("<< /Type /Annot /Subtype /Link /Border [0 0 0] " + rect + " " + fs2.ToString() + " >> ");
                            continue;
                        }
                        if (a.Target < 0 || a.Target >= headings.Count || headings[a.Target].Page < 0) continue;
                        Heading h = headings[a.Target];
                        annots.Append("<< /Type /Annot /Subtype /Link /Border [0 0 0] ").Append(rect)
                              .Append(" /Dest [").Append(pageIds[h.Page]).Append(" 0 R /XYZ null ").Append(F(PH - h.Y + 6)).Append(" null] >> ");
                    }
                    o.Obj(pageIds[i], "<< /Type /Page /Parent " + pagesId + " 0 R /MediaBox [0 0 " + F(pageW) + " " + F(pageH) + "] /Resources " + res + " /Contents " + contentIds[i] + " 0 R" + (annots.Length > 0 ? " /Annots [" + annots.ToString() + "]" : "") + " >>");
                }

                long xref = fs.Position;
                int count = next;
                StringBuilder x = new StringBuilder();
                x.Append("xref\n0 ").Append(count).Append("\n0000000000 65535 f \n");
                for (int i = 1; i < count; i++)
                {
                    long off = i < o.Off.Count ? o.Off[i] : 0;
                    x.Append(off.ToString("D10", CultureInfo.InvariantCulture)).Append(off > 0 ? " 00000 n \n" : " 00000 f \n");
                }
                x.Append("trailer\n<< /Size ").Append(count).Append(" /Root ").Append(catalog).Append(" 0 R /Info ").Append(info).Append(" 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
                o.Raw(x.ToString());
            }
        }

        static string FontDict(string name, int[] w)
        {
            StringBuilder sb = new StringBuilder("<< /Type /Font /Subtype /Type1 /BaseFont /" + name + " /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 255 /Widths [");
            for (int i = 0; i < w.Length; i++) { if (i > 0) sb.Append(' '); sb.Append(w[i]); }
            sb.Append("] >>");
            return sb.ToString();
        }
    }
}

'@

function Initialize-AdPdfNative {
    # Compiles the C# layout code once per session.
    if ('AutodocPdf.DocxPdf' -as [type]) { return }
    $params = @{ TypeDefinition = $script:AdPdfNativeSource; Language = 'CSharp'; ErrorAction = 'Stop' }
    if ($PSVersionTable.PSVersion.Major -lt 6) { $params.ReferencedAssemblies = @('System.Xml', 'System.IO.Compression') }
    Add-Type @params
}

function Convert-AdDocxToPdfNative {
    <#
        Writes a PDF of an Autodoc Word document without Word or LibreOffice.
        Returns $true when the PDF was written.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$DocxPath, [Parameter(Mandatory)][string]$PdfPath)

    if (-not (Test-Path -LiteralPath $DocxPath)) { return $false }
    $dir = Split-Path $PdfPath
    if ($dir -and -not (Test-Path $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }
    Initialize-AdPdfNative
    $docx = (Resolve-Path -LiteralPath $DocxPath).ProviderPath
    $pdf = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($PdfPath)
    $title = [System.IO.Path]::GetFileNameWithoutExtension($docx)
    $pages = [AutodocPdf.DocxPdf]::Convert($docx, $pdf, $title)
    Write-Verbose "PDF written with the built-in writer: $pages pages"
    return (Test-Path -LiteralPath $pdf)
}

function Convert-AdSvgToPdfNative {
    <#
        Writes a PDF of an Autodoc SVG map without a web browser. Returns $true
        when the PDF was written.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SvgPath, [Parameter(Mandatory)][string]$PdfPath)

    if (-not (Test-Path -LiteralPath $SvgPath)) { return $false }
    $dir = Split-Path $PdfPath
    if ($dir -and -not (Test-Path $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }
    Initialize-AdPdfNative
    $svg = (Resolve-Path -LiteralPath $SvgPath).ProviderPath
    $pdf = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($PdfPath)
    [void][AutodocPdf.DocxPdf]::ConvertSvg($svg, $pdf, [System.IO.Path]::GetFileNameWithoutExtension($svg))
    return (Test-Path -LiteralPath $pdf)
}
