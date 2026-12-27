param(
    [switch]$NoGui
)
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# エクスプローラー風のフォルダ選択ダイアログ (IFileOpenDialog / FOS_PICKFOLDERS)
$folderPickerCs = @"
using System;
using System.Runtime.InteropServices;

public class ModernFolderPickerExcel {
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void SHCreateItemFromParsingName(
        string pszPath, IntPtr pbc, [In] ref Guid riid,
        [MarshalAs(UnmanagedType.Interface)] out IShellItem ppv);

    public static string ShowDialog(string title, string initialDir) {
        IFileOpenDialog dlg = (IFileOpenDialog)new FileOpenDialogRCW();
        uint options;
        dlg.GetOptions(out options);
        // FOS_PICKFOLDERS (0x20) | FOS_FORCEFILESYSTEM (0x40) | FOS_PATHMUSTEXIST (0x800)
        dlg.SetOptions(options | 0x20 | 0x40 | 0x800);
        if (!string.IsNullOrEmpty(title)) {
            dlg.SetTitle(title);
        }
        if (!string.IsNullOrEmpty(initialDir) && System.IO.Directory.Exists(initialDir)) {
            Guid shellItemGuid = new Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE");
            IShellItem folderItem;
            try {
                SHCreateItemFromParsingName(initialDir, IntPtr.Zero, ref shellItemGuid, out folderItem);
                dlg.SetFolder(folderItem);
            } catch { }
        }
        int hr = dlg.Show(IntPtr.Zero);
        if (hr != 0) return null;
        IShellItem resultItem;
        dlg.GetResult(out resultItem);
        string path;
        resultItem.GetDisplayName(0x80058000, out path);
        return path;
    }

    [ComImport, ClassInterface(ClassInterfaceType.None), Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")]
    private class FileOpenDialogRCW { }

    [ComImport, Guid("42f85136-db7e-439c-85f1-e4075d135fc8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IFileOpenDialog {
        [PreserveSig] int Show(IntPtr parent);
        void SetFileTypes(uint cFileTypes, IntPtr rgFilterSpec);
        void SetFileTypeIndex(uint iFileType);
        void GetFileTypeIndex(out uint piFileType);
        void Advise(IntPtr pfde, out uint pdwCookie);
        void Unadvise(uint dwCookie);
        void SetOptions(uint fos);
        void GetOptions(out uint pfos);
        void SetDefaultFolder(IShellItem psi);
        void SetFolder(IShellItem psi);
        void GetFolder(out IShellItem ppsi);
        void GetCurrentSelection(out IShellItem ppsi);
        void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string pszName);
        void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string pszTitle);
        void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string pszText);
        void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string pszLabel);
        void GetResult(out IShellItem ppsi);
        void AddPlace(IShellItem psi, int alignment);
        void SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string pszDefaultExtension);
        void Close(int hr);
        void SetClientGuid([In] ref Guid guid);
        void ClearClientData();
        void SetFilter(IntPtr pFilter);
        void GetResults(out IntPtr ppenum);
        void GetSelectedItems(out IntPtr ppsai);
    }

    [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellItem {
        void BindToHandler(IntPtr pbc, [In] ref Guid bhid, [In] ref Guid riid, out IntPtr ppv);
        void GetParent(out IShellItem ppsi);
        void GetDisplayName(uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
        void GetAttributes(uint sfgaoMask, out uint psfgaoAttribs);
        void Compare(IShellItem psi, uint hint, out int piOrder);
    }
}
"@
Add-Type -TypeDefinition $folderPickerCs -Language CSharp

$fastPptxMdCs = @"
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Linq;

public class FastPptxMdResult {
    public string Markdown;
    public int SlideCount;
    public int HiddenSkipped;
    public int ShapeCount;
    public int ChartCount;
    public int SmartArtCount;
}

public class FastPptxMdParser {
    private const double EMU_PER_PT = 12700.0;
    private const string REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static string ShapeHeader = "図形ID,名前,種類,オートシェイプ種別,重なり順,表示状態,親グループID,アンカー種別,左pt,上pt,幅pt,高さpt,回転角度,反転,吹き出し先端X_pt,吹き出し先端Y_pt,テキスト,取り消し線,文字色,フォント,フォントサイズ,太字,塗りつぶし色,枠線色,枠線種別,コネクタ始点接続,コネクタ終点接続,コネクタ矢印,画像参照先,代替テキスト";
    public static string ChartHeader = "グラフID,グラフ名,種類,タイトル,凡例位置,X軸タイトル,Y軸タイトル,アンカー種別,開始セル,終了セル,左pt,上pt,幅pt,高さpt,系列番号,系列名,系列名参照,カテゴリ参照,値参照,カテゴリ値一覧,データ値一覧,データソース補足";

    private class Ctx {
        public ZipArchive Zip;
        public bool IncludeNotes = true;
        public bool IncludeSmartArt = true;
        public bool IncludeShapes = true;
        public bool IncludeHidden = false;
        public int ShapeCount = 0;
        public int ChartCount = 0;
        public int SmartArtCount = 0;
    }

    private class DrawItem {
        public string Id = "";
        public string Name = "";
        public string Kind = "";
        public string Prst = "";
        public int Z = 0;
        public string Visible = "表示";
        public string Parent = "";
        public string Anchor = "slide";
        public double Left = 0;
        public double Top = 0;
        public double Width = 0;
        public double Height = 0;
        public double Rot = 0;
        public string Flip = "";
        public string TipX = "";
        public string TipY = "";
        public string Text = "";
        public string Strike = "なし";
        public string FontColor = "";
        public string Font = "";
        public string FontSize = "";
        public string Bold = "";
        public string Fill = "";
        public string Line = "";
        public string LineStyle = "";
        public string ConnStart = "";
        public string ConnEnd = "";
        public string ConnArrow = "";
        public string ImageTarget = "";
        public string Alt = "";
        public string ChartPath = "";
        public bool FlipH;
        public bool FlipV;
    }

    // グループ内の座標をスライド座標へ変換するための情報
    private class Xform {
        public double OffX, OffY, ExtX, ExtY;
        public double ChOffX, ChOffY, ChExtX, ChExtY;
        public double Rot;
        public bool FlipH, FlipV;
        public Xform Parent;
    }

    private class Rel {
        public string Id;
        public string Type;
        public string Target;
        public bool External;
    }

    // ===== zip / xml helpers =====
    private static ZipArchiveEntry FindEntry(ZipArchive zip, string path) {
        if (string.IsNullOrEmpty(path)) return null;
        string p = path.Replace('\\', '/').TrimStart('/');
        foreach (ZipArchiveEntry e in zip.Entries) {
            if (string.Equals(e.FullName.Replace('\\', '/'), p, StringComparison.OrdinalIgnoreCase)) return e;
        }
        return null;
    }

    private static XmlDocument ReadZipXml(ZipArchive zip, string path) {
        ZipArchiveEntry entry = FindEntry(zip, path);
        if (entry == null) return null;
        using (Stream s = entry.Open()) {
            XmlDocument doc = new XmlDocument();
            doc.PreserveWhitespace = true;
            doc.Load(s);
            return doc;
        }
    }

    private static string ResolveRelTarget(string baseDir, string target) {
        string t = target.Replace('\\', '/');
        if (t.StartsWith("/")) return t.TrimStart('/');
        string combined = string.IsNullOrEmpty(baseDir) ? t : (baseDir.TrimEnd('/') + "/" + t);
        string[] parts = combined.Split('/');
        List<string> stack = new List<string>();
        foreach (string p in parts) {
            if (p == "." || string.IsNullOrEmpty(p)) continue;
            if (p == "..") {
                if (stack.Count > 0) stack.RemoveAt(stack.Count - 1);
            } else {
                stack.Add(p);
            }
        }
        return string.Join("/", stack.ToArray());
    }

    private static List<Rel> ReadRels(ZipArchive zip, string partPath) {
        List<Rel> list = new List<Rel>();
        int slash = partPath.LastIndexOf('/');
        string dir = slash >= 0 ? partPath.Substring(0, slash) : "";
        string file = slash >= 0 ? partPath.Substring(slash + 1) : partPath;
        string relsPath = (dir.Length > 0 ? dir + "/" : "") + "_rels/" + file + ".rels";
        XmlDocument doc = ReadZipXml(zip, relsPath);
        if (doc == null || doc.DocumentElement == null) return list;
        foreach (XmlElement r in ChildElems(doc.DocumentElement)) {
            if (r.LocalName != "Relationship") continue;
            Rel rel = new Rel();
            rel.Id = r.GetAttribute("Id");
            rel.Type = r.GetAttribute("Type");
            rel.External = r.GetAttribute("TargetMode") == "External";
            rel.Target = rel.External ? r.GetAttribute("Target") : ResolveRelTarget(dir, r.GetAttribute("Target"));
            list.Add(rel);
        }
        return list;
    }

    private static Rel FindRel(List<Rel> rels, string id) {
        if (string.IsNullOrEmpty(id)) return null;
        foreach (Rel r in rels) {
            if (r.Id == id) return r;
        }
        return null;
    }

    private static string RelAttr(XmlElement e, string name) {
        if (e == null) return "";
        return e.GetAttribute(name, REL_NS);
    }

    private static List<XmlElement> ChildElems(XmlNode node) {
        if (node == null) return new List<XmlElement>();
        return node.ChildNodes.Cast<XmlNode>().OfType<XmlElement>().ToList();
    }

    private static XmlElement ChildElem(XmlNode node, string localName) {
        foreach (XmlElement e in ChildElems(node)) {
            if (e.LocalName == localName) return e;
        }
        return null;
    }

    private static XmlElement DescElem(XmlNode node, string localName) {
        if (node == null) return null;
        foreach (XmlNode n in node.SelectNodes(".//*")) {
            XmlElement e = n as XmlElement;
            if (e != null && e.LocalName == localName) return e;
        }
        return null;
    }

    private static string Attr(XmlElement e, string name) {
        if (e == null) return "";
        if (e.HasAttribute(name)) return e.GetAttribute(name);
        foreach (XmlAttribute a in e.Attributes) {
            if (a.LocalName == name && a.NamespaceURI != REL_NS) return a.Value;
        }
        return "";
    }

    private static double AttrD(XmlElement e, string name, double def) {
        if (e == null) return def;
        double v;
        if (double.TryParse(Attr(e, name), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return v;
        return def;
    }

    private static bool AttrTrue(XmlElement e, string name) {
        string v = Attr(e, name);
        return v == "1" || v == "true";
    }

    private static string FmtPt(double v) {
        double r = Math.Round(v, 2, MidpointRounding.AwayFromZero);
        if (r == 0) r = 0;
        return r.ToString("0.00", CultureInfo.InvariantCulture);
    }

    private static string FormatColorLabel(string hex) {
        if (string.IsNullOrEmpty(hex)) return "";
        switch (hex) {
            case "#000000": return "黒(#000000)";
            case "#FFFFFF": return "白(#FFFFFF)";
            case "#FF0000": return "赤(#FF0000)";
            case "#0000FF": return "青(#0000FF)";
            case "#008000": return "緑(#008000)";
            case "#FFFF00": return "黄(#FFFF00)";
            default: return hex;
        }
    }

    private static string CsvEscape(string v) {
        if (string.IsNullOrEmpty(v)) return "";
        if (v.IndexOf(',') >= 0 || v.IndexOf('"') >= 0 || v.IndexOf('\r') >= 0 || v.IndexOf('\n') >= 0) {
            return "\"" + v.Replace("\"", "\"\"") + "\"";
        }
        return v;
    }

    private static string CsvRow(string[] fields) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < fields.Length; i++) {
            if (i > 0) sb.Append(',');
            sb.Append(CsvEscape(fields[i]));
        }
        return sb.ToString();
    }

    private static string MdCell(string s) {
        if (s == null) return "";
        return s.Replace("|", "\\|").Replace("\r\n", "<br>").Replace("\r", "<br>").Replace("\n", "<br>").Trim();
    }

    // ===== text =====
    private static string RunText(XmlElement r) {
        StringBuilder sb = new StringBuilder();
        foreach (XmlElement c in ChildElems(r)) {
            string ln = c.LocalName;
            if (ln == "t") sb.Append(c.InnerText);
            else if (ln == "tab") sb.Append(" ");
            else if (ln == "br") sb.Append(" ");
        }
        return sb.ToString();
    }

    private static bool IsStrike(XmlElement rpr) {
        if (rpr == null) return false;
        string s = Attr(rpr, "strike");
        return s == "sngStrike" || s == "dblStrike";
    }

    private static string FormatRun(XmlElement r, Dictionary<string, string> links) {
        string text = RunText(r);
        if (text.Length == 0) return "";
        XmlElement rpr = ChildElem(r, "rPr");
        bool b = AttrTrue(rpr, "b");
        bool i = AttrTrue(rpr, "i");
        bool s = IsStrike(rpr);
        int a = 0;
        while (a < text.Length && text[a] == ' ') a++;
        int z = text.Length;
        while (z > a && text[z - 1] == ' ') z--;
        if (a == text.Length) return text;
        string lead = text.Substring(0, a);
        string trail = text.Substring(z);
        string core = text.Substring(a, z - a);
        if (s) core = "~~" + core + "~~";
        if (b && i) core = "***" + core + "***";
        else if (b) core = "**" + core + "**";
        else if (i) core = "*" + core + "*";
        XmlElement hl = ChildElem(rpr, "hlinkClick");
        if (hl != null) {
            string rid = RelAttr(hl, "id");
            string url = "";
            if (rid.Length > 0 && links != null && links.ContainsKey(rid)) url = links[rid];
            if (url.Length > 0) core = "[" + core + "](" + url + ")";
        }
        return lead + core + trail;
    }

    private static string ParagraphInline(XmlElement p, Dictionary<string, string> links) {
        StringBuilder sb = new StringBuilder();
        foreach (XmlElement c in ChildElems(p)) {
            string ln = c.LocalName;
            if (ln == "r") sb.Append(FormatRun(c, links));
            else if (ln == "fld") {
                StringBuilder t = new StringBuilder();
                foreach (XmlElement x in ChildElems(c)) {
                    if (x.LocalName == "t") t.Append(x.InnerText);
                }
                sb.Append(t.ToString());
            } else if (ln == "br") sb.Append(" ");
        }
        return sb.ToString().Trim();
    }

    private static string PlainParagraphs(XmlElement txBody) {
        if (txBody == null) return "";
        List<string> parts = new List<string>();
        foreach (XmlElement p in ChildElems(txBody)) {
            if (p.LocalName != "p") continue;
            StringBuilder ps = new StringBuilder();
            foreach (XmlElement c in ChildElems(p)) {
                if (c.LocalName == "r" || c.LocalName == "fld") ps.Append(RunText(c));
                else if (c.LocalName == "br") ps.Append(" ");
            }
            parts.Add(ps.ToString().Trim());
        }
        while (parts.Count > 0 && parts[parts.Count - 1].Length == 0) parts.RemoveAt(parts.Count - 1);
        return string.Join(" ", parts.ToArray()).Trim();
    }

    private static Dictionary<string, string> HyperlinkMap(List<Rel> rels) {
        Dictionary<string, string> m = new Dictionary<string, string>();
        foreach (Rel r in rels) {
            if (r.Type.EndsWith("/hyperlink")) m[r.Id] = r.Target;
        }
        return m;
    }

    private static string PlaceholderType(XmlElement sp) {
        XmlElement nv = null;
        foreach (XmlElement c in ChildElems(sp)) {
            if (c.LocalName.StartsWith("nv") && c.LocalName.EndsWith("Pr")) { nv = c; break; }
        }
        XmlElement nvPr = ChildElem(nv, "nvPr");
        XmlElement ph = ChildElem(nvPr, "ph");
        if (ph == null) return null;
        string t = Attr(ph, "type");
        return t.Length == 0 ? "body" : t;
    }

    private static bool IsTitleType(string ph) {
        return ph == "title" || ph == "ctrTitle";
    }

    private static bool IsSkippedPlaceholder(string ph) {
        return ph == "dt" || ph == "ftr" || ph == "sldNum" || ph == "sldImg" || ph == "hdr";
    }

    // 箇条書きの段落を Markdown の行にする
    private static List<string> TextBodyLines(XmlElement txBody, Dictionary<string, string> links, bool placeholderBullets) {
        List<string> lines = new List<string>();
        if (txBody == null) return lines;
        Dictionary<int, int> counters = new Dictionary<int, int>();
        foreach (XmlElement p in ChildElems(txBody)) {
            if (p.LocalName != "p") continue;
            string text = ParagraphInline(p, links);
            if (text.Length == 0) continue;
            XmlElement ppr = ChildElem(p, "pPr");
            int lvl = 0;
            int lv;
            if (ppr != null && int.TryParse(Attr(ppr, "lvl"), NumberStyles.Integer, CultureInfo.InvariantCulture, out lv)) lvl = lv;
            bool buNone = ChildElem(ppr, "buNone") != null;
            XmlElement buChar = ChildElem(ppr, "buChar");
            XmlElement buAuto = ChildElem(ppr, "buAutoNum");
            bool bullet = false;
            if (!buNone) {
                if (buChar != null || buAuto != null) bullet = true;
                else if (placeholderBullets) bullet = true;
            }
            string indent = new string(' ', lvl * 2);
            if (bullet && buAuto != null) {
                int startAt = 1;
                int sv;
                if (int.TryParse(Attr(buAuto, "startAt"), NumberStyles.Integer, CultureInfo.InvariantCulture, out sv)) startAt = sv;
                int cur;
                if (!counters.TryGetValue(lvl, out cur)) cur = startAt;
                counters[lvl] = cur + 1;
                lines.Add(indent + cur.ToString(CultureInfo.InvariantCulture) + ". " + text);
            } else if (bullet) {
                lines.Add(indent + "- " + text);
            } else {
                lines.Add(text);
            }
        }
        return lines;
    }

    // ===== tables =====
    private static string TableMarkdown(XmlElement tbl, Dictionary<string, string> links) {
        List<List<string>> rows = new List<List<string>>();
        foreach (XmlElement tr in ChildElems(tbl)) {
            if (tr.LocalName != "tr") continue;
            List<string> cells = new List<string>();
            foreach (XmlElement tc in ChildElems(tr)) {
                if (tc.LocalName != "tc") continue;
                XmlElement tx = ChildElem(tc, "txBody");
                List<string> parts = new List<string>();
                if (tx != null) {
                    foreach (XmlElement p in ChildElems(tx)) {
                        if (p.LocalName == "p") parts.Add(ParagraphInline(p, links));
                    }
                }
                while (parts.Count > 0 && parts[parts.Count - 1].Length == 0) parts.RemoveAt(parts.Count - 1);
                cells.Add(MdCell(string.Join("<br>", parts.ToArray())));
            }
            rows.Add(cells);
        }
        if (rows.Count == 0) return "";
        int cols = 0;
        foreach (List<string> r in rows) cols = Math.Max(cols, r.Count);
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < rows.Count; i++) {
            sb.Append("|");
            for (int c = 0; c < cols; c++) {
                sb.Append(" ").Append(c < rows[i].Count ? rows[i][c] : "").Append(" |");
            }
            sb.Append("\r\n");
            if (i == 0) {
                sb.Append("|");
                for (int c = 0; c < cols; c++) sb.Append(" --- |");
                sb.Append("\r\n");
            }
        }
        return sb.ToString().TrimEnd('\r', '\n');
    }

    // ===== drawing properties =====
    private static string SolidColor(XmlElement solidFill) {
        if (solidFill == null) return "";
        XmlElement c = ChildElems(solidFill).FirstOrDefault();
        if (c == null) return "";
        if (c.LocalName == "srgbClr") return "#" + c.GetAttribute("val").ToUpperInvariant();
        if (c.LocalName == "sysClr" && c.HasAttribute("lastClr")) return "#" + c.GetAttribute("lastClr").ToUpperInvariant();
        if (c.LocalName == "schemeClr") return "テーマ:" + c.GetAttribute("val");
        return "";
    }

    private static Dictionary<string, double> ReadAdj(XmlElement geom) {
        Dictionary<string, double> m = new Dictionary<string, double>();
        XmlElement av = ChildElem(geom, "avLst");
        if (av == null) return m;
        foreach (XmlElement g in ChildElems(av)) {
            if (g.LocalName != "gd") continue;
            string fmla = g.GetAttribute("fmla");
            if (fmla != null && fmla.StartsWith("val ")) {
                double v;
                if (double.TryParse(fmla.Substring(4).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) m[g.GetAttribute("name")] = v;
            }
        }
        return m;
    }

    private static bool TryCalloutTip(string prst, XmlElement geom, double left, double top, double w, double h, bool fh, bool fv, double rot, out double tx, out double ty) {
        tx = 0; ty = 0;
        if (string.IsNullOrEmpty(prst)) return false;
        Dictionary<string, double> am = ReadAdj(geom);
        string[] wedge = new string[] { "wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout", "cloudCallout" };
        if (wedge.Contains(prst)) {
            double a1 = am.ContainsKey("adj1") ? am["adj1"] : -20833;
            double a2 = am.ContainsKey("adj2") ? am["adj2"] : 62500;
            tx = left + w / 2 + w * a1 / 100000.0;
            ty = top + h / 2 + h * a2 / 100000.0;
        } else {
            int iy, ix;
            double dy, dx;
            if (prst.EndsWith("Callout1") || prst == "callout1") { iy = 3; ix = 4; dy = 18750; dx = -8333; }
            else if (prst.EndsWith("Callout2") || prst == "callout2") { iy = 5; ix = 6; dy = 18750; dx = -16667; }
            else if (prst.EndsWith("Callout3") || prst == "callout3") { iy = 7; ix = 8; dy = 18750; dx = -16667; }
            else return false;
            string ky = "adj" + iy.ToString(CultureInfo.InvariantCulture);
            string kx = "adj" + ix.ToString(CultureInfo.InvariantCulture);
            tx = left + w * (am.ContainsKey(kx) ? am[kx] : dx) / 100000.0;
            ty = top + h * (am.ContainsKey(ky) ? am[ky] : dy) / 100000.0;
        }
        double cx = left + w / 2, cy = top + h / 2;
        if (fh) tx = 2 * cx - tx;
        if (fv) ty = 2 * cy - ty;
        if (rot != 0) {
            double rad = rot * Math.PI / 180.0;
            double ddx = tx - cx, ddy = ty - cy;
            double nx = cx + ddx * Math.Cos(rad) - ddy * Math.Sin(rad);
            double ny = cy + ddx * Math.Sin(rad) + ddy * Math.Cos(rad);
            tx = nx; ty = ny;
        }
        return true;
    }

    private static void ShapeText(XmlElement txBody, DrawItem d) {
        if (txBody == null) return;
        List<string> paras = new List<string>();
        int total = 0, struck = 0;
        string color = "", font = "", size = "", bold = "";
        bool first = true;
        foreach (XmlElement p in ChildElems(txBody)) {
            if (p.LocalName != "p") continue;
            StringBuilder ps = new StringBuilder();
            foreach (XmlElement r in ChildElems(p)) {
                if (r.LocalName != "r" && r.LocalName != "fld") continue;
                string t = RunText(r);
                ps.Append(t);
                if (t.Length == 0) continue;
                XmlElement rpr = ChildElem(r, "rPr");
                total += t.Length;
                if (IsStrike(rpr)) struck += t.Length;
                if (first) {
                    first = false;
                    string sc = SolidColor(ChildElem(rpr, "solidFill"));
                    if (sc.StartsWith("#")) color = sc;
                    XmlElement latin = ChildElem(rpr, "latin");
                    XmlElement ea = ChildElem(rpr, "ea");
                    if (ea != null) font = Attr(ea, "typeface");
                    if (font.Length == 0 && latin != null) font = Attr(latin, "typeface");
                    double sv;
                    if (rpr != null && double.TryParse(Attr(rpr, "sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out sv)) size = (sv / 100.0).ToString("0.##", CultureInfo.InvariantCulture);
                    bold = AttrTrue(rpr, "b") ? "あり" : "なし";
                }
            }
            paras.Add(ps.ToString());
        }
        while (paras.Count > 0 && paras[paras.Count - 1].Length == 0) paras.RemoveAt(paras.Count - 1);
        d.Text = string.Join("\n", paras.ToArray());
        if (total == 0 || struck == 0) d.Strike = "なし";
        else if (struck == total) d.Strike = "あり";
        else d.Strike = "一部あり";
        d.FontColor = FormatColorLabel(color);
        d.Font = font;
        d.FontSize = size;
        d.Bold = bold;
    }

    private static void MapPoint(Xform g, ref double x, ref double y) {
        if (g == null) return;
        double sx = g.ChExtX != 0 ? g.ExtX / g.ChExtX : 1;
        double sy = g.ChExtY != 0 ? g.ExtY / g.ChExtY : 1;
        double nx = g.OffX + (x - g.ChOffX) * sx;
        double ny = g.OffY + (y - g.ChOffY) * sy;
        double cx = g.OffX + g.ExtX / 2, cy = g.OffY + g.ExtY / 2;
        if (g.FlipH) nx = 2 * cx - nx;
        if (g.FlipV) ny = 2 * cy - ny;
        if (g.Rot != 0) {
            double rad = g.Rot * Math.PI / 180.0;
            double dx = nx - cx, dy = ny - cy;
            double rx = cx + dx * Math.Cos(rad) - dy * Math.Sin(rad);
            double ry = cy + dx * Math.Sin(rad) + dy * Math.Cos(rad);
            nx = rx; ny = ry;
        }
        x = nx; y = ny;
        MapPoint(g.Parent, ref x, ref y);
    }

    private static void MapSize(Xform g, ref double w, ref double h) {
        if (g == null) return;
        double sx = g.ChExtX != 0 ? g.ExtX / g.ChExtX : 1;
        double sy = g.ChExtY != 0 ? g.ExtY / g.ChExtY : 1;
        w = w * sx;
        h = h * sy;
        MapSize(g.Parent, ref w, ref h);
    }

    private static XmlElement XfrmOf(XmlElement el) {
        if (el.LocalName == "graphicFrame") return ChildElem(el, "xfrm");
        if (el.LocalName == "grpSp") return ChildElem(ChildElem(el, "grpSpPr"), "xfrm");
        return ChildElem(ChildElem(el, "spPr"), "xfrm");
    }

    private static void ReadBox(XmlElement el, Xform parent, DrawItem d) {
        XmlElement xfrm = XfrmOf(el);
        if (xfrm == null) return;
        XmlElement off = ChildElem(xfrm, "off");
        XmlElement ext = ChildElem(xfrm, "ext");
        double x = AttrD(off, "x", 0), y = AttrD(off, "y", 0);
        double w = AttrD(ext, "cx", 0), h = AttrD(ext, "cy", 0);
        d.Rot = AttrD(xfrm, "rot", 0) / 60000.0;
        bool fh = AttrTrue(xfrm, "flipH");
        bool fv = AttrTrue(xfrm, "flipV");
        d.FlipH = fh; d.FlipV = fv;
        d.Flip = (fh && fv) ? "水平・垂直" : fh ? "水平" : fv ? "垂直" : "";
        if (parent != null) {
            double x2 = x + w, y2 = y + h;
            MapPoint(parent, ref x, ref y);
            MapPoint(parent, ref x2, ref y2);
            d.Left = Math.Min(x, x2) / EMU_PER_PT;
            d.Top = Math.Min(y, y2) / EMU_PER_PT;
            MapSize(parent, ref w, ref h);
            d.Width = w / EMU_PER_PT;
            d.Height = h / EMU_PER_PT;
            Xform g = parent;
            while (g != null) {
                d.Rot += g.Rot;
                if (g.FlipH) d.FlipH = !d.FlipH;
                if (g.FlipV) d.FlipV = !d.FlipV;
                g = g.Parent;
            }
            d.Flip = (d.FlipH && d.FlipV) ? "水平・垂直" : d.FlipH ? "水平" : d.FlipV ? "垂直" : "";
        } else {
            d.Left = x / EMU_PER_PT;
            d.Top = y / EMU_PER_PT;
            d.Width = w / EMU_PER_PT;
            d.Height = h / EMU_PER_PT;
        }
    }

    private static Xform ReadGroupXform(XmlElement grp, Xform parent) {
        Xform g = new Xform();
        g.Parent = parent;
        XmlElement xfrm = ChildElem(ChildElem(grp, "grpSpPr"), "xfrm");
        if (xfrm == null) return g;
        XmlElement off = ChildElem(xfrm, "off");
        XmlElement ext = ChildElem(xfrm, "ext");
        XmlElement chOff = ChildElem(xfrm, "chOff");
        XmlElement chExt = ChildElem(xfrm, "chExt");
        g.OffX = AttrD(off, "x", 0); g.OffY = AttrD(off, "y", 0);
        g.ExtX = AttrD(ext, "cx", 0); g.ExtY = AttrD(ext, "cy", 0);
        g.ChOffX = chOff != null ? AttrD(chOff, "x", 0) : g.OffX;
        g.ChOffY = chOff != null ? AttrD(chOff, "y", 0) : g.OffY;
        g.ChExtX = chExt != null ? AttrD(chExt, "cx", g.ExtX) : g.ExtX;
        g.ChExtY = chExt != null ? AttrD(chExt, "cy", g.ExtY) : g.ExtY;
        g.Rot = AttrD(xfrm, "rot", 0) / 60000.0;
        g.FlipH = AttrTrue(xfrm, "flipH");
        g.FlipV = AttrTrue(xfrm, "flipV");
        return g;
    }

    private static void FillShapeProps(XmlElement spPr, DrawItem d) {
        if (spPr == null) return;
        XmlElement geom = ChildElem(spPr, "prstGeom");
        if (geom != null) d.Prst = Attr(geom, "prst");
        else if (ChildElem(spPr, "custGeom") != null) d.Prst = "custGeom";
        XmlElement solid = ChildElem(spPr, "solidFill");
        if (solid != null) d.Fill = FormatColorLabel(SolidColor(solid));
        else if (ChildElem(spPr, "noFill") != null) d.Fill = "なし";
        XmlElement ln = ChildElem(spPr, "ln");
        if (ln != null) {
            if (ChildElem(ln, "noFill") != null) d.Line = "なし";
            else d.Line = FormatColorLabel(SolidColor(ChildElem(ln, "solidFill")));
            XmlElement dash = ChildElem(ln, "prstDash");
            d.LineStyle = dash != null ? Attr(dash, "val") : "solid";
        }
        double tx, ty;
        if (TryCalloutTip(d.Prst, geom, d.Left, d.Top, d.Width, d.Height, d.FlipH, d.FlipV, d.Rot, out tx, out ty)) {
            d.TipX = FmtPt(tx);
            d.TipY = FmtPt(ty);
        }
    }

    private static XmlElement NvPrContainer(XmlElement el) {
        foreach (XmlElement c in ChildElems(el)) {
            if (c.LocalName.StartsWith("nv") && c.LocalName.EndsWith("Pr")) return c;
        }
        return null;
    }

    private static void ReadNv(XmlElement el, DrawItem d) {
        XmlElement cnv = ChildElem(NvPrContainer(el), "cNvPr");
        if (cnv == null) return;
        d.Id = Attr(cnv, "id");
        d.Name = Attr(cnv, "name");
        d.Alt = Attr(cnv, "descr");
        if (AttrTrue(cnv, "hidden")) d.Visible = "非表示";
    }

    private static string ArrowLabel(XmlElement ln, string child) {
        XmlElement e = ChildElem(ln, child);
        if (e == null) return "";
        string t = Attr(e, "type");
        if (t.Length == 0 || t == "none") return "";
        return t;
    }

    private static void ReadConnector(XmlElement cxn, DrawItem d) {
        XmlElement nv = ChildElem(NvPrContainer(cxn), "cNvCxnSpPr");
        XmlElement st = ChildElem(nv, "stCxn");
        XmlElement en = ChildElem(nv, "endCxn");
        if (st != null) d.ConnStart = Attr(st, "id");
        if (en != null) d.ConnEnd = Attr(en, "id");
        XmlElement ln = ChildElem(ChildElem(cxn, "spPr"), "ln");
        string head = ArrowLabel(ln, "headEnd");
        string tail = ArrowLabel(ln, "tailEnd");
        List<string> parts = new List<string>();
        if (head.Length > 0) parts.Add("始点:" + head);
        if (tail.Length > 0) parts.Add("終点:" + tail);
        d.ConnArrow = parts.Count > 0 ? string.Join(" / ", parts.ToArray()) : "なし";
    }

    private static string ShapeRow(DrawItem d) {
        return CsvRow(new string[] {
            d.Id, d.Name, d.Kind, d.Prst, d.Z.ToString(CultureInfo.InvariantCulture), d.Visible, d.Parent, d.Anchor,
            FmtPt(d.Left), FmtPt(d.Top), FmtPt(d.Width), FmtPt(d.Height),
            d.Rot == 0 ? "0" : FmtPt(d.Rot), d.Flip, d.TipX, d.TipY,
            d.Text, d.Strike, d.FontColor, d.Font, d.FontSize, d.Bold, d.Fill, d.Line, d.LineStyle,
            d.ConnStart, d.ConnEnd, d.ConnArrow, d.ImageTarget, d.Alt
        });
    }

    // ===== charts =====
    private static string ChartTypeLabel(XmlElement typeEl) {
        string t = typeEl.LocalName;
        if (t == "barChart" || t == "bar3DChart") {
            XmlElement bd = ChildElem(typeEl, "barDir");
            bool isBar = bd != null && bd.GetAttribute("val") == "bar";
            string nm = isBar ? "横棒グラフ" : "縦棒グラフ";
            if (t == "bar3DChart") nm += "（3D）";
            return nm;
        }
        switch (t) {
            case "lineChart": return "折れ線グラフ";
            case "line3DChart": return "折れ線グラフ（3D）";
            case "pieChart": return "円グラフ";
            case "pie3DChart": return "円グラフ（3D）";
            case "ofPieChart": return "円グラフ";
            case "scatterChart": return "散布図";
            case "areaChart": return "面グラフ";
            case "area3DChart": return "面グラフ（3D）";
            case "doughnutChart": return "ドーナツグラフ";
            case "radarChart": return "レーダーチャート";
            case "bubbleChart": return "バブルチャート";
            default: return t;
        }
    }

    private static string LegendPosLabel(string v) {
        switch (v) {
            case "b": return "下";
            case "t": return "上";
            case "l": return "左";
            case "r": return "右";
            case "tr": return "右上";
            default: return v;
        }
    }

    private static string ChartTitleText(XmlElement titleEl) {
        if (titleEl == null) return "";
        List<string> parts = titleEl.SelectNodes(".//*").Cast<XmlNode>().OfType<XmlElement>().Where(e => e.LocalName == "t").Select(e => e.InnerText).ToList();
        if (parts.Count > 0) return string.Join("", parts.ToArray());
        XmlElement v = DescElem(titleEl, "v");
        return v != null ? v.InnerText : "";
    }

    private static string ChartFormula(XmlElement holder) {
        if (holder == null) return "";
        XmlElement f = DescElem(holder, "f");
        return f != null ? f.InnerText.Trim() : "";
    }

    private static string ChartCacheJoined(XmlElement holder) {
        if (holder == null) return "";
        XmlElement cache = null;
        foreach (XmlElement c in holder.SelectNodes(".//*").Cast<XmlNode>().OfType<XmlElement>()) {
            string ln = c.LocalName;
            if (ln == "strCache" || ln == "numCache" || ln == "multiLvlStrCache") { cache = c; break; }
        }
        if (cache == null) {
            foreach (XmlElement c in ChildElems(holder)) {
                if (c.LocalName == "strLit" || c.LocalName == "numLit") { cache = c; break; }
            }
        }
        if (cache == null) return "";
        List<KeyValuePair<int, string>> pts = new List<KeyValuePair<int, string>>();
        int seq = 0;
        foreach (XmlElement pt in cache.SelectNodes(".//*").Cast<XmlNode>().OfType<XmlElement>().Where(e => e.LocalName == "pt")) {
            int idx = seq;
            int parsed;
            if (int.TryParse(pt.GetAttribute("idx"), NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed)) idx = parsed;
            XmlElement v = ChildElem(pt, "v");
            pts.Add(new KeyValuePair<int, string>(idx, v != null ? v.InnerText : ""));
            seq++;
        }
        pts = pts.OrderBy(p => p.Key).ToList();
        return string.Join("; ", pts.Select(p => p.Value).ToArray());
    }

    private static List<string> ChartRows(Ctx ctx, DrawItem item) {
        List<string> rows = new List<string>();
        XmlDocument cDoc = string.IsNullOrEmpty(item.ChartPath) ? null : ReadZipXml(ctx.Zip, item.ChartPath);
        string title = "", legend = "", xt = "", yt = "", kind = "";
        List<XmlElement> types = new List<XmlElement>();
        if (cDoc != null && cDoc.DocumentElement != null) {
            XmlElement chart = ChildElem(cDoc.DocumentElement, "chart");
            if (chart != null) {
                title = ChartTitleText(ChildElem(chart, "title"));
                XmlElement leg = ChildElem(chart, "legend");
                if (leg != null) {
                    XmlElement lp = ChildElem(leg, "legendPos");
                    legend = LegendPosLabel(lp != null && lp.HasAttribute("val") ? lp.GetAttribute("val") : "r");
                }
                XmlElement plot = ChildElem(chart, "plotArea");
                types = ChildElems(plot).Where(e => e.LocalName.EndsWith("Chart")).ToList();
                List<string> names = new List<string>();
                foreach (XmlElement te in types) {
                    string lab = ChartTypeLabel(te);
                    if (!names.Contains(lab)) names.Add(lab);
                }
                kind = string.Join("+", names.ToArray());
                List<XmlElement> axes = ChildElems(plot).Where(e => e.LocalName == "catAx" || e.LocalName == "valAx" || e.LocalName == "dateAx" || e.LocalName == "serAx").ToList();
                bool xyAll = types.Count > 0 && types.All(e => e.LocalName == "scatterChart" || e.LocalName == "bubbleChart");
                if (xyAll) {
                    List<XmlElement> vaxes = axes.Where(e => e.LocalName == "valAx").ToList();
                    if (vaxes.Count >= 1) xt = ChartTitleText(ChildElem(vaxes[0], "title"));
                    if (vaxes.Count >= 2) yt = ChartTitleText(ChildElem(vaxes[1], "title"));
                } else {
                    foreach (XmlElement ax in axes) {
                        if (ax.LocalName == "catAx" || ax.LocalName == "dateAx") xt = ChartTitleText(ChildElem(ax, "title"));
                        else if (ax.LocalName == "valAx" && yt.Length == 0) yt = ChartTitleText(ChildElem(ax, "title"));
                    }
                }
            }
        }
        string[] head = new string[] {
            item.Id, item.Name, kind, title, legend, xt, yt, "slide", "", "",
            FmtPt(item.Left), FmtPt(item.Top), FmtPt(item.Width), FmtPt(item.Height)
        };
        int serCount = 0;
        foreach (XmlElement te in types) serCount += ChildElems(te).Count(e => e.LocalName == "ser");
        if (serCount == 0) {
            List<string> empty = new List<string>(head);
            empty.AddRange(new string[] { "", "", "", "", "", "", "", "" });
            rows.Add(CsvRow(empty.ToArray()));
            return rows;
        }
        int serNo = 0;
        foreach (XmlElement te in types) {
            bool isXY = te.LocalName == "scatterChart" || te.LocalName == "bubbleChart";
            foreach (XmlElement ser in ChildElems(te).Where(e => e.LocalName == "ser")) {
                serNo++;
                string serName = "", serNameRef = "";
                XmlElement tx = ChildElem(ser, "tx");
                if (tx != null) {
                    XmlElement sref = ChildElem(tx, "strRef");
                    if (sref != null) {
                        XmlElement fe = ChildElem(sref, "f");
                        serNameRef = fe != null ? fe.InnerText.Trim() : "";
                        XmlElement cache = ChildElem(sref, "strCache");
                        XmlElement v = cache != null ? DescElem(cache, "v") : null;
                        serName = v != null ? v.InnerText : "";
                    } else {
                        XmlElement v = ChildElem(tx, "v");
                        serName = v != null ? v.InnerText : "";
                    }
                }
                string catRef, valRef, catVals, valVals, note = "";
                if (isXY) {
                    XmlElement xh = ChildElem(ser, "xVal");
                    XmlElement yh = ChildElem(ser, "yVal");
                    catRef = ChartFormula(xh); valRef = ChartFormula(yh);
                    catVals = ChartCacheJoined(xh); valVals = ChartCacheJoined(yh);
                    note = te.LocalName == "bubbleChart" ? "バブルチャート: カテゴリ参照=X値参照, 値参照=Y値参照" : "散布図: カテゴリ参照=X値参照, 値参照=Y値参照";
                } else {
                    XmlElement ch = ChildElem(ser, "cat");
                    XmlElement vh = ChildElem(ser, "val");
                    catRef = ChartFormula(ch); valRef = ChartFormula(vh);
                    catVals = ChartCacheJoined(ch); valVals = ChartCacheJoined(vh);
                }
                bool noCache = (catRef.Length > 0 && catVals.Length == 0) || (valRef.Length > 0 && valVals.Length == 0);
                if (noCache) note = note.Length > 0 ? note + " / キャッシュ値なし" : "キャッシュ値なし";
                List<string> row = new List<string>(head);
                row.AddRange(new string[] { serNo.ToString(CultureInfo.InvariantCulture), serName, serNameRef, catRef, valRef, catVals, valVals, note });
                rows.Add(CsvRow(row.ToArray()));
            }
        }
        return rows;
    }

    private static string Fence(string body) {
        string fence = new string((char)96, 3);
        while (body.Contains(fence)) fence += (char)96;
        return fence;
    }

    private static void AppendCsvBlock(StringBuilder sb, string heading, string header, List<string> rows) {
        if (rows.Count == 0) return;
        string body = header + "\r\n" + string.Join("\r\n", rows.ToArray());
        string fence = Fence(body);
        sb.Append(heading).Append("\r\n\r\n");
        sb.Append(fence).Append("csv\r\n");
        sb.Append(body).Append("\r\n");
        sb.Append(fence).Append("\r\n\r\n");
    }

    // ===== SmartArt =====
    private static void SmartArtLines(XmlDocument data, List<string> lines) {
        if (data == null || data.DocumentElement == null) return;
        XmlElement ptLst = ChildElem(data.DocumentElement, "ptLst");
        XmlElement cxnLst = ChildElem(data.DocumentElement, "cxnLst");
        Dictionary<string, string> texts = new Dictionary<string, string>();
        List<string> order = new List<string>();
        string docId = "";
        foreach (XmlElement pt in ChildElems(ptLst)) {
            if (pt.LocalName != "pt") continue;
            string type = Attr(pt, "type");
            string id = Attr(pt, "modelId");
            if (type == "doc") { docId = id; continue; }
            if (type == "parTrans" || type == "sibTrans" || type == "pres") continue;
            StringBuilder t = new StringBuilder();
            XmlElement tb = ChildElem(pt, "t");
            if (tb != null) {
                bool firstP = true;
                foreach (XmlElement p in ChildElems(tb)) {
                    if (p.LocalName != "p") continue;
                    StringBuilder ps = new StringBuilder();
                    foreach (XmlElement r in ChildElems(p)) {
                        if (r.LocalName == "r" || r.LocalName == "fld") ps.Append(RunText(r));
                    }
                    if (!firstP && ps.Length > 0) t.Append(" ");
                    t.Append(ps.ToString().Trim());
                    firstP = false;
                }
            }
            texts[id] = t.ToString().Trim();
            order.Add(id);
        }
        Dictionary<string, List<KeyValuePair<int, string>>> children = new Dictionary<string, List<KeyValuePair<int, string>>>();
        HashSet<string> hasParent = new HashSet<string>();
        foreach (XmlElement cxn in ChildElems(cxnLst)) {
            if (cxn.LocalName != "cxn") continue;
            string type = Attr(cxn, "type");
            if (type.Length > 0 && type != "parOf") continue;
            string src = Attr(cxn, "srcId");
            string dest = Attr(cxn, "destId");
            if (!texts.ContainsKey(dest)) continue;
            int ord = 0;
            int ov;
            if (int.TryParse(Attr(cxn, "srcOrd"), NumberStyles.Integer, CultureInfo.InvariantCulture, out ov)) ord = ov;
            if (!children.ContainsKey(src)) children[src] = new List<KeyValuePair<int, string>>();
            children[src].Add(new KeyValuePair<int, string>(ord, dest));
            hasParent.Add(dest);
        }
        List<string> roots = new List<string>();
        if (docId.Length > 0 && children.ContainsKey(docId)) {
            foreach (KeyValuePair<int, string> kv in children[docId].OrderBy(k => k.Key)) roots.Add(kv.Value);
        }
        foreach (string id in order) {
            if (!hasParent.Contains(id) && !roots.Contains(id)) roots.Add(id);
        }
        HashSet<string> visited = new HashSet<string>();
        foreach (string r in roots) AppendSmartArtNode(r, 0, texts, children, visited, lines);
        foreach (string id in order) {
            if (!visited.Contains(id)) AppendSmartArtNode(id, 0, texts, children, visited, lines);
        }
    }

    private static void AppendSmartArtNode(string id, int depth, Dictionary<string, string> texts, Dictionary<string, List<KeyValuePair<int, string>>> children, HashSet<string> visited, List<string> lines) {
        if (visited.Contains(id) || depth > 50) return;
        visited.Add(id);
        string t = texts.ContainsKey(id) ? texts[id] : "";
        if (t.Length > 0) lines.Add(new string(' ', depth * 2) + "- " + t);
        if (children.ContainsKey(id)) {
            int childDepth = t.Length > 0 ? depth + 1 : depth;
            foreach (KeyValuePair<int, string> kv in children[id].OrderBy(k => k.Key)) {
                AppendSmartArtNode(kv.Value, childDepth, texts, children, visited, lines);
            }
        }
    }

    // ===== slide walk =====
    private class SlideOut {
        public string Title = "";
        public List<string> Body = new List<string>();
        public List<string> SmartArt = new List<string>();
        public List<DrawItem> Shapes = new List<DrawItem>();
        public List<DrawItem> Charts = new List<DrawItem>();
        public int Z = 0;
    }

    private static void WalkTree(Ctx ctx, XmlElement container, Xform parent, string parentId, List<Rel> rels, Dictionary<string, string> links, SlideOut so) {
        foreach (XmlElement el in ChildElems(container)) {
            string ln = el.LocalName;
            if (ln == "AlternateContent") {
                XmlElement choice = ChildElem(el, "Choice");
                if (choice == null) choice = ChildElem(el, "Fallback");
                if (choice != null) WalkTree(ctx, choice, parent, parentId, rels, links, so);
                continue;
            }
            if (ln == "sp") {
                string ph = PlaceholderType(el);
                if (IsSkippedPlaceholder(ph)) continue;
                XmlElement tx = ChildElem(el, "txBody");
                if (IsTitleType(ph)) {
                    if (so.Title.Length == 0) so.Title = PlainParagraphs(tx);
                    continue;
                }
                XmlElement cNvSpPr = ChildElem(ChildElem(el, "nvSpPr"), "cNvSpPr");
                bool txBox = cNvSpPr != null && AttrTrue(cNvSpPr, "txBox");
                if (ph != null) {
                    bool bullets = ph == "body" || ph == "obj" || ph == "subTitle";
                    // サブタイトルは箇条書き記号が明示されているときだけ箇条書きにする
                    if (ph == "subTitle") bullets = false;
                    List<string> lines = TextBodyLines(tx, links, bullets);
                    if (ph == "subTitle") {
                        // 明示の箇条書きがあれば反映
                        lines = TextBodyLinesSubtitle(tx, links);
                    }
                    so.Body.AddRange(lines);
                    continue;
                }
                if (txBox) so.Body.AddRange(TextBodyLines(tx, links, false));
                DrawItem d = new DrawItem();
                so.Z++;
                d.Z = so.Z;
                d.Parent = parentId;
                ReadNv(el, d);
                ReadBox(el, parent, d);
                d.Kind = txBox ? "テキストボックス" : "オートシェイプ";
                FillShapeProps(ChildElem(el, "spPr"), d);
                ShapeText(tx, d);
                so.Shapes.Add(d);
            } else if (ln == "cxnSp") {
                DrawItem d = new DrawItem();
                so.Z++;
                d.Z = so.Z;
                d.Parent = parentId;
                d.Kind = "コネクタ";
                ReadNv(el, d);
                ReadBox(el, parent, d);
                FillShapeProps(ChildElem(el, "spPr"), d);
                ReadConnector(el, d);
                so.Shapes.Add(d);
            } else if (ln == "pic") {
                DrawItem d = new DrawItem();
                so.Z++;
                d.Z = so.Z;
                d.Parent = parentId;
                d.Kind = "画像";
                ReadNv(el, d);
                ReadBox(el, parent, d);
                FillShapeProps(ChildElem(el, "spPr"), d);
                XmlElement blip = DescElem(ChildElem(el, "blipFill"), "blip");
                if (blip != null) {
                    Rel rel = FindRel(rels, RelAttr(blip, "embed"));
                    if (rel == null) rel = FindRel(rels, RelAttr(blip, "link"));
                    if (rel != null) d.ImageTarget = rel.Target;
                }
                so.Shapes.Add(d);
            } else if (ln == "grpSp") {
                DrawItem d = new DrawItem();
                so.Z++;
                d.Z = so.Z;
                d.Parent = parentId;
                d.Kind = "グループ";
                ReadNv(el, d);
                ReadBox(el, parent, d);
                so.Shapes.Add(d);
                Xform g = ReadGroupXform(el, parent);
                WalkTree(ctx, el, g, d.Id, rels, links, so);
            } else if (ln == "graphicFrame") {
                XmlElement gd = DescElem(el, "graphicData");
                string uri = Attr(gd, "uri");
                XmlElement tbl = ChildElem(gd, "tbl");
                XmlElement chart = ChildElem(gd, "chart");
                XmlElement relIds = ChildElem(gd, "relIds");
                if (tbl != null) {
                    string t = TableMarkdown(tbl, links);
                    if (t.Length > 0) so.Body.Add(t);
                } else if (chart != null || uri.EndsWith("/chart")) {
                    DrawItem d = new DrawItem();
                    so.Z++;
                    d.Z = so.Z;
                    d.Parent = parentId;
                    d.Kind = "グラフ";
                    ReadNv(el, d);
                    ReadBox(el, parent, d);
                    Rel rel = FindRel(rels, RelAttr(chart, "id"));
                    if (rel != null) d.ChartPath = rel.Target;
                    so.Charts.Add(d);
                } else if (relIds != null || uri.EndsWith("/diagram")) {
                    ctx.SmartArtCount++;
                    if (ctx.IncludeSmartArt) {
                        string dm = RelAttr(relIds, "dm");
                        Rel rel = FindRel(rels, dm);
                        if (rel != null) {
                            List<string> lines = new List<string>();
                            SmartArtLines(ReadZipXml(ctx.Zip, rel.Target), lines);
                            so.SmartArt.AddRange(lines);
                        }
                    }
                } else {
                    DrawItem d = new DrawItem();
                    so.Z++;
                    d.Z = so.Z;
                    d.Parent = parentId;
                    d.Kind = "グラフィックフレーム";
                    ReadNv(el, d);
                    ReadBox(el, parent, d);
                    so.Shapes.Add(d);
                }
            }
        }
    }

    private static List<string> TextBodyLinesSubtitle(XmlElement txBody, Dictionary<string, string> links) {
        List<string> lines = new List<string>();
        if (txBody == null) return lines;
        foreach (XmlElement p in ChildElems(txBody)) {
            if (p.LocalName != "p") continue;
            string text = ParagraphInline(p, links);
            if (text.Length == 0) continue;
            XmlElement ppr = ChildElem(p, "pPr");
            int lvl = 0;
            int lv;
            if (ppr != null && int.TryParse(Attr(ppr, "lvl"), NumberStyles.Integer, CultureInfo.InvariantCulture, out lv)) lvl = lv;
            bool bullet = ppr != null && ChildElem(ppr, "buNone") == null && (ChildElem(ppr, "buChar") != null || ChildElem(ppr, "buAutoNum") != null);
            if (bullet) lines.Add(new string(' ', lvl * 2) + "- " + text);
            else lines.Add(text);
        }
        return lines;
    }

    private static string NotesText(Ctx ctx, List<Rel> slideRels) {
        Rel notesRel = null;
        foreach (Rel r in slideRels) {
            if (r.Type.EndsWith("/notesSlide")) { notesRel = r; break; }
        }
        if (notesRel == null) return "";
        XmlDocument nd = ReadZipXml(ctx.Zip, notesRel.Target);
        if (nd == null || nd.DocumentElement == null) return "";
        Dictionary<string, string> links = HyperlinkMap(ReadRels(ctx.Zip, notesRel.Target));
        List<string> lines = new List<string>();
        XmlElement spTree = DescElem(nd.DocumentElement, "spTree");
        foreach (XmlElement sp in ChildElems(spTree)) {
            if (sp.LocalName != "sp") continue;
            string ph = PlaceholderType(sp);
            if (ph != "body") continue;
            foreach (XmlElement p in ChildElems(ChildElem(sp, "txBody"))) {
                if (p.LocalName != "p") continue;
                string t = ParagraphInline(p, links);
                if (t.Length > 0) lines.Add(t);
            }
        }
        return string.Join("\r\n", lines.ToArray());
    }

    private static string CoreProp(XmlDocument doc, string localName) {
        if (doc == null || doc.DocumentElement == null) return "";
        XmlElement e = ChildElems(doc.DocumentElement).FirstOrDefault(c => c.LocalName == localName);
        return e != null ? e.InnerText.Trim() : "";
    }

    public static FastPptxMdResult ParsePresentation(string path, string relPath, bool includeNotes, bool includeSmartArt, bool includeShapes, bool includeHidden) {
        Ctx ctx = new Ctx();
        ctx.IncludeNotes = includeNotes;
        ctx.IncludeSmartArt = includeSmartArt;
        ctx.IncludeShapes = includeShapes;
        ctx.IncludeHidden = includeHidden;
        FastPptxMdResult result = new FastPptxMdResult();
        StringBuilder sb = new StringBuilder();
        using (ZipArchive zip = ZipFile.OpenRead(path)) {
            ctx.Zip = zip;
            XmlDocument pres = ReadZipXml(zip, "ppt/presentation.xml");
            if (pres == null || pres.DocumentElement == null) throw new InvalidDataException("ppt/presentation.xml が見つかりません: " + path);
            List<Rel> prels = ReadRels(zip, "ppt/presentation.xml");

            sb.Append("## ").Append(relPath).Append("\r\n\r\n");
            XmlDocument core = ReadZipXml(zip, "docProps/core.xml");
            string title = CoreProp(core, "title");
            string creator = CoreProp(core, "creator");
            string created = CoreProp(core, "created");
            string modified = CoreProp(core, "modified");
            if (title.Length > 0 || creator.Length > 0 || created.Length > 0 || modified.Length > 0) {
                sb.Append("### 文書のプロパティ\r\n\r\n");
                if (title.Length > 0) sb.Append("- タイトル: ").Append(title).Append("\r\n");
                if (creator.Length > 0) sb.Append("- 作成者: ").Append(creator).Append("\r\n");
                if (created.Length > 0) sb.Append("- 作成日時: ").Append(created).Append("\r\n");
                if (modified.Length > 0) sb.Append("- 更新日時: ").Append(modified).Append("\r\n");
                sb.Append("\r\n");
            }

            XmlElement lst = ChildElem(pres.DocumentElement, "sldIdLst");
            int num = 0;
            foreach (XmlElement sid in ChildElems(lst)) {
                if (sid.LocalName != "sldId") continue;
                num++;
                Rel rel = FindRel(prels, RelAttr(sid, "id"));
                if (rel == null) continue;
                XmlDocument sd = ReadZipXml(zip, rel.Target);
                if (sd == null || sd.DocumentElement == null) continue;
                string show = Attr(sd.DocumentElement, "show");
                bool hidden = show == "0" || show == "false";
                if (hidden && !includeHidden) {
                    result.HiddenSkipped++;
                    continue;
                }
                List<Rel> srels = ReadRels(zip, rel.Target);
                Dictionary<string, string> links = HyperlinkMap(srels);
                SlideOut so = new SlideOut();
                XmlElement spTree = DescElem(sd.DocumentElement, "spTree");
                WalkTree(ctx, spTree, null, "", srels, links, so);

                string head = "### スライド " + num.ToString(CultureInfo.InvariantCulture);
                if (so.Title.Length > 0) head += ": " + so.Title;
                if (hidden) head += "（非表示）";
                sb.Append(head).Append("\r\n\r\n");
                string prevBody = null;
                foreach (string b in so.Body) {
                    bool isTable = b.StartsWith("|");
                    // 表の前後は空行、箇条書き同士は詰める
                    if (prevBody != null && (isTable || prevBody.StartsWith("|"))) sb.Append("\r\n");
                    sb.Append(b).Append("\r\n");
                    prevBody = b;
                }
                if (so.Body.Count > 0) sb.Append("\r\n");

                if (includeNotes) {
                    string notes = NotesText(ctx, srels);
                    if (notes.Length > 0) {
                        sb.Append("#### 発表者ノート\r\n\r\n");
                        sb.Append(notes).Append("\r\n\r\n");
                    }
                }
                if (includeSmartArt && so.SmartArt.Count > 0) {
                    sb.Append("#### SmartArt\r\n\r\n");
                    foreach (string l in so.SmartArt) sb.Append(l).Append("\r\n");
                    sb.Append("\r\n");
                }
                if (includeShapes) {
                    List<string> srows = so.Shapes.Select(s => ShapeRow(s)).ToList();
                    AppendCsvBlock(sb, "#### 図形・画像", ShapeHeader, srows);
                    List<string> crows = new List<string>();
                    foreach (DrawItem c in so.Charts) crows.AddRange(ChartRows(ctx, c));
                    AppendCsvBlock(sb, "#### グラフ", ChartHeader, crows);
                }
                result.SlideCount++;
            }
        }
        result.Markdown = sb.ToString().TrimEnd('\r', '\n') + "\r\n";
        result.ShapeCount = ctx.ShapeCount;
        result.ChartCount = ctx.ChartCount;
        result.SmartArtCount = ctx.SmartArtCount;
        return result;
    }
}
"@
Add-Type -TypeDefinition $fastPptxMdCs -Language CSharp -ReferencedAssemblies @("System.IO.Compression", "System.IO.Compression.FileSystem", "System.Xml")

# ===== 埋め込み画像 PDF 出力（NotebookLM向け） =====
$imagePdfCs = @"
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Drawing;
using System.Drawing.Imaging;
using System.Drawing.Drawing2D;

// ===================== 埋め込み画像 PDF 出力 (NotebookLM 向け・共通ID IMG-0001) =====================
public class PptxImagePdfOptions {
    public string PaperSize = "A2";
    public string Orientation = "横";
    public int Cols = 2;
    public int Rows = 2;
    public int MaxPages = 50;
    public double MaxSizeMB = 150;
    public int MaxWidthPx = 0;
    public int JpegQuality = 80;
}

public class PptxImageRecord {
    public string Id = "";
    public string RelPath = "";
    public string Location = "";
    public int SlideNo = 0;
    public string ShapeId = "";
    public string ShapeName = "";
    public string Position = "";
    public string Alt = "";
    public string MediaPath = "";
    public byte[] Jpeg;
    public int Width;
    public int Height;
    public string Caption = "";
    public string BookmarkTitle = "";
    public string PdfFile = "";
    public int PdfPage = 0;
}

public class PptxImagePdfExporter {
    private const string REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

    public List<PptxImageRecord> Records = new List<PptxImageRecord>();
    public List<string> Warnings = new List<string>();
    public bool IsPptx = false;
    private int counter = 0;

    public PptxImagePdfExporter(bool isPptx) {
        IsPptx = isPptx;
    }

    public static string MakeId(int n) {
        return "IMG-" + (n < 10000 ? n.ToString("0000", CultureInfo.InvariantCulture) : n.ToString(CultureInfo.InvariantCulture));
    }

    // ---------- CSV ----------
    private static List<string> ParseCsvLine(string line) {
        List<string> f = new List<string>();
        StringBuilder sb = new StringBuilder();
        bool q = false;
        for (int i = 0; i < line.Length; i++) {
            char c = line[i];
            if (q) {
                if (c == '"') {
                    if (i + 1 < line.Length && line[i + 1] == '"') { sb.Append('"'); i++; }
                    else q = false;
                } else sb.Append(c);
            } else {
                if (c == '"') q = true;
                else if (c == ',') { f.Add(sb.ToString()); sb.Length = 0; }
                else sb.Append(c);
            }
        }
        f.Add(sb.ToString());
        return f;
    }

    private static bool LineBalanced(string line) {
        int n = 0;
        foreach (char c in line) if (c == '"') n++;
        return n % 2 == 0;
    }

    private static string CsvEscape(string v) {
        if (string.IsNullOrEmpty(v)) return "";
        if (v.IndexOf(',') >= 0 || v.IndexOf('"') >= 0 || v.IndexOf('\r') >= 0 || v.IndexOf('\n') >= 0) {
            return "\"" + v.Replace("\"", "\"\"") + "\"";
        }
        return v;
    }

    private static string CsvJoin(List<string> f) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < f.Count; i++) {
            if (i > 0) sb.Append(',');
            sb.Append(CsvEscape(f[i]));
        }
        return sb.ToString();
    }

    private static bool IsFence(string line) {
        string t = line.Trim();
        int n = 0;
        while (n < t.Length && t[n] == (char)96) n++;
        if (n < 3) return false;
        string rest = t.Substring(n).Trim();
        return rest.Length == 0 || rest == "csv";
    }

    // ---------- ZIP ----------
    private static ZipArchiveEntry FindEntry(ZipArchive zip, string path) {
        if (string.IsNullOrEmpty(path)) return null;
        string p = path.Replace('\\', '/').TrimStart('/');
        foreach (ZipArchiveEntry e in zip.Entries) {
            if (string.Equals(e.FullName.Replace('\\', '/'), p, StringComparison.OrdinalIgnoreCase)) return e;
        }
        return null;
    }

    private static byte[] ReadEntry(ZipArchive zip, string path) {
        ZipArchiveEntry e = FindEntry(zip, path);
        if (e == null) return null;
        using (Stream s = e.Open()) {
            MemoryStream ms = new MemoryStream();
            byte[] buf = new byte[81920];
            int n;
            while ((n = s.Read(buf, 0, buf.Length)) > 0) ms.Write(buf, 0, n);
            return ms.ToArray();
        }
    }

    private static string ReadEntryText(ZipArchive zip, string path) {
        byte[] b = ReadEntry(zip, path);
        if (b == null) return null;
        return Encoding.UTF8.GetString(b).TrimStart('\uFEFF');
    }

    private static string ResolveRel(string baseDir, string target) {
        string t = target.Replace('\\', '/');
        if (t.StartsWith("/")) return t.TrimStart('/');
        string combined = string.IsNullOrEmpty(baseDir) ? t : (baseDir.TrimEnd('/') + "/" + t);
        List<string> stack = new List<string>();
        foreach (string p in combined.Split('/')) {
            if (p == "." || p.Length == 0) continue;
            if (p == "..") { if (stack.Count > 0) stack.RemoveAt(stack.Count - 1); }
            else stack.Add(p);
        }
        return string.Join("/", stack.ToArray());
    }

    private static string DirOf(string part) {
        int s = part.LastIndexOf('/');
        return s >= 0 ? part.Substring(0, s) : "";
    }

    private static string RelsPathOf(string part) {
        string d = DirOf(part);
        string f = part.Substring(d.Length > 0 ? d.Length + 1 : 0);
        return (d.Length > 0 ? d + "/" : "") + "_rels/" + f + ".rels";
    }

    private static System.Xml.XmlDocument LoadXmlText(string text) {
        if (text == null) return null;
        System.Xml.XmlDocument d = new System.Xml.XmlDocument();
        d.LoadXml(text);
        return d;
    }

    private static List<System.Xml.XmlElement> Kids(System.Xml.XmlNode n) {
        List<System.Xml.XmlElement> l = new List<System.Xml.XmlElement>();
        if (n == null) return l;
        foreach (System.Xml.XmlNode c in n.ChildNodes) {
            System.Xml.XmlElement e = c as System.Xml.XmlElement;
            if (e != null) l.Add(e);
        }
        return l;
    }

    // COM 出力で画像参照先が空の画像行に、パッケージ内の画像を順番に割り当てるための一覧
    private List<string> OrderedMediaForCom(string sourcePath) {
        List<string> result = new List<string>();
        try {
            using (ZipArchive zip = ZipFile.OpenRead(sourcePath)) {
                if (!IsPptx) {
                    List<string> parts = new List<string>();
                    parts.Add("word/document.xml");
                    foreach (ZipArchiveEntry e in zip.Entries) {
                        string n = e.FullName.Replace('\\', '/');
                        if ((n.StartsWith("word/header") || n.StartsWith("word/footer")) && n.EndsWith(".xml")) parts.Add(n);
                    }
                    foreach (string part in parts) {
                        System.Xml.XmlDocument rels = LoadXmlText(ReadEntryText(zip, RelsPathOf(part)));
                        Dictionary<string, string> map = new Dictionary<string, string>();
                        if (rels != null) {
                            foreach (System.Xml.XmlElement r in Kids(rels.DocumentElement)) {
                                if (r.LocalName == "Relationship" && r.GetAttribute("TargetMode") != "External") map[r.GetAttribute("Id")] = ResolveRel(DirOf(part), r.GetAttribute("Target"));
                            }
                        }
                        System.Xml.XmlDocument doc = LoadXmlText(ReadEntryText(zip, part));
                        if (doc == null) continue;
                        foreach (System.Xml.XmlNode bn in doc.GetElementsByTagName("*")) {
                            System.Xml.XmlElement b = bn as System.Xml.XmlElement;
                            if (b == null || b.LocalName != "blip") continue;
                            string rid = b.GetAttribute("embed", REL_NS);
                            if (rid.Length == 0) rid = b.GetAttribute("link", REL_NS);
                            if (rid.Length > 0 && map.ContainsKey(rid)) result.Add(map[rid]);
                        }
                    }
                } else {
                    System.Xml.XmlDocument pres = LoadXmlText(ReadEntryText(zip, "ppt/presentation.xml"));
                    System.Xml.XmlDocument prels = LoadXmlText(ReadEntryText(zip, "ppt/_rels/presentation.xml.rels"));
                    if (pres == null || prels == null) return result;
                    Dictionary<string, string> pmap = new Dictionary<string, string>();
                    foreach (System.Xml.XmlElement r in Kids(prels.DocumentElement)) {
                        if (r.LocalName == "Relationship") pmap[r.GetAttribute("Id")] = ResolveRel("ppt", r.GetAttribute("Target"));
                    }
                    foreach (System.Xml.XmlNode sn in pres.GetElementsByTagName("*")) {
                        System.Xml.XmlElement s = sn as System.Xml.XmlElement;
                        if (s == null || s.LocalName != "sldId") continue;
                        string rid = s.GetAttribute("id", REL_NS);
                        if (!pmap.ContainsKey(rid)) continue;
                        string slide = pmap[rid];
                        System.Xml.XmlDocument srels = LoadXmlText(ReadEntryText(zip, RelsPathOf(slide)));
                        Dictionary<string, string> map = new Dictionary<string, string>();
                        if (srels != null) {
                            foreach (System.Xml.XmlElement r in Kids(srels.DocumentElement)) {
                                if (r.LocalName == "Relationship" && r.GetAttribute("TargetMode") != "External") map[r.GetAttribute("Id")] = ResolveRel(DirOf(slide), r.GetAttribute("Target"));
                            }
                        }
                        System.Xml.XmlDocument sd = LoadXmlText(ReadEntryText(zip, slide));
                        if (sd == null) continue;
                        foreach (System.Xml.XmlNode bn in sd.GetElementsByTagName("*")) {
                            System.Xml.XmlElement b = bn as System.Xml.XmlElement;
                            if (b == null || b.LocalName != "blip") continue;
                            string bid = b.GetAttribute("embed", REL_NS);
                            if (bid.Length == 0) bid = b.GetAttribute("link", REL_NS);
                            if (bid.Length > 0 && map.ContainsKey(bid)) result.Add(map[bid]);
                        }
                    }
                }
            }
        } catch (Exception ex) {
            Warnings.Add("画像一覧を読めませんでした: " + sourcePath + " : " + ex.Message);
        }
        return result;
    }

    // ---------- 画像 → JPEG ----------
    private static ImageCodecInfo jpegCodecCache = null;
    private static ImageCodecInfo GetJpegCodec() {
        if (jpegCodecCache != null) return jpegCodecCache;
        foreach (ImageCodecInfo c in ImageCodecInfo.GetImageEncoders()) {
            if (c.MimeType == "image/jpeg") { jpegCodecCache = c; break; }
        }
        return jpegCodecCache;
    }

    private static byte[] EncodeJpeg(Image src, int quality, int maxWidthPx, out int outW, out int outH) {
        if (quality < 1) quality = 1;
        if (quality > 100) quality = 100;
        int w = src.Width, h = src.Height;
        if (maxWidthPx > 0 && w > maxWidthPx) {
            w = maxWidthPx;
            h = Math.Max(1, (int)Math.Round(src.Height * (double)maxWidthPx / src.Width));
        }
        using (Bitmap rgb = new Bitmap(w, h, PixelFormat.Format24bppRgb)) {
            using (Graphics g = Graphics.FromImage(rgb)) {
                g.Clear(Color.White);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.DrawImage(src, new Rectangle(0, 0, w, h), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel);
            }
            outW = w; outH = h;
            using (MemoryStream ms = new MemoryStream()) {
                ImageCodecInfo codec = GetJpegCodec();
                if (codec == null) {
                    rgb.Save(ms, ImageFormat.Jpeg);
                } else {
                    using (EncoderParameters ep = new EncoderParameters(1)) {
                        ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, (long)quality);
                        rgb.Save(ms, codec, ep);
                    }
                }
                return ms.ToArray();
            }
        }
    }

    private bool TryMakeJpeg(string sourcePath, string mediaPath, PptxImagePdfOptions opt, PptxImageRecord rec) {
        string ext = Path.GetExtension(mediaPath).ToLowerInvariant();
        byte[] bytes = null;
        try {
            using (ZipArchive zip = ZipFile.OpenRead(sourcePath)) {
                bytes = ReadEntry(zip, mediaPath);
            }
        } catch (Exception ex) {
            Warnings.Add("画像を取り出せませんでした: " + rec.RelPath + " : " + mediaPath + " : " + ex.Message);
            return false;
        }
        if (bytes == null) {
            Warnings.Add("画像がパッケージにありません（リンク画像の可能性）: " + rec.RelPath + " : " + mediaPath);
            return false;
        }
        try {
            using (MemoryStream ms = new MemoryStream(bytes)) {
                using (Image img = Image.FromStream(ms)) {
                    int w, h;
                    rec.Jpeg = EncodeJpeg(img, opt.JpegQuality, opt.MaxWidthPx, out w, out h);
                    rec.Width = w; rec.Height = h;
                }
            }
            return true;
        } catch (Exception ex) {
            Warnings.Add("画像を JPEG に変換できないため PDF から外しました (" + ext + "): " + rec.RelPath + " : " + mediaPath + " : " + ex.Message);
            return false;
        }
    }

    // ---------- Markdown の図形 CSV を書き換えて画像を集める ----------
    public string ProcessMarkdown(string md, string sourcePath, string relPath, PptxImagePdfOptions opt) {
        if (string.IsNullOrEmpty(md)) return md;
        if (opt == null) opt = new PptxImagePdfOptions();
        string[] lines = md.Replace("\r\n", "\n").Split('\n');
        List<string> outLines = new List<string>();
        int slideNo = 0;
        List<string> comMedia = null;
        int comMediaIdx = 0;
        int i = 0;
        while (i < lines.Length) {
            string line = lines[i];
            if (IsPptx && line.StartsWith("### スライド ", StringComparison.Ordinal)) {
                string rest = line.Substring("### スライド ".Length).Trim();
                int k = 0;
                while (k < rest.Length && char.IsDigit(rest[k])) k++;
                int n;
                if (k > 0 && int.TryParse(rest.Substring(0, k), NumberStyles.Integer, CultureInfo.InvariantCulture, out n)) slideNo = n;
            }
            outLines.Add(line);
            i++;
            bool isShapeHeading = line.Trim() == "### 図形・画像" || line.Trim() == "#### 図形・画像";
            if (!isShapeHeading) continue;
            // 見出しの後: 空行、フェンス、ヘッダー
            while (i < lines.Length && lines[i].Trim().Length == 0) { outLines.Add(lines[i]); i++; }
            if (i >= lines.Length || !IsFence(lines[i])) continue;
            outLines.Add(lines[i]); i++;
            if (i >= lines.Length || !lines[i].StartsWith("図形ID,", StringComparison.Ordinal)) continue;
            outLines.Add(lines[i]); i++;
            while (i < lines.Length && !IsFence(lines[i])) {
                string rec = lines[i];
                i++;
                while (!LineBalanced(rec) && i < lines.Length) { rec += "\n" + lines[i]; i++; }
                List<string> f = ParseCsvLine(rec);
                if (f.Count >= 30) {
                    string kind = f[2];
                    string media = f[28].Trim();
                    bool isImage = kind == "画像" || media.Length > 0;
                    if (isImage && media.Length == 0) {
                        if (comMedia == null) comMedia = OrderedMediaForCom(sourcePath);
                        if (comMediaIdx < comMedia.Count) { media = comMedia[comMediaIdx]; comMediaIdx++; }
                    }
                    if (isImage && media.Length > 0 && media.IndexOf("/media/", StringComparison.OrdinalIgnoreCase) >= 0 && !media.StartsWith("IMG-", StringComparison.Ordinal)) {
                        counter++;
                        PptxImageRecord r = new PptxImageRecord();
                        r.Id = MakeId(counter);
                        r.RelPath = relPath;
                        r.SlideNo = slideNo;
                        r.Location = IsPptx ? "Slide " + slideNo.ToString(CultureInfo.InvariantCulture) : "本文";
                        r.ShapeId = f[0];
                        r.ShapeName = f[1];
                        r.Position = "左" + f[8] + "pt 上" + f[9] + "pt 幅" + f[10] + "pt 高さ" + f[11] + "pt";
                        r.Alt = f[29];
                        r.MediaPath = media;
                        r.Caption = IsPptx ? r.Id + " | Slide " + slideNo.ToString(CultureInfo.InvariantCulture) : r.Id;
                        r.BookmarkTitle = IsPptx ? r.Id + " | " + relPath + " | Slide " + slideNo.ToString(CultureInfo.InvariantCulture) : r.Id + " | " + relPath;
                        bool ok = TryMakeJpeg(sourcePath, media, opt, r);
                        f[28] = r.Id + " (" + media + ")";
                        if (ok) Records.Add(r);
                        rec = CsvJoin(f);
                    }
                }
                foreach (string part in rec.Split('\n')) outLines.Add(part);
            }
        }
        return string.Join("\r\n", outLines.ToArray());
    }

    // ---------- PDF ----------
    private class Placed {
        public PptxImageRecord Rec;
        public double X;
        public double Top;
    }

    private class Page {
        public int Index;
        public List<Placed> Items = new List<Placed>();
        public string Content;
        public string HeaderText;
    }

    public static void GetPaperSize(string paper, string orientation, out double width, out double height) {
        string p = paper == null ? "A2" : paper.Trim().ToUpperInvariant();
        double w, h;
        if (p == "A0") { w = 2383.94; h = 3370.39; }
        else if (p == "A1") { w = 1683.78; h = 2383.94; }
        else if (p == "A3") { w = 841.89; h = 1190.55; }
        else if (p == "A4") { w = 595.28; h = 841.89; }
        else { w = 1190.55; h = 1683.78; }
        bool portrait = orientation != null && orientation.Trim().StartsWith("縦", StringComparison.Ordinal);
        if (portrait) { width = w; height = h; }
        else { width = h; height = w; }
    }

    private static string EscapePdfText(string s) {
        return s.Replace("\\", "\\\\").Replace("(", "\\(").Replace(")", "\\)");
    }

    private static string ToAscii(string s) {
        StringBuilder sb = new StringBuilder();
        foreach (char c in s) {
            if (c >= 32 && c < 127) sb.Append(c);
            else sb.Append('_');
        }
        return sb.ToString();
    }

    public static string ToUtf16Hex(string s) {
        StringBuilder sb = new StringBuilder();
        sb.Append("<FEFF");
        byte[] b = Encoding.BigEndianUnicode.GetBytes(s == null ? "" : s);
        for (int i = 0; i < b.Length; i++) sb.Append(b[i].ToString("X2", CultureInfo.InvariantCulture));
        sb.Append(">");
        return sb.ToString();
    }

    private static string N(double v) {
        return v.ToString("0.##", CultureInfo.InvariantCulture);
    }

    public static bool ReadJpegInfo(byte[] jpg, out int width, out int height, out int components) {
        width = 0; height = 0; components = 3;
        if (jpg == null || jpg.Length < 4 || jpg[0] != 0xFF || jpg[1] != 0xD8) return false;
        int i = 2;
        while (i + 3 < jpg.Length) {
            if (jpg[i] != 0xFF) { i++; continue; }
            byte marker = jpg[i + 1];
            if (marker == 0xFF) { i++; continue; }
            if (marker == 0xD8 || marker == 0x01 || (marker >= 0xD0 && marker <= 0xD7)) { i += 2; continue; }
            if (marker == 0xD9 || marker == 0xDA) break;
            int len = (jpg[i + 2] << 8) | jpg[i + 3];
            bool isSof = (marker >= 0xC0 && marker <= 0xCF) && marker != 0xC4 && marker != 0xC8 && marker != 0xCC;
            if (isSof && i + 9 < jpg.Length) {
                height = (jpg[i + 5] << 8) | jpg[i + 6];
                width = (jpg[i + 7] << 8) | jpg[i + 8];
                components = jpg[i + 9];
                return width > 0 && height > 0;
            }
            if (len < 2) return false;
            i += 2 + len;
        }
        return false;
    }

    private static List<Page> LayoutPages(List<PptxImageRecord> recs, double pageW, double pageH, int cols, int rows, string docTitle) {
        List<Page> pages = new List<Page>();
        int perPage = cols * rows;
        double margin = Math.Max(18.0, Math.Min(pageW, pageH) * 0.025);
        double headerSize = Math.Max(9.0, Math.Min(pageW, pageH) * 0.011);
        double captionSize = Math.Max(7.0, Math.Min(pageW, pageH) * 0.0085);
        double headerH = headerSize * 2.0;
        double captionH = captionSize * 1.8;
        double gap = margin * 0.5;
        double gridTop = pageH - margin - headerH;
        double gridBottom = margin;
        double cellW = (pageW - 2 * margin - (cols - 1) * gap) / cols;
        double cellH = (gridTop - gridBottom - (rows - 1) * gap) / rows;
        double thumbH = cellH - captionH;
        if (thumbH < 10) thumbH = cellH * 0.8;

        for (int start = 0; start < recs.Count; start += perPage) {
            Page pg = new Page();
            pg.Index = pages.Count + 1;
            int end = Math.Min(recs.Count, start + perPage);
            StringBuilder cs = new StringBuilder();
            for (int k = start; k < end; k++) {
                int idx = k - start;
                int r = idx / cols;
                int c = idx % cols;
                double cellX = margin + c * (cellW + gap);
                double cellTop = gridTop - r * (cellH + gap);
                double cellBottom = cellTop - cellH;
                PptxImageRecord f = recs[k];
                double iw = f.Width > 0 ? f.Width : 4;
                double ih = f.Height > 0 ? f.Height : 3;
                double scale = Math.Min(cellW / iw, thumbH / ih);
                double dw = iw * scale;
                double dh = ih * scale;
                double x = cellX + (cellW - dw) / 2.0;
                double y = cellBottom + captionH + (thumbH - dh) / 2.0;
                cs.Append("q\n");
                cs.Append(N(dw) + " 0 0 " + N(dh) + " " + N(x) + " " + N(y) + " cm\n");
                cs.Append("/Im" + (k + 1).ToString(CultureInfo.InvariantCulture) + " Do\n");
                cs.Append("Q\n");
                cs.Append("q\n0.6 G 0.6 w\n");
                cs.Append(N(x) + " " + N(y) + " " + N(dw) + " " + N(dh) + " re S\n");
                cs.Append("Q\n");
                string cap = ToAscii(f.Caption);
                double capW = cap.Length * captionSize * 0.52;
                double capX = cellX + Math.Max(0, (cellW - capW) / 2.0);
                double capY = cellBottom + captionH - captionSize * 1.15;
                cs.Append("BT\n/F1 " + N(captionSize) + " Tf\n0 0 0 rg\n");
                cs.Append(N(capX) + " " + N(capY) + " Td\n(" + EscapePdfText(cap) + ") Tj\nET\n");
                Placed pf = new Placed();
                pf.Rec = f;
                pf.X = x;
                pf.Top = y + dh;
                pg.Items.Add(pf);
            }
            string header = "Page " + pg.Index.ToString(CultureInfo.InvariantCulture) + " | " + recs[start].Id + " - " + recs[end - 1].Id;
            if (!string.IsNullOrEmpty(docTitle)) header = ToAscii(docTitle) + " | " + header;
            pg.HeaderText = header;
            cs.Append("BT\n/F1 " + N(headerSize) + " Tf\n0.15 0.15 0.15 rg\n");
            cs.Append(N(margin) + " " + N(pageH - margin - headerSize) + " Td\n(" + EscapePdfText(header) + ") Tj\nET\n");
            pg.Content = cs.ToString();
            pages.Add(pg);
        }
        return pages;
    }

    private static void WriteAscii(MemoryStream ms, string s) {
        byte[] b = Latin1.GetBytes(s);
        ms.Write(b, 0, b.Length);
    }

    private static byte[] BuildPdf(List<Page> pages, List<PptxImageRecord> all, double pageW, double pageH) {
        int next = 5;
        int[] pageObj = new int[pages.Count];
        int[] contentObj = new int[pages.Count];
        Dictionary<PptxImageRecord, int> imageObj = new Dictionary<PptxImageRecord, int>();
        List<PptxImageRecord> images = new List<PptxImageRecord>();
        for (int i = 0; i < pages.Count; i++) {
            pageObj[i] = next++;
            contentObj[i] = next++;
            foreach (Placed pf in pages[i].Items) {
                if (!imageObj.ContainsKey(pf.Rec)) {
                    imageObj[pf.Rec] = next++;
                    images.Add(pf.Rec);
                }
            }
        }
        int[] parentObj = new int[pages.Count];
        List<int[]> childObjs = new List<int[]>();
        for (int i = 0; i < pages.Count; i++) {
            parentObj[i] = next++;
            int[] ch = new int[pages[i].Items.Count];
            for (int j = 0; j < ch.Length; j++) ch[j] = next++;
            childObjs.Add(ch);
        }
        int totalObjs = next - 1;
        long[] offsets = new long[totalObjs + 1];
        MemoryStream ms = new MemoryStream();
        WriteAscii(ms, "%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");

        offsets[1] = ms.Position;
        WriteAscii(ms, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Outlines 3 0 R /PageMode /UseOutlines >>\nendobj\n");
        offsets[2] = ms.Position;
        StringBuilder kids = new StringBuilder();
        for (int i = 0; i < pages.Count; i++) kids.Append(pageObj[i].ToString(CultureInfo.InvariantCulture) + " 0 R ");
        WriteAscii(ms, "2 0 obj\n<< /Type /Pages /Kids [" + kids.ToString().Trim() + "] /Count " + pages.Count.ToString(CultureInfo.InvariantCulture) + " >>\nendobj\n");
        offsets[3] = ms.Position;
        int visible = 0;
        for (int i = 0; i < pages.Count; i++) visible += 1 + pages[i].Items.Count;
        string rootDict;
        if (pages.Count > 0) {
            rootDict = "<< /Type /Outlines /First " + parentObj[0].ToString(CultureInfo.InvariantCulture) + " 0 R /Last " + parentObj[pages.Count - 1].ToString(CultureInfo.InvariantCulture) + " 0 R /Count " + visible.ToString(CultureInfo.InvariantCulture) + " >>";
        } else {
            rootDict = "<< /Type /Outlines /Count 0 >>";
        }
        WriteAscii(ms, "3 0 obj\n" + rootDict + "\nendobj\n");
        offsets[4] = ms.Position;
        WriteAscii(ms, "4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>\nendobj\n");

        for (int i = 0; i < pages.Count; i++) {
            Page pg = pages[i];
            StringBuilder xobj = new StringBuilder();
            foreach (Placed pf in pg.Items) {
                int idx = all.IndexOf(pf.Rec);
                xobj.Append("/Im" + (idx + 1).ToString(CultureInfo.InvariantCulture) + " " + imageObj[pf.Rec].ToString(CultureInfo.InvariantCulture) + " 0 R ");
            }
            offsets[pageObj[i]] = ms.Position;
            WriteAscii(ms, pageObj[i].ToString(CultureInfo.InvariantCulture) + " 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + N(pageW) + " " + N(pageH) + "] /Resources << /Font << /F1 4 0 R >> /XObject << " + xobj.ToString().Trim() + " >> /ProcSet [/PDF /Text /ImageC] >> /Contents " + contentObj[i].ToString(CultureInfo.InvariantCulture) + " 0 R >>\nendobj\n");
            byte[] contentBytes = Latin1.GetBytes(pg.Content);
            offsets[contentObj[i]] = ms.Position;
            WriteAscii(ms, contentObj[i].ToString(CultureInfo.InvariantCulture) + " 0 obj\n<< /Length " + contentBytes.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
            ms.Write(contentBytes, 0, contentBytes.Length);
            WriteAscii(ms, "\nendstream\nendobj\n");
        }

        foreach (PptxImageRecord f in images) {
            int obj = imageObj[f];
            int comps = 3;
            int w, h, c;
            if (ReadJpegInfo(f.Jpeg, out w, out h, out c)) comps = c;
            string csName = comps == 1 ? "/DeviceGray" : (comps == 4 ? "/DeviceCMYK" : "/DeviceRGB");
            offsets[obj] = ms.Position;
            WriteAscii(ms, obj.ToString(CultureInfo.InvariantCulture) + " 0 obj\n<< /Type /XObject /Subtype /Image /Width " + f.Width.ToString(CultureInfo.InvariantCulture) + " /Height " + f.Height.ToString(CultureInfo.InvariantCulture) + " /ColorSpace " + csName + " /BitsPerComponent 8 /Filter /DCTDecode /Length " + f.Jpeg.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
            ms.Write(f.Jpeg, 0, f.Jpeg.Length);
            WriteAscii(ms, "\nendstream\nendobj\n");
        }

        for (int i = 0; i < pages.Count; i++) {
            Page pg = pages[i];
            string first = pg.Items.Count > 0 ? pg.Items[0].Rec.Id : "";
            string last = pg.Items.Count > 0 ? pg.Items[pg.Items.Count - 1].Rec.Id : "";
            string title = "P." + pg.Index.ToString(CultureInfo.InvariantCulture) + " (" + first + " - " + last + ")";
            StringBuilder d = new StringBuilder();
            d.Append("<< /Title " + ToUtf16Hex(title) + " /Parent 3 0 R");
            if (i > 0) d.Append(" /Prev " + parentObj[i - 1].ToString(CultureInfo.InvariantCulture) + " 0 R");
            if (i < pages.Count - 1) d.Append(" /Next " + parentObj[i + 1].ToString(CultureInfo.InvariantCulture) + " 0 R");
            int[] ch = childObjs[i];
            if (ch.Length > 0) {
                d.Append(" /First " + ch[0].ToString(CultureInfo.InvariantCulture) + " 0 R /Last " + ch[ch.Length - 1].ToString(CultureInfo.InvariantCulture) + " 0 R /Count " + ch.Length.ToString(CultureInfo.InvariantCulture));
            }
            d.Append(" /Dest [" + pageObj[i].ToString(CultureInfo.InvariantCulture) + " 0 R /Fit] >>");
            offsets[parentObj[i]] = ms.Position;
            WriteAscii(ms, parentObj[i].ToString(CultureInfo.InvariantCulture) + " 0 obj\n" + d.ToString() + "\nendobj\n");
            for (int j = 0; j < ch.Length; j++) {
                Placed pf = pg.Items[j];
                StringBuilder cd = new StringBuilder();
                cd.Append("<< /Title " + ToUtf16Hex(pf.Rec.BookmarkTitle) + " /Parent " + parentObj[i].ToString(CultureInfo.InvariantCulture) + " 0 R");
                if (j > 0) cd.Append(" /Prev " + ch[j - 1].ToString(CultureInfo.InvariantCulture) + " 0 R");
                if (j < ch.Length - 1) cd.Append(" /Next " + ch[j + 1].ToString(CultureInfo.InvariantCulture) + " 0 R");
                cd.Append(" /Dest [" + pageObj[i].ToString(CultureInfo.InvariantCulture) + " 0 R /XYZ " + N(pf.X) + " " + N(pf.Top) + " null] >>");
                offsets[ch[j]] = ms.Position;
                WriteAscii(ms, ch[j].ToString(CultureInfo.InvariantCulture) + " 0 obj\n" + cd.ToString() + "\nendobj\n");
            }
        }

        long xref = ms.Position;
        StringBuilder xr = new StringBuilder();
        xr.Append("xref\n0 " + (totalObjs + 1).ToString(CultureInfo.InvariantCulture) + "\n");
        xr.Append("0000000000 65535 f \n");
        for (int i = 1; i <= totalObjs; i++) {
            xr.Append(offsets[i].ToString("0000000000", CultureInfo.InvariantCulture) + " 00000 n \n");
        }
        xr.Append("trailer\n<< /Size " + (totalObjs + 1).ToString(CultureInfo.InvariantCulture) + " /Root 1 0 R >>\nstartxref\n" + xref.ToString(CultureInfo.InvariantCulture) + "\n%%EOF\n");
        WriteAscii(ms, xr.ToString());
        return ms.ToArray();
    }

    // 画像 PDF と images_index.csv を書き、書いた PDF のパス一覧を返す
    public string[] WriteOutputs(string outputDir, string baseName, PptxImagePdfOptions opt) {
        List<string> written = new List<string>();
        if (Records.Count == 0) return written.ToArray();
        if (opt == null) opt = new PptxImagePdfOptions();
        int cols = Math.Max(1, Math.Min(10, opt.Cols));
        int rows = Math.Max(1, Math.Min(10, opt.Rows));
        double pageW, pageH;
        GetPaperSize(opt.PaperSize, opt.Orientation, out pageW, out pageH);
        List<Page> pages = LayoutPages(Records, pageW, pageH, cols, rows, baseName);

        long maxBytes = opt.MaxSizeMB > 0 ? (long)(opt.MaxSizeMB * 1024.0 * 1024.0) : 0;
        int maxPages = opt.MaxPages > 0 ? opt.MaxPages : 0;
        List<List<Page>> parts = new List<List<Page>>();
        List<Page> current = new List<Page>();
        foreach (Page pg in pages) {
            if (current.Count > 0) {
                bool split = false;
                if (maxPages > 0 && current.Count >= maxPages) split = true;
                if (!split && maxBytes > 0) {
                    List<Page> trial = new List<Page>(current);
                    trial.Add(pg);
                    byte[] tb = BuildPdf(trial, Records, pageW, pageH);
                    if (tb.Length > maxBytes) split = true;
                }
                if (split) {
                    parts.Add(current);
                    current = new List<Page>();
                }
            }
            current.Add(pg);
        }
        if (current.Count > 0) parts.Add(current);

        if (!Directory.Exists(outputDir)) Directory.CreateDirectory(outputDir);
        for (int i = 0; i < parts.Count; i++) {
            string name;
            if (parts.Count == 1) name = baseName + ".pdf";
            else name = baseName + "_part" + (i + 1).ToString("000", CultureInfo.InvariantCulture) + ".pdf";
            List<Page> partPages = parts[i];
            for (int j = 0; j < partPages.Count; j++) {
                Page pg = partPages[j];
                int localNo = j + 1;
                if (pg.Index != localNo) {
                    string oldHeader = pg.HeaderText;
                    string newHeader = oldHeader.Replace("Page " + pg.Index.ToString(CultureInfo.InvariantCulture) + " | ", "Page " + localNo.ToString(CultureInfo.InvariantCulture) + " | ");
                    pg.Content = pg.Content.Replace("(" + EscapePdfText(oldHeader) + ") Tj", "(" + EscapePdfText(newHeader) + ") Tj");
                    pg.HeaderText = newHeader;
                    pg.Index = localNo;
                }
                foreach (Placed pf in pg.Items) {
                    pf.Rec.PdfFile = name;
                    pf.Rec.PdfPage = localNo;
                }
            }
            byte[] data = BuildPdf(partPages, Records, pageW, pageH);
            string path = Path.Combine(outputDir, name);
            File.WriteAllBytes(path, data);
            written.Add(path);
        }

        StringBuilder csv = new StringBuilder();
        csv.Append("画像ID,元ファイル,場所,図形ID,図形名,位置,代替テキスト,元メディアパス,PDFファイル名,PDFページ\r\n");
        foreach (PptxImageRecord r in Records) {
            List<string> f = new List<string>();
            f.Add(r.Id); f.Add(r.RelPath); f.Add(r.Location); f.Add(r.ShapeId); f.Add(r.ShapeName);
            f.Add(r.Position); f.Add(r.Alt); f.Add(r.MediaPath); f.Add(r.PdfFile);
            f.Add(r.PdfPage.ToString(CultureInfo.InvariantCulture));
            csv.Append(CsvJoin(f)).Append("\r\n");
        }
        File.WriteAllText(Path.Combine(outputDir, baseName + "_index.csv"), csv.ToString(), new UTF8Encoding(true));
        return written.ToArray();
    }
}
"@
Add-Type -TypeDefinition $imagePdfCs -Language CSharp -ReferencedAssemblies @("System.Xml", "System.Drawing", "System.IO.Compression", "System.IO.Compression.FileSystem")

# ===== 共通ヘルパー =====
function Sanitize-FileNamePart {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return "" }
    $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
    $res = $Name.Trim()
    foreach ($ch in $invalidChars) {
        $res = $res.Replace($ch, '_')
    }
    return $res
}

function Build-OutputFileName {
    param(
        [string]$Prefix,
        [string[]]$SubFolders,
        [string]$BaseFileName
    )
    $parts = New-Object System.Collections.Generic.List[string]
    $safePrefix = Sanitize-FileNamePart -Name $Prefix
    if (-not [string]::IsNullOrEmpty($safePrefix)) {
        $parts.Add($safePrefix)
    }
    if ($null -ne $SubFolders) {
        foreach ($sf in $SubFolders) {
            $safeSf = Sanitize-FileNamePart -Name $sf
            if (-not [string]::IsNullOrEmpty($safeSf)) {
                $parts.Add($safeSf)
            }
        }
    }
    $parts.Add($BaseFileName)
    return ($parts -join "_")
}

function Escape-MdCell {
    param([string]$Text)
    if ($null -eq $Text) { return "" }
    $t = $Text -replace "\r\n", "<br>" -replace "\r", "<br>" -replace "\n", "<br>"
    $t = $t -replace "\|", "\|"
    return $t.Trim()
}

function Format-PptxPt {
    param($Value)
    if ($null -eq $Value) { return "" }
    try {
        $r = [Math]::Round([double]$Value, 2, [MidpointRounding]::AwayFromZero)
    } catch { return "" }
    if ($r -eq 0) { $r = 0 }
    return $r.ToString("0.00", [System.Globalization.CultureInfo]::InvariantCulture)
}

function Format-PptxColorLabel {
    param([string]$Hex)
    if ([string]::IsNullOrEmpty($Hex)) { return "" }
    switch ($Hex.ToUpperInvariant()) {
        "#000000" { return "黒(#000000)" }
        "#FFFFFF" { return "白(#FFFFFF)" }
        "#FF0000" { return "赤(#FF0000)" }
        "#0000FF" { return "青(#0000FF)" }
        "#008000" { return "緑(#008000)" }
        "#FFFF00" { return "黄(#FFFF00)" }
        default { return $Hex.ToUpperInvariant() }
    }
}

function Convert-PptColorToHex {
    # Office の RGB は BGR の整数
    param($Color)
    try {
        $c = [int64]$Color
        if ($c -lt 0) { return "" }
        $r = $c -band 0xFF
        $g = ($c -shr 8) -band 0xFF
        $b = ($c -shr 16) -band 0xFF
        return ("#{0:X2}{1:X2}{2:X2}" -f $r, $g, $b)
    } catch { return "" }
}

function Escape-CsvFieldPptx {
    param([string]$Text)
    if ($null -eq $Text) { return "" }
    if ($Text.Contains(",") -or $Text.Contains('"') -or $Text.Contains("`r") -or $Text.Contains("`n")) {
        return '"' + $Text.Replace('"', '""') + '"'
    }
    return $Text
}

function Join-CsvRowPptx {
    param([object[]]$Fields)
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($f in $Fields) { $out.Add((Escape-CsvFieldPptx -Text ([string]$f))) | Out-Null }
    return ($out -join ",")
}

function New-MdCsvBlock {
    param([string]$Heading, [string]$Header, [System.Collections.Generic.List[string]]$Rows)
    if ($null -eq $Rows -or $Rows.Count -eq 0) { return "" }
    $crlf = "`r`n"
    $body = $Header + $crlf + ($Rows -join $crlf)
    $bt = [string][char]96
    $fence = $bt * 3
    while ($body.Contains($fence)) { $fence += $bt }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append($Heading + $crlf + $crlf)
    [void]$sb.Append($fence + "csv" + $crlf)
    [void]$sb.Append($body + $crlf)
    [void]$sb.Append($fence + $crlf + $crlf)
    return $sb.ToString()
}

$script:PptxShapeHeader = [FastPptxMdParser]::ShapeHeader
$script:PptxChartHeader = [FastPptxMdParser]::ChartHeader

# ===== PowerPoint COM 読み取り =====
function Format-ComPptxRun {
    param($Run)
    $text = ""
    try { $text = [string]$Run.Text } catch { }
    if ([string]::IsNullOrEmpty($text)) { return "" }
    $text = $text -replace "[\x0b\r\n]", " "
    $b = $false; $i = $false
    try { if ([int]$Run.Font.Bold -eq -1) { $b = $true } } catch { }
    try { if ([int]$Run.Font.Italic -eq -1) { $i = $true } } catch { }
    $m = [regex]::Match($text, "^(\s*)(.*?)(\s*)$")
    $lead = $m.Groups[1].Value; $core = $m.Groups[2].Value; $trail = $m.Groups[3].Value
    if ($core.Length -eq 0) { return $text }
    if ($b -and $i) { $core = "***" + $core + "***" }
    elseif ($b) { $core = "**" + $core + "**" }
    elseif ($i) { $core = "*" + $core + "*" }
    $url = ""
    try {
        $hl = $Run.ActionSettings.Item(1).Hyperlink
        if ($null -ne $hl) { $url = [string]$hl.Address }
    } catch { }
    if ($url) { $core = "[" + $core + "](" + $url + ")" }
    return $lead + $core + $trail
}

function Get-ComPptxParagraphLines {
    param($TextRange, [bool]$PlaceholderBullets)
    $lines = New-Object System.Collections.Generic.List[string]
    if ($null -eq $TextRange) { return ,$lines }
    $paras = $null
    try { $paras = $TextRange.Paragraphs() } catch { }
    if ($null -eq $paras) { return ,$lines }
    $count = [int]$paras.Count
    for ($pi = 1; $pi -le $count; $pi++) {
        $p = $paras.Item($pi)
        $sb = New-Object System.Text.StringBuilder
        try {
            $runs = $p.Runs()
            $rc = [int]$runs.Count
            for ($ri = 1; $ri -le $rc; $ri++) {
                [void]$sb.Append((Format-ComPptxRun -Run $runs.Item($ri)))
            }
        } catch {
            try { [void]$sb.Append(([string]$p.Text)) } catch { }
        }
        $text = $sb.ToString().Trim()
        if ([string]::IsNullOrEmpty($text)) { continue }
        $lvl = 1
        try { $lvl = [int]$p.IndentLevel } catch { }
        if ($lvl -lt 1) { $lvl = 1 }
        $indent = " " * (($lvl - 1) * 2)
        $btype = 0
        try { $btype = [int]$p.ParagraphFormat.Bullet.Type } catch { }
        $visible = $false
        try { $visible = ([int]$p.ParagraphFormat.Bullet.Visible -eq -1) } catch { }
        if ($visible -and $btype -eq 2) {
            $n = $pi
            try { $n = [int]$p.ParagraphFormat.Bullet.Number } catch { }
            $lines.Add($indent + [string]$n + ". " + $text) | Out-Null
        } elseif ($visible -and ($btype -eq 1 -or $PlaceholderBullets)) {
            $lines.Add($indent + "- " + $text) | Out-Null
        } else {
            $lines.Add($text) | Out-Null
        }
    }
    return ,$lines
}

function Get-ComPptxPlainText {
    param($Shape)
    try {
        if ($Shape.HasTextFrame -and $Shape.TextFrame.HasText) {
            return (([string]$Shape.TextFrame.TextRange.Text) -replace "[\x0b\r]", " ").Trim()
        }
    } catch { }
    return ""
}

function Get-ComPptxPlaceholderType {
    param($Shape)
    try {
        if ([int]$Shape.Type -eq 14) { return [int]$Shape.PlaceholderFormat.Type }
    } catch { }
    return -1
}

function Add-ComPptxShapeRow {
    param($Shape, [int]$Z, [string]$Parent, [System.Collections.Generic.List[string]]$Rows)
    $id = ""; $name = ""; $kind = "オートシェイプ"; $prst = ""
    try { $id = [string]$Shape.Id } catch { }
    try { $name = [string]$Shape.Name } catch { }
    $type = 0
    try { $type = [int]$Shape.Type } catch { }
    switch ($type) {
        6 { $kind = "グループ" }
        9 { $kind = "コネクタ" }
        11 { $kind = "画像" }
        13 { $kind = "画像" }
        17 { $kind = "テキストボックス" }
        14 { $kind = "プレースホルダー" }
        default { $kind = "オートシェイプ" }
    }
    if ($kind -ne "グループ" -and $kind -ne "画像") {
        try { $prst = [string][int]$Shape.AutoShapeType } catch { }
    }
    $visible = "表示"
    try { if ([int]$Shape.Visible -eq 0) { $visible = "非表示" } } catch { }
    $left = ""; $top = ""; $width = ""; $height = ""; $rot = "0"; $flip = ""
    try { $left = Format-PptxPt ([double]$Shape.Left) } catch { }
    try { $top = Format-PptxPt ([double]$Shape.Top) } catch { }
    try { $width = Format-PptxPt ([double]$Shape.Width) } catch { }
    try { $height = Format-PptxPt ([double]$Shape.Height) } catch { }
    try {
        $rv = [double]$Shape.Rotation
        if ($rv -ne 0) { $rot = Format-PptxPt $rv }
    } catch { }
    try {
        $fh = ([int]$Shape.HorizontalFlip -eq -1)
        $fv = ([int]$Shape.VerticalFlip -eq -1)
        if ($fh -and $fv) { $flip = "水平・垂直" } elseif ($fh) { $flip = "水平" } elseif ($fv) { $flip = "垂直" }
    } catch { }
    $text = ""; $strike = "なし"; $fontColor = ""; $font = ""; $fontSize = ""; $bold = ""
    if ($kind -ne "画像" -and $kind -ne "グループ") {
        try {
            if ($Shape.HasTextFrame -and $Shape.TextFrame.HasText) {
                $tr = $Shape.TextFrame.TextRange
                $text = (([string]$tr.Text) -replace "\x0b", "`n").TrimEnd([char]13, [char]10)
                try { $fontColor = Format-PptxColorLabel (Convert-PptColorToHex $tr.Font.Color.RGB) } catch { }
                try { $font = [string]$tr.Font.Name } catch { }
                try { $fontSize = ([double]$tr.Font.Size).ToString("0.##", [System.Globalization.CultureInfo]::InvariantCulture) } catch { }
                try { if ([int]$tr.Font.Bold -eq -1) { $bold = "あり" } else { $bold = "なし" } } catch { }
            }
        } catch { }
    }
    $fill = ""; $line = ""; $lineStyle = ""
    if ($kind -ne "画像") {
        try { if ([int]$Shape.Fill.Visible -eq -1) { $fill = Format-PptxColorLabel (Convert-PptColorToHex $Shape.Fill.ForeColor.RGB) } else { $fill = "なし" } } catch { }
        try {
            if ([int]$Shape.Line.Visible -eq -1) {
                $line = Format-PptxColorLabel (Convert-PptColorToHex $Shape.Line.ForeColor.RGB)
                $lineStyle = [string][int]$Shape.Line.DashStyle
            } else { $line = "なし" }
        } catch { }
    }
    $cs = ""; $ce = ""; $arrow = ""
    if ($kind -eq "コネクタ") {
        try { if ([int]$Shape.ConnectorFormat.BeginConnected -eq -1) { $cs = [string]$Shape.ConnectorFormat.BeginConnectedShape.Id } } catch { }
        try { if ([int]$Shape.ConnectorFormat.EndConnected -eq -1) { $ce = [string]$Shape.ConnectorFormat.EndConnectedShape.Id } } catch { }
        $parts = New-Object System.Collections.Generic.List[string]
        try { $h = [int]$Shape.Line.BeginArrowheadStyle; if ($h -gt 1) { $parts.Add("始点:" + $h) | Out-Null } } catch { }
        try { $t = [int]$Shape.Line.EndArrowheadStyle; if ($t -gt 1) { $parts.Add("終点:" + $t) | Out-Null } } catch { }
        if ($parts.Count -gt 0) { $arrow = $parts -join " / " } else { $arrow = "なし" }
    }
    $alt = ""
    try { $alt = [string]$Shape.AlternativeText } catch { }
    $row = @($id, $name, $kind, $prst, [string]$Z, $visible, $Parent, "slide", $left, $top, $width, $height, $rot, $flip, "", "", $text, $strike, $fontColor, $font, $fontSize, $bold, $fill, $line, $lineStyle, $cs, $ce, $arrow, "", $alt)
    $Rows.Add((Join-CsvRowPptx -Fields $row)) | Out-Null
}

function Get-ComPptxChartTypeName {
    param($Chart)
    $t = 0
    try { $t = [int]$Chart.ChartType } catch { return "" }
    if ($t -ge 51 -and $t -le 62) { return "縦棒グラフ" }
    if ($t -ge 63 -and $t -le 72) { return "横棒グラフ" }
    switch ($t) {
        -4100 { return "3D縦棒グラフ" }
        4 { return "折れ線グラフ" }
        65 { return "折れ線グラフ" }
        5 { return "円グラフ" }
        -4102 { return "円グラフ（3D）" }
        -4169 { return "散布図" }
        1 { return "面グラフ" }
        -4098 { return "ドーナツグラフ" }
        -4151 { return "レーダーチャート" }
        15 { return "バブルチャート" }
        default { return "グラフ種類コード " + $t }
    }
}

function Add-ComPptxChartRows {
    param($Shape, [System.Collections.Generic.List[string]]$Rows)
    $id = ""; $name = ""
    try { $id = [string]$Shape.Id } catch { }
    try { $name = [string]$Shape.Name } catch { }
    $left = ""; $top = ""; $width = ""; $height = ""
    try { $left = Format-PptxPt ([double]$Shape.Left) } catch { }
    try { $top = Format-PptxPt ([double]$Shape.Top) } catch { }
    try { $width = Format-PptxPt ([double]$Shape.Width) } catch { }
    try { $height = Format-PptxPt ([double]$Shape.Height) } catch { }
    $chart = $Shape.Chart
    $kind = Get-ComPptxChartTypeName -Chart $chart
    $title = ""; $legend = ""; $xt = ""; $yt = ""
    try { if ($chart.HasTitle) { $title = [string]$chart.ChartTitle.Text } } catch { }
    try {
        if ($chart.HasLegend) {
            switch ([int]$chart.Legend.Position) {
                -4107 { $legend = "下" }
                -4160 { $legend = "上" }
                -4131 { $legend = "左" }
                -4152 { $legend = "右" }
                2 { $legend = "右上" }
                default { $legend = [string][int]$chart.Legend.Position }
            }
        }
    } catch { }
    try { $ax = $chart.Axes(1); if ($ax.HasTitle) { $xt = [string]$ax.AxisTitle.Text } } catch { }
    try { $ay = $chart.Axes(2); if ($ay.HasTitle) { $yt = [string]$ay.AxisTitle.Text } } catch { }
    $head = @($id, $name, $kind, $title, $legend, $xt, $yt, "slide", "", "", $left, $top, $width, $height)
    $series = $null
    try { $series = $chart.SeriesCollection() } catch { }
    $n = 0
    if ($null -ne $series) { try { $n = [int]$series.Count } catch { } }
    if ($n -eq 0) {
        $Rows.Add((Join-CsvRowPptx -Fields ($head + @("", "", "", "", "", "", "", "")))) | Out-Null
        return
    }
    for ($i = 1; $i -le $n; $i++) {
        $s = $series.Item($i)
        $sn = ""; $formula = ""; $cats = ""; $vals = ""
        try { $sn = [string]$s.Name } catch { }
        try { $formula = [string]$s.Formula } catch { }
        try {
            $xv = @($s.XValues)
            $cats = (($xv | ForEach-Object { [string]$_ }) -join "; ")
        } catch { }
        try {
            $vv = @($s.Values)
            $vals = (($vv | ForEach-Object { [string]$_ }) -join "; ")
        } catch { }
        $note = "PowerPoint COM: 系列名・カテゴリ・値は表示値"
        $Rows.Add((Join-CsvRowPptx -Fields ($head + @([string]$i, $sn, "", "", $formula, $cats, $vals, $note)))) | Out-Null
    }
}

function Add-ComPptxSmartArtLines {
    param($Shape, [System.Collections.Generic.List[string]]$Lines)
    try {
        $nodes = $Shape.SmartArt.AllNodes
        $n = [int]$nodes.Count
        for ($i = 1; $i -le $n; $i++) {
            $node = $nodes.Item($i)
            $lvl = 1
            try { $lvl = [int]$node.Level } catch { }
            if ($lvl -lt 1) { $lvl = 1 }
            $t = ""
            try { $t = ([string]$node.TextFrame2.TextRange.Text).Trim() } catch { }
            if ([string]::IsNullOrEmpty($t)) {
                try { $t = ([string]$node.TextFrame.TextRange.Text).Trim() } catch { }
            }
            $t = $t -replace "[\x0b\r\n]+", " "
            if ($t.Length -gt 0) { $Lines.Add((" " * (($lvl - 1) * 2)) + "- " + $t) | Out-Null }
        }
    } catch { }
}

function Add-ComPptxShapes {
    param(
        $Shapes,
        [string]$Parent,
        [ref]$Z,
        [System.Collections.Generic.List[string]]$ShapeRows,
        [System.Collections.Generic.List[string]]$ChartRows,
        [System.Collections.Generic.List[string]]$SmartLines,
        [bool]$IncludeSmartArt
    )
    $n = 0
    try { $n = [int]$Shapes.Count } catch { }
    for ($i = 1; $i -le $n; $i++) {
        $shp = $Shapes.Item($i)
        $type = 0
        try { $type = [int]$shp.Type } catch { }
        $hasChart = $false; $hasTable = $false; $hasSmart = $false
        try { $hasChart = ([int]$shp.HasChart -eq -1) } catch { }
        try { $hasTable = ([int]$shp.HasTable -eq -1) } catch { }
        try { $hasSmart = ([int]$shp.HasSmartArt -eq -1) } catch { }
        if ($hasTable) { continue }
        if ($hasChart) {
            $Z.Value = $Z.Value + 1
            try { Add-ComPptxChartRows -Shape $shp -Rows $ChartRows } catch { }
            continue
        }
        if ($hasSmart -or $type -eq 24) {
            if ($IncludeSmartArt) { Add-ComPptxSmartArtLines -Shape $shp -Lines $SmartLines }
            continue
        }
        $pht = Get-ComPptxPlaceholderType -Shape $shp
        if ($pht -eq 13 -or $pht -eq 15 -or $pht -eq 16) { continue }
        $Z.Value = $Z.Value + 1
        Add-ComPptxShapeRow -Shape $shp -Z $Z.Value -Parent $Parent -Rows $ShapeRows
        if ($type -eq 6) {
            $gid = ""
            try { $gid = [string]$shp.Id } catch { }
            try {
                Add-ComPptxShapes -Shapes $shp.GroupItems -Parent $gid -Z $Z -ShapeRows $ShapeRows -ChartRows $ChartRows -SmartLines $SmartLines -IncludeSmartArt $IncludeSmartArt
            } catch { }
        }
    }
}

function Convert-PptxComToMarkdown {
    param(
        $App,
        [string]$Path,
        [string]$RelPath,
        [bool]$IncludeNotes = $true,
        [bool]$IncludeSmartArt = $true,
        [bool]$IncludeShapes = $true,
        [bool]$IncludeHidden = $false
    )
    $crlf = "`r`n"
    $pres = $null
    $sb = New-Object System.Text.StringBuilder
    try {
        # ReadOnly = msoTrue, Untitled = msoFalse, WithWindow = msoFalse
        $pres = $App.Presentations.Open($Path, $true, $false, $false)
        [void]$sb.Append("## " + $RelPath + $crlf + $crlf)

        $title = ""; $creator = ""; $created = ""; $modified = ""
        try { $title = [string]$pres.BuiltInDocumentProperties.Item("Title").Value } catch { }
        try { $creator = [string]$pres.BuiltInDocumentProperties.Item("Author").Value } catch { }
        try { $created = ([datetime]$pres.BuiltInDocumentProperties.Item("Creation date").Value).ToString("yyyy-MM-ddTHH:mm:ssZ") } catch { }
        try { $modified = ([datetime]$pres.BuiltInDocumentProperties.Item("Last save time").Value).ToString("yyyy-MM-ddTHH:mm:ssZ") } catch { }
        if ($title -or $creator -or $created -or $modified) {
            [void]$sb.Append("### 文書のプロパティ" + $crlf + $crlf)
            if ($title) { [void]$sb.Append("- タイトル: " + $title + $crlf) }
            if ($creator) { [void]$sb.Append("- 作成者: " + $creator + $crlf) }
            if ($created) { [void]$sb.Append("- 作成日時: " + $created + $crlf) }
            if ($modified) { [void]$sb.Append("- 更新日時: " + $modified + $crlf) }
            [void]$sb.Append($crlf)
        }

        $slideCount = [int]$pres.Slides.Count
        for ($si = 1; $si -le $slideCount; $si++) {
            $slide = $pres.Slides.Item($si)
            $hidden = $false
            try { $hidden = ([int]$slide.SlideShowTransition.Hidden -eq -1) } catch { }
            if ($hidden -and -not $IncludeHidden) { continue }

            $slideTitle = ""
            $body = New-Object System.Collections.Generic.List[string]
            $shapeCount = 0
            try { $shapeCount = [int]$slide.Shapes.Count } catch { }
            for ($k = 1; $k -le $shapeCount; $k++) {
                $shp = $slide.Shapes.Item($k)
                $pht = Get-ComPptxPlaceholderType -Shape $shp
                if ($pht -eq 1 -or $pht -eq 3) {
                    if (-not $slideTitle) { $slideTitle = Get-ComPptxPlainText -Shape $shp }
                    continue
                }
                if ($pht -eq 13 -or $pht -eq 15 -or $pht -eq 16) { continue }
                $hasTable = $false
                try { $hasTable = ([int]$shp.HasTable -eq -1) } catch { }
                if ($hasTable) {
                    $tb = $shp.Table
                    $rowsN = [int]$tb.Rows.Count
                    $colsN = [int]$tb.Columns.Count
                    $tl = New-Object System.Collections.Generic.List[string]
                    for ($r = 1; $r -le $rowsN; $r++) {
                        $cells = New-Object System.Collections.Generic.List[string]
                        for ($c = 1; $c -le $colsN; $c++) {
                            $ct = ""
                            try { $ct = [string]$tb.Cell($r, $c).Shape.TextFrame.TextRange.Text } catch { }
                            $cells.Add((Escape-MdCell -Text ($ct -replace "\x0b", " "))) | Out-Null
                        }
                        $tl.Add("| " + ($cells -join " | ") + " |") | Out-Null
                        if ($r -eq 1) {
                            $sep = New-Object System.Collections.Generic.List[string]
                            for ($c = 1; $c -le $colsN; $c++) { $sep.Add("---") | Out-Null }
                            $tl.Add("| " + ($sep -join " | ") + " |") | Out-Null
                        }
                    }
                    $body.Add(($tl -join $crlf)) | Out-Null
                    continue
                }
                $isText = $false
                $phBullets = $false
                if ($pht -eq 2 -or $pht -eq 7) { $isText = $true; $phBullets = $true }
                elseif ($pht -eq 4) { $isText = $true; $phBullets = $false }
                else {
                    $type = 0
                    try { $type = [int]$shp.Type } catch { }
                    if ($type -eq 17) { $isText = $true }
                }
                if ($isText) {
                    try {
                        if ($shp.HasTextFrame -and $shp.TextFrame.HasText) {
                            $ls = Get-ComPptxParagraphLines -TextRange $shp.TextFrame.TextRange -PlaceholderBullets $phBullets
                            foreach ($l in $ls) { $body.Add($l) | Out-Null }
                        }
                    } catch { }
                }
            }

            $head = "### スライド " + $si
            if ($slideTitle) { $head += ": " + $slideTitle }
            if ($hidden) { $head += "（非表示）" }
            [void]$sb.Append($head + $crlf + $crlf)
            $prevBody = $null
            foreach ($b in $body) {
                $isTable = $b.StartsWith("|")
                if ($null -ne $prevBody -and ($isTable -or $prevBody.StartsWith("|"))) { [void]$sb.Append($crlf) }
                [void]$sb.Append($b + $crlf)
                $prevBody = $b
            }
            if ($body.Count -gt 0) { [void]$sb.Append($crlf) }

            if ($IncludeNotes) {
                $notes = New-Object System.Collections.Generic.List[string]
                try {
                    foreach ($ns in $slide.NotesPage.Shapes) {
                        $nt = -1
                        try { $nt = [int]$ns.PlaceholderFormat.Type } catch { }
                        if ($nt -eq 2) {
                            try {
                                if ($ns.HasTextFrame -and $ns.TextFrame.HasText) {
                                    foreach ($p in $ns.TextFrame.TextRange.Paragraphs()) {
                                        $t = (([string]$p.Text) -replace "[\x0b\r]", "").Trim()
                                        if ($t) { $notes.Add($t) | Out-Null }
                                    }
                                }
                            } catch { }
                        }
                    }
                } catch { }
                if ($notes.Count -gt 0) {
                    [void]$sb.Append("#### 発表者ノート" + $crlf + $crlf + ($notes -join $crlf) + $crlf + $crlf)
                }
            }

            $shapeRows = New-Object System.Collections.Generic.List[string]
            $chartRows = New-Object System.Collections.Generic.List[string]
            $smartLines = New-Object System.Collections.Generic.List[string]
            $z = 0
            try {
                Add-ComPptxShapes -Shapes $slide.Shapes -Parent "" -Z ([ref]$z) -ShapeRows $shapeRows -ChartRows $chartRows -SmartLines $smartLines -IncludeSmartArt $IncludeSmartArt
            } catch { }
            if ($IncludeSmartArt -and $smartLines.Count -gt 0) {
                [void]$sb.Append("#### SmartArt" + $crlf + $crlf + ($smartLines -join $crlf) + $crlf + $crlf)
            }
            if ($IncludeShapes) {
                [void]$sb.Append((New-MdCsvBlock -Heading "#### 図形・画像" -Header $script:PptxShapeHeader -Rows $shapeRows))
                [void]$sb.Append((New-MdCsvBlock -Heading "#### グラフ" -Header $script:PptxChartHeader -Rows $chartRows))
            }
        }
        return $sb.ToString().TrimEnd([char]13, [char]10) + $crlf
    } finally {
        if ($null -ne $pres) {
            try { $pres.Close() } catch { }
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
        }
    }
}

function New-PowerPointComApp {
    $app = New-Object -ComObject PowerPoint.Application
    try { $app.DisplayAlerts = 1 } catch { }
    return $app
}
# ===== 設定 =====
$scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$configPath = Join-Path $scriptDir "pptx_to_md_settings.json"
$script:ConfigLoadWarning = ""

function Load-Config {
    if (Test-Path -LiteralPath $configPath) {
        try {
            $jsonText = [System.IO.File]::ReadAllText($configPath, [System.Text.Encoding]::UTF8)
            return $jsonText | ConvertFrom-Json
        } catch {
            $script:ConfigLoadWarning = "設定ファイルを読み込めなかったため、初期値を使います: $configPath ($($_.Exception.Message))"
            return $null
        }
    }
    return $null
}

function Save-Config {
    param(
        [string]$SrcDir,
        [string]$OutDir,
        [string]$Prefix,
        [string]$TargetCount,
        [bool]$IncludeSubFolderName,
        [bool]$UseFastRead,
        [bool]$IncludeNotes,
        [bool]$IncludeSmartArt,
        [bool]$IncludeShapes,
        [bool]$IncludeHidden,
        [bool]$IncludePpt,
        [bool]$ExportImagesToPdf = $true,
        [string]$ImagePdfPaper = "A2",
        [string]$ImagePdfOrientation = "横",
        [int]$ImagePdfCols = 2,
        [int]$ImagePdfRows = 2,
        [int]$ImagePdfJpegQuality = 80,
        [int]$ImagePdfMaxWidthPx = 0,
        [int]$ImagePdfMaxPages = 50,
        [double]$ImagePdfMaxSizeMb = 150
    )
    $obj = [PSCustomObject]@{
        SrcDir               = $SrcDir
        OutDir               = $OutDir
        Prefix               = $Prefix
        TargetCount          = $TargetCount
        IncludeSubFolderName = $IncludeSubFolderName
        UseFastRead          = $UseFastRead
        IncludeNotes         = $IncludeNotes
        IncludeSmartArt      = $IncludeSmartArt
        IncludeShapes        = $IncludeShapes
        IncludeHidden        = $IncludeHidden
        IncludePpt           = $IncludePpt
        ExportImagesToPdf    = $ExportImagesToPdf
        ImagePdfPaper        = $ImagePdfPaper
        ImagePdfOrientation  = $ImagePdfOrientation
        ImagePdfCols         = $ImagePdfCols
        ImagePdfRows         = $ImagePdfRows
        ImagePdfJpegQuality  = $ImagePdfJpegQuality
        ImagePdfMaxWidthPx   = $ImagePdfMaxWidthPx
        ImagePdfMaxPages     = $ImagePdfMaxPages
        ImagePdfMaxSizeMb    = $ImagePdfMaxSizeMb
    }
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $json = $obj | ConvertTo-Json -Depth 2
    [System.IO.File]::WriteAllText($configPath, $json, $utf8NoBom)
}

function Get-CfgBool {
    param($Cfg, [string]$Name, [bool]$Default)
    if ($null -ne $Cfg -and $null -ne $Cfg.PSObject.Properties[$Name]) { return [bool]$Cfg.$Name }
    return $Default
}

function Get-CfgText {
    param($Cfg, [string]$Name, [string]$Default)
    if ($null -ne $Cfg -and $null -ne $Cfg.PSObject.Properties[$Name] -and -not [string]::IsNullOrEmpty([string]$Cfg.$Name)) { return [string]$Cfg.$Name }
    return $Default
}

function New-PptxImagePdfOptions {
    param(
        [string]$Paper = "A2",
        [string]$Orientation = "横",
        [int]$Cols = 2,
        [int]$Rows = 2,
        [int]$JpegQuality = 80,
        [int]$MaxWidthPx = 0,
        [int]$MaxPages = 50,
        [double]$MaxSizeMb = 150
    )
    $o = New-Object PptxImagePdfOptions
    if ($Paper) { $o.PaperSize = $Paper }
    if ($Orientation) { $o.Orientation = $Orientation }
    if ($Cols -ge 1) { $o.Cols = $Cols }
    if ($Rows -ge 1) { $o.Rows = $Rows }
    if ($JpegQuality -ge 1) { $o.JpegQuality = [Math]::Min(100, $JpegQuality) }
    if ($MaxWidthPx -ge 0) { $o.MaxWidthPx = $MaxWidthPx }
    if ($MaxPages -ge 0) { $o.MaxPages = $MaxPages }
    if ($MaxSizeMb -ge 0) { $o.MaxSizeMB = $MaxSizeMb }
    return $o
}

# ===== 変換本体 =====
function Invoke-PptxToMd {
    param(
        [string]$SrcDir,
        [string]$OutDir,
        [string]$Prefix,
        [int]$TargetCount,
        [bool]$IncludeSubFolderName,
        [bool]$UseFastRead,
        [bool]$IncludeNotes,
        [bool]$IncludeSmartArt,
        [bool]$IncludeShapes,
        [bool]$IncludeHidden,
        [bool]$IncludePpt,
        [System.Windows.Forms.Label]$StatusLabel,
        [bool]$SuppressDialogs = $false,
        [bool]$ExportImagesToPdf = $true,
        [string]$ImagePdfPaper = "A2",
        [string]$ImagePdfOrientation = "横",
        [int]$ImagePdfCols = 2,
        [int]$ImagePdfRows = 2,
        [int]$ImagePdfJpegQuality = 80,
        [int]$ImagePdfMaxWidthPx = 0,
        [int]$ImagePdfMaxPages = 50,
        [double]$ImagePdfMaxSizeMb = 150
    )

    if ($TargetCount -le 0) {
        throw "出力ファイル数は 1 以上の整数を指定してください。"
    }
    if (Test-Path -LiteralPath $OutDir -PathType Leaf) {
        throw "保存先に同じ名前のファイルがあるため、フォルダを作成できません: $OutDir"
    }
    if (-not (Test-Path -LiteralPath $OutDir)) {
        New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
    }

    $targetExts = @{ ".pptx" = $true; ".pptm" = $true }
    if ($IncludePpt) { $targetExts[".ppt"] = $true }

    $files = @(Get-ChildItem -LiteralPath $SrcDir -Recurse -File |
        Where-Object {
            $targetExts.ContainsKey($_.Extension.ToLower()) -and
            (-not $_.Name.StartsWith("~$"))
        } |
        Sort-Object FullName)

    if ($files.Count -eq 0) {
        if (-not $SuppressDialogs) { [System.Windows.Forms.MessageBox]::Show("対象の .pptx / .pptm ファイルが見つかりませんでした。", "情報") | Out-Null }
        return
    }

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    $logFileName = Build-OutputFileName -Prefix $Prefix -SubFolders $null -BaseFileName "process_log.txt"
    $logOutPath = Join-Path $OutDir $logFileName
    $script:LastLogPath = $logOutPath
    $script:LastErrorFile = ""
    $startStamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    [System.IO.File]::WriteAllText($logOutPath, "=== PowerPoint Markdown化ツール 処理ログ ($startStamp) ===`r`n対象フォルダ: $SrcDir`r`n対象ファイル数: $($files.Count) 件`r`n`r`n", $utf8Bom)

    [int]$fastOkCount = 0
    [int]$fallbackCount = 0
    [int]$comOkCount = 0
    [int]$comErrCount = 0
    $baseLen = $SrcDir.TrimEnd('\', '/').Length
    $docItems = New-Object System.Collections.ArrayList
    $imgExporter = $null
    $imgOptions = $null
    if ($ExportImagesToPdf) {
        $imgExporter = New-Object PptxImagePdfExporter($true)
        $imgOptions = New-PptxImagePdfOptions -Paper $ImagePdfPaper -Orientation $ImagePdfOrientation -Cols $ImagePdfCols -Rows $ImagePdfRows -JpegQuality $ImagePdfJpegQuality -MaxWidthPx $ImagePdfMaxWidthPx -MaxPages $ImagePdfMaxPages -MaxSizeMb $ImagePdfMaxSizeMb
    }
    $ppt = $null

    try {
        $fileIdx = 0
        foreach ($file in $files) {
            $script:LastErrorFile = $file.FullName
            $fileIdx++
            $relPath = $file.FullName.Substring($baseLen).TrimStart('\', '/').Replace('\', '/')
            $relDir = $file.DirectoryName.Substring($baseLen).TrimStart('\', '/')
            $subFolders = if ($IncludeSubFolderName -and -not [string]::IsNullOrEmpty($relDir)) { @($relDir -split '[\\/]') } else { @() }
            $groupKey = if ($IncludeSubFolderName) { $relDir } else { "" }

            if ($StatusLabel) {
                $StatusLabel.Text = "処理中 ($fileIdx / $($files.Count)): $($file.Name)"
                [System.Windows.Forms.Application]::DoEvents()
            }

            $ext = $file.Extension.ToLower()
            $md = $null
            $parsedFast = $false
            if ($UseFastRead -and ($ext -eq ".pptx" -or $ext -eq ".pptm")) {
                try {
                    $res = [FastPptxMdParser]::ParsePresentation($file.FullName, $relPath, $IncludeNotes, $IncludeSmartArt, $IncludeShapes, $IncludeHidden)
                    $md = $res.Markdown
                    $parsedFast = $true
                    $fastOkCount++
                    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    [System.IO.File]::AppendAllText($logOutPath, "[$ts] [OK:高速読込] $relPath (スライド $($res.SlideCount) 枚 / 非表示スキップ $($res.HiddenSkipped) 枚)`r`n", $utf8Bom)
                } catch {
                    $parsedFast = $false
                    $fallbackCount++
                    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    [System.IO.File]::AppendAllText($logOutPath, "[$ts] [WARN:高速読込不可→PowerPoint COMへ切替] $relPath : $($_.Exception.Message)`r`n", $utf8Bom)
                }
            }

            if (-not $parsedFast) {
                try {
                    if ($null -eq $ppt) { $ppt = New-PowerPointComApp }
                    if ($StatusLabel) {
                        $StatusLabel.Text = "処理中 ($fileIdx / $($files.Count)): $($file.Name) [PowerPoint経由で読込中...]"
                        [System.Windows.Forms.Application]::DoEvents()
                    }
                    $md = Convert-PptxComToMarkdown -App $ppt -Path $file.FullName -RelPath $relPath -IncludeNotes $IncludeNotes -IncludeSmartArt $IncludeSmartArt -IncludeShapes $IncludeShapes -IncludeHidden $IncludeHidden
                    $comOkCount++
                    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    [System.IO.File]::AppendAllText($logOutPath, "[$ts] [OK:PowerPoint COM読込] $relPath`r`n", $utf8Bom)
                } catch {
                    $comErrCount++
                    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    [System.IO.File]::AppendAllText($logOutPath, "[$ts] [ERROR:COM処理失敗] $relPath`r`n  Exception: $($_.Exception.Message)`r`n", $utf8Bom)
                    continue
                }
            }

            if ($null -eq $md) { continue }
            if ($ExportImagesToPdf -and $null -ne $imgExporter) {
                try {
                    $beforeImg = $imgExporter.Records.Count
                    $beforeWarn = $imgExporter.Warnings.Count
                    $md = $imgExporter.ProcessMarkdown($md, $file.FullName, $relPath, $imgOptions)
                    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    [System.IO.File]::AppendAllText($logOutPath, "[$ts] [画像PDF] $relPath : 画像 $($imgExporter.Records.Count - $beforeImg) 件`r`n", $utf8Bom)
                    for ($wi = $beforeWarn; $wi -lt $imgExporter.Warnings.Count; $wi++) {
                        [System.IO.File]::AppendAllText($logOutPath, "[$ts] [WARN:画像PDF] $($imgExporter.Warnings[$wi])`r`n", $utf8Bom)
                    }
                } catch {
                    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    [System.IO.File]::AppendAllText($logOutPath, "[$ts] [WARN:画像PDF処理失敗] $relPath : $($_.Exception.Message)`r`n", $utf8Bom)
                }
            }
            $block = $md.TrimEnd([char]13, [char]10) + "`r`n`r`n"
            $docItems.Add([PSCustomObject]@{
                OutFile    = ""
                GroupKey   = $groupKey
                SubFolders = $subFolders
                RelPath    = $relPath
                Chars      = $block.Length
                Block      = $block
            }) | Out-Null
        }
    } finally {
        if ($null -ne $ppt) {
            try { $ppt.Quit() } catch { }
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }

    if ($docItems.Count -eq 0) {
        if (-not $SuppressDialogs) { [System.Windows.Forms.MessageBox]::Show("出力できるプレゼンテーションがありませんでした。`n処理ログ: $logOutPath", "情報") | Out-Null }
        return
    }

    # 分割保存
    $groupKeys = New-Object System.Collections.Generic.List[string]
    $groupMap = @{}
    foreach ($item in $docItems) {
        if (-not $groupMap.ContainsKey($item.GroupKey)) {
            $groupKeys.Add($item.GroupKey)
            $groupMap[$item.GroupKey] = New-Object System.Collections.ArrayList
        }
        $groupMap[$item.GroupKey].Add($item) | Out-Null
    }
    $allIndex = New-Object System.Collections.ArrayList
    $partStats = New-Object System.Collections.ArrayList

    foreach ($gk in $groupKeys) {
        $groupItems = $groupMap[$gk]
        $subFolders = $groupItems[0].SubFolders
        $actualParts = [Math]::Min($TargetCount, $groupItems.Count)
        $perPart = [Math]::Ceiling($groupItems.Count / [double]$actualParts)
        $partNum = 1
        for ($start = 0; $start -lt $groupItems.Count; $start += $perPart) {
            $end = [Math]::Min($start + $perPart, $groupItems.Count) - 1
            $entries = @($groupItems[$start..$end])
            $fileName = Build-OutputFileName -Prefix $Prefix -SubFolders $subFolders -BaseFileName ("merged_pptx_{0:D3}.txt" -f $partNum)
            $outPath = Join-Path $OutDir $fileName
            $hsb = New-Object System.Text.StringBuilder
            [void]$hsb.Append("# PowerPoint Markdown変換 ($fileName)`r`n`r`n")
            [void]$hsb.Append("- **収録ファイル数**: $($entries.Count) 件`r`n`r`n")
            foreach ($e in $entries) { [void]$hsb.Append("- $($e.RelPath) ($($e.Chars) 文字)`r`n") }
            [void]$hsb.Append("`r`n---`r`n`r`n")
            foreach ($e in $entries) {
                [void]$hsb.Append($e.Block)
                $e.OutFile = $fileName
                $allIndex.Add($e) | Out-Null
            }
            [System.IO.File]::WriteAllText($outPath, $hsb.ToString(), $utf8NoBom)
            $info = Get-Item -LiteralPath $outPath
            $partStats.Add([PSCustomObject]@{ FileName = $fileName; Bytes = $info.Length; Chars = $hsb.Length }) | Out-Null
            $partNum++
        }
    }

    $indexFileName = Build-OutputFileName -Prefix $Prefix -SubFolders $null -BaseFileName "00_pptx_index.txt"
    $indexSb = New-Object System.Text.StringBuilder
    [void]$indexSb.Append("# PowerPoint インデックス`r`n`r`n")
    [void]$indexSb.Append("- **対象フォルダ**: `$SrcDir``r`n")
    [void]$indexSb.Append("- **対象ファイル数**: $($files.Count) 件`r`n")
    [void]$indexSb.Append("- **出力したファイル数**: $($docItems.Count) 件`r`n")
    [void]$indexSb.Append("- **出力分割ファイル数**: $($partStats.Count) 件`r`n`r`n")
    [void]$indexSb.Append("| 出力ファイル | ファイルパス | 文字数 |`r`n| --- | --- | ---: |`r`n")
    foreach ($item in $allIndex) {
        [void]$indexSb.Append("| $($item.OutFile) | $($item.RelPath) | $($item.Chars) |`r`n")
    }
    [System.IO.File]::WriteAllText((Join-Path $OutDir $indexFileName), $indexSb.ToString(), $utf8NoBom)

    $imgPdfNames = ""
    if ($ExportImagesToPdf -and $null -ne $imgExporter) {
        try {
            $imgBase = Build-OutputFileName -Prefix $Prefix -SubFolders $null -BaseFileName "images"
            if ($imgExporter.Records.Count -gt 0) {
                $writtenPdfs = @($imgExporter.WriteOutputs($OutDir, $imgBase, $imgOptions))
                $imgPdfNames = (($writtenPdfs | ForEach-Object { [System.IO.Path]::GetFileName($_) }) -join ", ")
                $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                [System.IO.File]::AppendAllText($logOutPath, "[$ts] [画像PDF] 抽出画像 $($imgExporter.Records.Count) 件 / PDF: $imgPdfNames / 一覧: $($imgBase)_index.csv`r`n", $utf8Bom)
            } else {
                $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                [System.IO.File]::AppendAllText($logOutPath, "[$ts] [画像PDF] 抽出画像 0 件のため PDF は作成しませんでした`r`n", $utf8Bom)
            }
        } catch {
            $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            [System.IO.File]::AppendAllText($logOutPath, "[$ts] [ERROR:画像PDF出力失敗] $($_.Exception.Message)`r`n", $utf8Bom)
        }
    }

    $endStamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    [System.IO.File]::AppendAllText($logOutPath, "`r`n=== 処理完了 ($endStamp) ===`r`n高速読込成功: $fastOkCount 件 / 高速読込不可(COM切替): $fallbackCount 件 / COM読込成功: $comOkCount 件 / COMエラー: $comErrCount 件`r`n", $utf8Bom)
    if ($StatusLabel) { $StatusLabel.Text = "完了しました。" }

    if (-not $SuppressDialogs) {
        [System.Windows.Forms.MessageBox]::Show(
            "処理が完了しました。`n対象ファイル数: $($files.Count) 件`n出力したファイル数: $($docItems.Count) 件`n出力ファイル数: $($partStats.Count) 件`n高速読込: $fastOkCount 件 / COMフォールバック: $fallbackCount 件`nCOM読込成功: $comOkCount 件 / COM読込失敗: $comErrCount 件`n処理ログ: $logOutPath`nインデックス: $indexFileName`n保存先: $OutDir",
            "完了"
        ) | Out-Null
    }
}

# ===== GUI =====
function Show-PptxToMdForm {
    $cfg = Load-Config

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "PowerPoint Markdown化・分割ツール (高速版)"
    $form.Size = New-Object System.Drawing.Size(580, 640)
    $form.StartPosition = "CenterScreen"
    $form.FormBorderStyle = "FixedDialog"
    $form.MaximizeBox = $false

    $lblSrc = New-Object System.Windows.Forms.Label
    $lblSrc.Text = "対象フォルダ:"
    $lblSrc.Location = New-Object System.Drawing.Point(15, 22)
    $lblSrc.Size = New-Object System.Drawing.Size(100, 20)
    $form.Controls.Add($lblSrc)

    $txtSrc = New-Object System.Windows.Forms.TextBox
    $txtSrc.Location = New-Object System.Drawing.Point(120, 20)
    $txtSrc.Size = New-Object System.Drawing.Size(340, 22)
    if ($cfg -and $cfg.SrcDir) { $txtSrc.Text = $cfg.SrcDir }
    $form.Controls.Add($txtSrc)

    $btnSrc = New-Object System.Windows.Forms.Button
    $btnSrc.Text = "選択..."
    $btnSrc.Location = New-Object System.Drawing.Point(470, 18)
    $btnSrc.Size = New-Object System.Drawing.Size(75, 25)
    $btnSrc.Add_Click({
        $selected = [ModernFolderPickerExcel]::ShowDialog("PowerPointファイルを含む対象フォルダを選択してください（サブフォルダ含む）", $txtSrc.Text.Trim())
        if ($selected) { $txtSrc.Text = $selected }
    }.GetNewClosure())
    $form.Controls.Add($btnSrc)

    $lblOut = New-Object System.Windows.Forms.Label
    $lblOut.Text = "保存先フォルダ:"
    $lblOut.Location = New-Object System.Drawing.Point(15, 57)
    $lblOut.Size = New-Object System.Drawing.Size(100, 20)
    $form.Controls.Add($lblOut)

    $txtOut = New-Object System.Windows.Forms.TextBox
    $txtOut.Location = New-Object System.Drawing.Point(120, 55)
    $txtOut.Size = New-Object System.Drawing.Size(340, 22)
    if ($cfg -and $cfg.OutDir) { $txtOut.Text = $cfg.OutDir }
    $form.Controls.Add($txtOut)

    $btnOut = New-Object System.Windows.Forms.Button
    $btnOut.Text = "選択..."
    $btnOut.Location = New-Object System.Drawing.Point(470, 53)
    $btnOut.Size = New-Object System.Drawing.Size(75, 25)
    $btnOut.Add_Click({
        $selected = [ModernFolderPickerExcel]::ShowDialog("保存先フォルダを選択してください", $txtOut.Text.Trim())
        if ($selected) { $txtOut.Text = $selected }
    }.GetNewClosure())
    $form.Controls.Add($btnOut)

    $lblPrefix = New-Object System.Windows.Forms.Label
    $lblPrefix.Text = "頭文字 (任意):"
    $lblPrefix.Location = New-Object System.Drawing.Point(15, 92)
    $lblPrefix.Size = New-Object System.Drawing.Size(100, 20)
    $form.Controls.Add($lblPrefix)

    $txtPrefix = New-Object System.Windows.Forms.TextBox
    $txtPrefix.Location = New-Object System.Drawing.Point(120, 90)
    $txtPrefix.Size = New-Object System.Drawing.Size(200, 22)
    if ($cfg -and $cfg.Prefix) { $txtPrefix.Text = [string]$cfg.Prefix }
    $form.Controls.Add($txtPrefix)

    $lblCount = New-Object System.Windows.Forms.Label
    $lblCount.Text = "出力ファイル数:"
    $lblCount.Location = New-Object System.Drawing.Point(15, 127)
    $lblCount.Size = New-Object System.Drawing.Size(100, 20)
    $form.Controls.Add($lblCount)

    $txtCount = New-Object System.Windows.Forms.TextBox
    $txtCount.Text = if ($cfg -and $cfg.TargetCount) { [string]$cfg.TargetCount } else { "20" }
    $txtCount.Location = New-Object System.Drawing.Point(120, 125)
    $txtCount.Size = New-Object System.Drawing.Size(80, 22)
    $form.Controls.Add($txtCount)

    function New-OptCheck([string]$text, [int]$x, [int]$y, [int]$w, [bool]$checked) {
        $c = New-Object System.Windows.Forms.CheckBox
        $c.Text = $text
        $c.Location = New-Object System.Drawing.Point($x, $y)
        $c.Size = New-Object System.Drawing.Size($w, 22)
        $c.Checked = $checked
        $form.Controls.Add($c)
        return $c
    }

    $chkSub = New-OptCheck "出力ファイル名にサブフォルダ名を含める" 120 155 340 (Get-CfgBool $cfg "IncludeSubFolderName" $true)
    $chkFast = New-OptCheck "高速読み込み（OpenXML直接解析）" 120 180 340 (Get-CfgBool $cfg "UseFastRead" $true)
    $chkNotes = New-OptCheck "発表者ノートを出力" 120 205 340 (Get-CfgBool $cfg "IncludeNotes" $true)
    $chkSmart = New-OptCheck "SmartArtを出力" 120 230 340 (Get-CfgBool $cfg "IncludeSmartArt" $true)
    $chkShapes = New-OptCheck "図形・画像・グラフを出力" 120 255 340 (Get-CfgBool $cfg "IncludeShapes" $true)
    $chkHidden = New-OptCheck "非表示スライドも出力" 120 280 340 (Get-CfgBool $cfg "IncludeHidden" $false)
    $chkPpt = New-OptCheck "旧形式 (.ppt) も対象（PowerPoint COM使用）" 120 305 380 (Get-CfgBool $cfg "IncludePpt" $false)

    $grpImg = New-Object System.Windows.Forms.GroupBox
    $grpImg.Text = "埋め込み画像 PDF 出力（NotebookLM向け）"
    $grpImg.Location = New-Object System.Drawing.Point(15, 332)
    $grpImg.Size = New-Object System.Drawing.Size(535, 128)
    $form.Controls.Add($grpImg)

    $chkImgPdf = New-Object System.Windows.Forms.CheckBox
    $chkImgPdf.Text = "埋め込み画像をPDFにまとめる（しおり付き・ID紐づけ）"
    $chkImgPdf.Location = New-Object System.Drawing.Point(12, 20)
    $chkImgPdf.Size = New-Object System.Drawing.Size(400, 22)
    $chkImgPdf.Checked = Get-CfgBool $cfg "ExportImagesToPdf" $true
    $grpImg.Controls.Add($chkImgPdf)

    function New-ImgLabel([string]$text, [int]$x, [int]$y, [int]$w) {
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $text
        $l.Location = New-Object System.Drawing.Point($x, $y)
        $l.Size = New-Object System.Drawing.Size($w, 20)
        $grpImg.Controls.Add($l)
        return $l
    }
    function New-ImgText([string]$value, [int]$x, [int]$y, [int]$w) {
        $t = New-Object System.Windows.Forms.TextBox
        $t.Text = $value
        $t.Location = New-Object System.Drawing.Point($x, $y)
        $t.Size = New-Object System.Drawing.Size($w, 22)
        $grpImg.Controls.Add($t)
        return $t
    }
    function New-ImgCombo([string[]]$items, [string]$value, [int]$x, [int]$y, [int]$w) {
        $c = New-Object System.Windows.Forms.ComboBox
        $c.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
        foreach ($it in $items) { [void]$c.Items.Add($it) }
        if ($c.Items.Contains($value)) { $c.SelectedItem = $value } else { $c.SelectedIndex = 0 }
        $c.Location = New-Object System.Drawing.Point($x, $y)
        $c.Size = New-Object System.Drawing.Size($w, 22)
        $grpImg.Controls.Add($c)
        return $c
    }

    [void](New-ImgLabel "用紙" 12 50 36)
    $cmbImgPaper = New-ImgCombo @("A4", "A3", "A2", "A1", "A0") (Get-CfgText $cfg "ImagePdfPaper" "A2") 50 46 60
    [void](New-ImgLabel "向き" 122 50 36)
    $cmbImgOrient = New-ImgCombo @("横", "縦") (Get-CfgText $cfg "ImagePdfOrientation" "横") 160 46 56
    [void](New-ImgLabel "列" 230 50 24)
    $txtImgCols = New-ImgText (Get-CfgText $cfg "ImagePdfCols" "2") 256 46 40
    [void](New-ImgLabel "行" 306 50 24)
    $txtImgRows = New-ImgText (Get-CfgText $cfg "ImagePdfRows" "2") 332 46 40
    [void](New-ImgLabel "JPEG品質" 384 50 64)
    $txtImgQuality = New-ImgText (Get-CfgText $cfg "ImagePdfJpegQuality" "80") 450 46 50

    [void](New-ImgLabel "最大幅px (0=元の解像度)" 12 84 150)
    $txtImgMaxWidth = New-ImgText (Get-CfgText $cfg "ImagePdfMaxWidthPx" "0") 164 80 56
    [void](New-ImgLabel "最大ページ" 230 84 66)
    $txtImgMaxPages = New-ImgText (Get-CfgText $cfg "ImagePdfMaxPages" "50") 298 80 46
    [void](New-ImgLabel "最大MB" 356 84 50)
    $txtImgMaxMb = New-ImgText (Get-CfgText $cfg "ImagePdfMaxSizeMb" "150") 408 80 56

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = "待機中"
    if ($script:ConfigLoadWarning) { $lblStatus.Text = $script:ConfigLoadWarning }
    $lblStatus.Location = New-Object System.Drawing.Point(15, 470)
    $lblStatus.Size = New-Object System.Drawing.Size(530, 36)
    $form.Controls.Add($lblStatus)

    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = "Markdown化・分割保存を実行"
    $btnRun.Location = New-Object System.Drawing.Point(175, 515)
    $btnRun.Size = New-Object System.Drawing.Size(210, 36)
    $btnRun.Add_Click({
        $src = $txtSrc.Text.Trim()
        $out = $txtOut.Text.Trim()
        $prefix = $txtPrefix.Text.Trim()
        if (-not $src -or -not (Test-Path -LiteralPath $src -PathType Container)) {
            [System.Windows.Forms.MessageBox]::Show("有効な対象フォルダを選択してください。", "エラー") | Out-Null
            return
        }
        if (-not $out) {
            [System.Windows.Forms.MessageBox]::Show("保存先フォルダを選択してください。", "エラー") | Out-Null
            return
        }
        if (Test-Path -LiteralPath $out -PathType Leaf) {
            [System.Windows.Forms.MessageBox]::Show("保存先に同じ名前のファイルがあります。フォルダを指定してください:`n$out", "エラー") | Out-Null
            return
        }
        $countText = $txtCount.Text.Trim()
        $parsedCount = 0
        if (-not [int]::TryParse($countText, [ref]$parsedCount) -or $parsedCount -lt 1) {
            [System.Windows.Forms.MessageBox]::Show("出力ファイル数は 1 以上の整数で入力してください。`n入力値: $countText", "エラー") | Out-Null
            return
        }
        $imgCols = 0; $imgRows = 0; $imgQuality = 0; $imgMaxWidth = 0; $imgMaxPages = 0; $imgMaxMb = 0.0
        $imgChecks = @(
            @("列", $txtImgCols.Text.Trim(), 1, 10),
            @("行", $txtImgRows.Text.Trim(), 1, 10),
            @("JPEG品質", $txtImgQuality.Text.Trim(), 1, 100),
            @("最大幅px", $txtImgMaxWidth.Text.Trim(), 0, 20000),
            @("最大ページ", $txtImgMaxPages.Text.Trim(), 0, 100000)
        )
        foreach ($ic in $imgChecks) {
            $iv = 0
            if (-not [int]::TryParse([string]$ic[1], [ref]$iv) -or $iv -lt [int]$ic[2] -or $iv -gt [int]$ic[3]) {
                [System.Windows.Forms.MessageBox]::Show("画像PDFの「$($ic[0])」は $($ic[2]) 〜 $($ic[3]) の整数で入力してください。`n入力値: $($ic[1])", "エラー") | Out-Null
                return
            }
        }
        if (-not [double]::TryParse($txtImgMaxMb.Text.Trim(), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$imgMaxMb) -or $imgMaxMb -lt 0) {
            [System.Windows.Forms.MessageBox]::Show("画像PDFの「最大MB」は 0 以上の数値で入力してください。`n入力値: $($txtImgMaxMb.Text.Trim())", "エラー") | Out-Null
            return
        }
        [void][int]::TryParse($txtImgCols.Text.Trim(), [ref]$imgCols)
        [void][int]::TryParse($txtImgRows.Text.Trim(), [ref]$imgRows)
        [void][int]::TryParse($txtImgQuality.Text.Trim(), [ref]$imgQuality)
        [void][int]::TryParse($txtImgMaxWidth.Text.Trim(), [ref]$imgMaxWidth)
        [void][int]::TryParse($txtImgMaxPages.Text.Trim(), [ref]$imgMaxPages)
        $imgPaper = [string]$cmbImgPaper.SelectedItem
        $imgOrient = [string]$cmbImgOrient.SelectedItem
        try {
            $btnRun.Enabled = $false
            Save-Config -SrcDir $src -OutDir $out -Prefix $prefix -TargetCount $countText -IncludeSubFolderName $chkSub.Checked -UseFastRead $chkFast.Checked -IncludeNotes $chkNotes.Checked -IncludeSmartArt $chkSmart.Checked -IncludeShapes $chkShapes.Checked -IncludeHidden $chkHidden.Checked -IncludePpt $chkPpt.Checked -ExportImagesToPdf $chkImgPdf.Checked -ImagePdfPaper $imgPaper -ImagePdfOrientation $imgOrient -ImagePdfCols $imgCols -ImagePdfRows $imgRows -ImagePdfJpegQuality $imgQuality -ImagePdfMaxWidthPx $imgMaxWidth -ImagePdfMaxPages $imgMaxPages -ImagePdfMaxSizeMb $imgMaxMb
            Invoke-PptxToMd -SrcDir $src -OutDir $out -Prefix $prefix -TargetCount $parsedCount -IncludeSubFolderName $chkSub.Checked -UseFastRead $chkFast.Checked -IncludeNotes $chkNotes.Checked -IncludeSmartArt $chkSmart.Checked -IncludeShapes $chkShapes.Checked -IncludeHidden $chkHidden.Checked -IncludePpt $chkPpt.Checked -ExportImagesToPdf $chkImgPdf.Checked -ImagePdfPaper $imgPaper -ImagePdfOrientation $imgOrient -ImagePdfCols $imgCols -ImagePdfRows $imgRows -ImagePdfJpegQuality $imgQuality -ImagePdfMaxWidthPx $imgMaxWidth -ImagePdfMaxPages $imgMaxPages -ImagePdfMaxSizeMb $imgMaxMb -StatusLabel $lblStatus
        } catch {
            $lblStatus.Text = "エラー発生"
            $errFileLine = if ($script:LastErrorFile) { "`n対象ファイル: $($script:LastErrorFile)" } else { "" }
            $errLogLine = if ($script:LastLogPath) { "`n処理ログ: $($script:LastLogPath)" } else { "" }
            [System.Windows.Forms.MessageBox]::Show("処理中にエラーが発生しました:`n$($_.Exception.Message)$errFileLine$errLogLine", "エラー") | Out-Null
        } finally {
            $btnRun.Enabled = $true
        }
    }.GetNewClosure())
    $form.Controls.Add($btnRun)

    [void]$form.ShowDialog()
}

if (-not $NoGui) {
    Show-PptxToMdForm
}
