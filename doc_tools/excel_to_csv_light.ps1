param(
    [string]$InputDir = "",
    [string]$OutputDir = "",
    [string]$Prefix = "",
    [switch]$IncludeHiddenSheets,
    [switch]$Headless
)

# excel_to_csv_light.ps1
# Excel (.xlsx / .xlsm) から、デザイン・罫線・色・条件付き書式などを除き、
# セルの値・数式・取り消し線の有無だけを軽量CSVへ出力します。
# Excel 本体は使いません（OpenXML を直接読みます）。Windows PowerShell 5.1 で動作します。

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue

try { [System.Windows.Forms.Application]::EnableVisualStyles() } catch { }

$dpiCs = @"
using System;
using System.Runtime.InteropServices;
public static class ExcelCsvLightDpi {
    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();
}
"@
try {
    Add-Type -TypeDefinition $dpiCs -Language CSharp
    [void][ExcelCsvLightDpi]::SetProcessDPIAware()
} catch { }

$folderPickerCs = @"
using System;
using System.Runtime.InteropServices;


public class ModernFolderPickerCsvLight {
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void SHCreateItemFromParsingName(
        string pszPath, IntPtr pbc, [In] ref Guid riid,
        [MarshalAs(UnmanagedType.Interface)] out IShellItem ppv);

    [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")]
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
        void AddPlace(IShellItem psi, int fdap);
        void SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string pszDefaultExtension);
        void Close(int hr);
        void SetClientGuid(ref Guid guid);
        void ClearClientData();
        void SetFilter(IntPtr pFilter);
        void GetResults(out IntPtr ppenum);
        void GetSelectedItems(out IntPtr ppsai);
    }

    [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellItem {
        void BindToHandler(IntPtr pbc, ref Guid bhid, ref Guid riid, out IntPtr ppv);
        void GetParent(out IShellItem ppsi);
        void GetDisplayName(uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
        void GetAttributes(uint sfgaoMask, out uint psfgaoAttribs);
        void Compare(IShellItem psi, uint hint, out int piOrder);
    }

    public static string ShowDialog(string title, string initialDir) {
        IFileOpenDialog dialog = (IFileOpenDialog)new FileOpenDialogRCW();
        try {
            uint options;
            dialog.GetOptions(out options);
            dialog.SetOptions(options | 0x20 | 0x40);
            if (!string.IsNullOrEmpty(title)) dialog.SetTitle(title);
            if (!string.IsNullOrEmpty(initialDir) && System.IO.Directory.Exists(initialDir)) {
                IShellItem item;
                Guid guid = typeof(IShellItem).GUID;
                SHCreateItemFromParsingName(initialDir, IntPtr.Zero, ref guid, out item);
                if (item != null) dialog.SetFolder(item);
            }
            int hr = dialog.Show(IntPtr.Zero);
            if (hr != 0) return null;
            IShellItem result;
            dialog.GetResult(out result);
            string path;
            result.GetDisplayName(0x80058000, out path);
            return path;
        } catch {
            using (System.Windows.Forms.FolderBrowserDialog fb = new System.Windows.Forms.FolderBrowserDialog()) {
                fb.Description = title;
                if (!string.IsNullOrEmpty(initialDir) && System.IO.Directory.Exists(initialDir)) fb.SelectedPath = initialDir;
                if (fb.ShowDialog() == System.Windows.Forms.DialogResult.OK) return fb.SelectedPath;
                return null;
            }
        }
    }
}
"@
try {
    Add-Type -TypeDefinition $folderPickerCs -Language CSharp -ReferencedAssemblies @("System.Windows.Forms")
} catch { }

$engineCs = @"

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

// Excel (.xlsx / .xlsm) を軽量CSVへ変換する（値・数式・取り消し線のみ）
public class ExcelCsvLightCell {
    public int Row;
    public int Col;
    public string Address = "";
    public string Value = "";
    public string Formula = "";
    public string Strike = "";
}

public class ExcelCsvLightSheet {
    public string Name = "";
    public bool Hidden;
    public List<ExcelCsvLightCell> Cells = new List<ExcelCsvLightCell>();
}

public class ExcelCsvLightBook {
    public List<ExcelCsvLightSheet> Sheets = new List<ExcelCsvLightSheet>();
    public int HiddenSkipped;
}

public static class ExcelCsvLightEngine {
    private class SstItem {
        public string Text = "";
        public List<bool?> RunStrikes; // null = 継承, true/false = 明示
        public List<int> RunLengths;
    }
    private class XfInfo {
        public int FontId;
        public bool IsDate;
    }
    private class SharedMaster {
        public string Formula;
        public int Row;
        public int Col;
    }
    private class RawCell {
        public ExcelCsvLightCell Cell;
        public string SharedSi;
        public bool SharedHasText;
    }

    private static readonly Regex RxLiteral = new Regex("\"[^\"]*\"", RegexOptions.Compiled);
    private static readonly Regex RxBracket = new Regex("\\[[^\\]]*\\]", RegexOptions.Compiled);
    private static readonly Regex RxEscape = new Regex("\\\\.", RegexOptions.Compiled);
    private static readonly Regex RxDateChar = new Regex("[yYmMdDhHsS]", RegexOptions.Compiled);
    private static readonly Regex RxNumOnly = new Regex("^[#0?,.%\\s]*$", RegexOptions.Compiled);

    public static ExcelCsvLightBook ReadBook(string path, bool includeHidden) {
        ExcelCsvLightBook book = new ExcelCsvLightBook();
        using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read)) {
            XmlDocument wb = LoadXml(zip, "xl/workbook.xml");
            if (wb == null) throw new InvalidDataException("xl/workbook.xml が見つかりません。");
            bool date1904 = false;
            foreach (XmlElement e in Descendants(wb.DocumentElement, "workbookPr")) {
                string d = e.GetAttribute("date1904");
                if (d == "1" || d == "true") date1904 = true;
            }
            Dictionary<string, string> rels = ReadRels(zip);
            List<SstItem> sst = ReadSharedStrings(zip);
            List<bool> fontStrike;
            List<XfInfo> xfs;
            ReadStyles(zip, out fontStrike, out xfs);

            foreach (XmlElement sh in Descendants(wb.DocumentElement, "sheet")) {
                string name = sh.GetAttribute("name");
                string state = sh.GetAttribute("state");
                bool hidden = (state == "hidden" || state == "veryHidden");
                if (hidden && !includeHidden) { book.HiddenSkipped++; continue; }
                string rid = sh.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                if (string.IsNullOrEmpty(rid)) {
                    foreach (XmlAttribute a in sh.Attributes) {
                        if (a.LocalName == "id") { rid = a.Value; break; }
                    }
                }
                string target;
                if (rid == null || !rels.TryGetValue(rid, out target)) continue;
                ExcelCsvLightSheet sheet = new ExcelCsvLightSheet();
                sheet.Name = name;
                sheet.Hidden = hidden;
                ReadSheet(zip, target, sst, fontStrike, xfs, date1904, sheet);
                book.Sheets.Add(sheet);
            }
        }
        return book;
    }

    private static ZipArchiveEntry FindEntry(ZipArchive zip, string name) {
        string n = name.Replace('\\', '/').TrimStart('/');
        foreach (ZipArchiveEntry e in zip.Entries) {
            if (string.Equals(e.FullName.Replace('\\', '/').TrimStart('/'), n, StringComparison.OrdinalIgnoreCase)) return e;
        }
        return null;
    }

    private static XmlReaderSettings ReaderSettings() {
        XmlReaderSettings s = new XmlReaderSettings();
        s.IgnoreComments = true;
        s.IgnoreProcessingInstructions = true;
        s.DtdProcessing = DtdProcessing.Ignore;
        return s;
    }

    private static XmlDocument LoadXml(ZipArchive zip, string name) {
        ZipArchiveEntry e = FindEntry(zip, name);
        if (e == null) return null;
        XmlDocument doc = new XmlDocument();
        using (Stream st = e.Open())
        using (XmlReader xr = XmlReader.Create(st, ReaderSettings())) {
            doc.Load(xr);
        }
        return doc;
    }

    private static List<XmlElement> Descendants(XmlElement root, string localName) {
        List<XmlElement> list = new List<XmlElement>();
        if (root == null) return list;
        foreach (XmlNode n in root.GetElementsByTagName("*")) {
            XmlElement e = n as XmlElement;
            if (e != null && e.LocalName == localName) list.Add(e);
        }
        return list;
    }

    private static string ResolveTarget(string target) {
        string t = target.Replace('\\', '/');
        if (t.StartsWith("/")) return t.TrimStart('/');
        // workbook.xml.rels の基準は xl/
        string combined = "xl/" + t;
        List<string> parts = new List<string>();
        foreach (string p in combined.Split('/')) {
            if (p == "" || p == ".") continue;
            if (p == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); continue; }
            parts.Add(p);
        }
        return string.Join("/", parts.ToArray());
    }

    private static Dictionary<string, string> ReadRels(ZipArchive zip) {
        Dictionary<string, string> map = new Dictionary<string, string>();
        XmlDocument doc = LoadXml(zip, "xl/_rels/workbook.xml.rels");
        if (doc == null) return map;
        foreach (XmlElement r in Descendants(doc.DocumentElement, "Relationship")) {
            string id = r.GetAttribute("Id");
            string target = r.GetAttribute("Target");
            string mode = r.GetAttribute("TargetMode");
            if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(target)) continue;
            if (mode == "External") continue;
            map[id] = ResolveTarget(target);
        }
        return map;
    }

    private static bool IsOn(XmlReader xr) {
        string v = xr.GetAttribute("val");
        return !(v == "0" || v == "false" || v == "off");
    }

    private static List<SstItem> ReadSharedStrings(ZipArchive zip) {
        List<SstItem> list = new List<SstItem>();
        ZipArchiveEntry e = FindEntry(zip, "xl/sharedStrings.xml");
        if (e == null) return list;
        using (Stream st = e.Open())
        using (XmlReader xr = XmlReader.Create(st, ReaderSettings())) {
            SstItem cur = null;
            bool inRun = false, inRPr = false, inRPh = false, inT = false;
            bool? runStrike = null;
            bool runHasRPr = false;
            StringBuilder text = new StringBuilder();
            StringBuilder runText = new StringBuilder();
            while (xr.Read()) {
                if (xr.NodeType == XmlNodeType.Element) {
                    string ln = xr.LocalName;
                    if (ln == "si") {
                        cur = new SstItem();
                        text.Length = 0;
                        if (xr.IsEmptyElement) { list.Add(cur); cur = null; }
                    } else if (cur != null) {
                        if (ln == "rPh") { if (!xr.IsEmptyElement) inRPh = true; }
                        else if (inRPh) { }
                        else if (ln == "r") {
                            inRun = !xr.IsEmptyElement;
                            runStrike = null;
                            runHasRPr = false;
                            runText.Length = 0;
                        } else if (ln == "rPr") { runHasRPr = true; if (!xr.IsEmptyElement) inRPr = true; }
                        else if (inRPr && ln == "strike") { runStrike = IsOn(xr); }
                        else if (ln == "t") { if (!xr.IsEmptyElement) inT = true; }
                    }
                } else if (xr.NodeType == XmlNodeType.Text || xr.NodeType == XmlNodeType.CDATA || xr.NodeType == XmlNodeType.SignificantWhitespace || xr.NodeType == XmlNodeType.Whitespace) {
                    if (cur != null && inT && !inRPh) {
                        text.Append(xr.Value);
                        if (inRun) runText.Append(xr.Value);
                    }
                } else if (xr.NodeType == XmlNodeType.EndElement) {
                    string ln = xr.LocalName;
                    if (ln == "t") inT = false;
                    else if (ln == "rPh") inRPh = false;
                    else if (ln == "rPr") inRPr = false;
                    else if (ln == "r" && cur != null) {
                        if (cur.RunStrikes == null) { cur.RunStrikes = new List<bool?>(); cur.RunLengths = new List<int>(); }
                        if (runText.Length > 0) { if (runHasRPr && !runStrike.HasValue) runStrike = false; cur.RunStrikes.Add(runStrike); cur.RunLengths.Add(runText.Length); }
                        inRun = false;
                    } else if (ln == "si" && cur != null) {
                        cur.Text = text.ToString();
                        list.Add(cur);
                        cur = null;
                    }
                }
            }
        }
        return list;
    }

    private static bool IsDateFmt(int id, string code) {
        if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58)) return true;
        if (string.IsNullOrEmpty(code) || code == "General" || code == "@") return false;
        string clean = RxLiteral.Replace(code, "");
        clean = RxBracket.Replace(clean, "");
        clean = RxEscape.Replace(clean, "");
        int semi = clean.IndexOf(';');
        if (semi >= 0) clean = clean.Substring(0, semi);
        return RxDateChar.IsMatch(clean) && !RxNumOnly.IsMatch(clean);
    }

    private static void ReadStyles(ZipArchive zip, out List<bool> fontStrike, out List<XfInfo> xfs) {
        fontStrike = new List<bool>();
        xfs = new List<XfInfo>();
        ZipArchiveEntry e = FindEntry(zip, "xl/styles.xml");
        if (e == null) return;
        Dictionary<int, string> custom = new Dictionary<int, string>();
        using (Stream st = e.Open())
        using (XmlReader xr = XmlReader.Create(st, ReaderSettings())) {
            string section = "";
            bool inFont = false;
            bool curFontStrike = false;
            while (xr.Read()) {
                if (xr.NodeType == XmlNodeType.Element) {
                    string ln = xr.LocalName;
                    if (ln == "numFmts" || ln == "fonts" || ln == "cellXfs") { section = ln; continue; }
                    if (ln == "fills" || ln == "borders" || ln == "cellStyleXfs" || ln == "dxfs" || ln == "tableStyles") { section = ""; continue; }
                    if (section == "numFmts" && ln == "numFmt") {
                        int id;
                        if (int.TryParse(xr.GetAttribute("numFmtId"), out id)) custom[id] = xr.GetAttribute("formatCode") ?? "";
                    } else if (section == "fonts" && ln == "font") {
                        curFontStrike = false;
                        if (xr.IsEmptyElement) fontStrike.Add(false);
                        else inFont = true;
                    } else if (section == "fonts" && inFont && ln == "strike") {
                        curFontStrike = IsOn(xr);
                    } else if (section == "cellXfs" && ln == "xf") {
                        XfInfo x = new XfInfo();
                        int fid, nid = 0;
                        if (int.TryParse(xr.GetAttribute("fontId"), out fid)) x.FontId = fid;
                        int.TryParse(xr.GetAttribute("numFmtId"), out nid);
                        string code;
                        if (!custom.TryGetValue(nid, out code)) code = null;
                        x.IsDate = IsDateFmt(nid, code);
                        xfs.Add(x);
                    }
                } else if (xr.NodeType == XmlNodeType.EndElement) {
                    string ln = xr.LocalName;
                    if (ln == "font" && inFont) { fontStrike.Add(curFontStrike); inFont = false; }
                    else if (ln == section) section = "";
                }
            }
        }
    }

    private static string StrikeLabel(bool cellStrike, List<bool?> runStrikes) {
        if (runStrikes == null || runStrikes.Count == 0) return cellStrike ? "あり" : "";
        bool any = false, all = true;
        foreach (bool? rs in runStrikes) {
            bool eff = rs.HasValue ? rs.Value : cellStrike;
            if (eff) any = true; else all = false;
        }
        if (any && all) return "あり";
        if (any) return "一部あり";
        return "";
    }

    private static void ParseRef(string addr, out int col, out int row) {
        col = 0; row = 0;
        if (string.IsNullOrEmpty(addr)) return;
        int i = 0;
        while (i < addr.Length && addr[i] == '$') i++;
        while (i < addr.Length && char.IsLetter(addr[i])) { col = col * 26 + (char.ToUpperInvariant(addr[i]) - 'A' + 1); i++; }
        while (i < addr.Length && addr[i] == '$') i++;
        int r = 0;
        while (i < addr.Length && char.IsDigit(addr[i])) { r = r * 10 + (addr[i] - '0'); i++; }
        row = r;
    }

    public static string ColLetter(int col) {
        string s = "";
        while (col > 0) { int m = (col - 1) % 26; s = (char)('A' + m) + s; col = (col - 1) / 26; }
        return s;
    }

    private static string FormatNumber(string v, XfInfo xf, bool date1904) {
        if (xf != null && xf.IsDate) {
            double d;
            if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) {
                try {
                    if (date1904) d += 1462.0;
                    DateTime dt = DateTime.FromOADate(d);
                    if (dt.TimeOfDay.TotalSeconds == 0) return dt.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
                    if (d < 1.0 && !date1904) return dt.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
                    return dt.ToString("yyyy/MM/dd HH:mm:ss", CultureInfo.InvariantCulture);
                } catch { return v; }
            }
        }
        return v;
    }

    private static void ReadSheet(ZipArchive zip, string entryName, List<SstItem> sst, List<bool> fontStrike, List<XfInfo> xfs, bool date1904, ExcelCsvLightSheet sheet) {
        ZipArchiveEntry e = FindEntry(zip, entryName);
        if (e == null) return;
        List<RawCell> raws = new List<RawCell>();
        Dictionary<string, SharedMaster> masters = new Dictionary<string, SharedMaster>();
        using (Stream st = e.Open())
        using (XmlReader xr = XmlReader.Create(st, ReaderSettings())) {
            bool inSheetData = false;
            bool inCell = false, inF = false, inV = false, inIs = false, inIsT = false, inIsRun = false, inIsRPr = false, inRPh = false;
            string cRef = "", cType = "";
            int sIdx = -1, curRow = 0, lastCol = 0;
            StringBuilder fSb = new StringBuilder(), vSb = new StringBuilder(), isSb = new StringBuilder(), runSb = new StringBuilder();
            string fType = "", fSi = "";
            bool fSeen = false;
            List<bool?> isRuns = null;
            bool? isRunStrike = null;
            bool isRunHasRPr = false;

            while (xr.Read()) {
                XmlNodeType nt = xr.NodeType;
                if (nt == XmlNodeType.Element) {
                    string ln = xr.LocalName;
                    if (!inSheetData) {
                        if (ln == "sheetData") { if (!xr.IsEmptyElement) inSheetData = true; }
                        continue;
                    }
                    if (!inCell) {
                        if (ln == "row") {
                            int r;
                            if (int.TryParse(xr.GetAttribute("r"), out r)) curRow = r; else curRow++;
                            lastCol = 0;
                        } else if (ln == "c") {
                            cRef = xr.GetAttribute("r") ?? "";
                            cType = xr.GetAttribute("t") ?? "";
                            string sAttr = xr.GetAttribute("s");
                            sIdx = -1;
                            if (!string.IsNullOrEmpty(sAttr)) int.TryParse(sAttr, out sIdx);
                            int col;
                            if (!string.IsNullOrEmpty(cRef)) {
                                int rr;
                                ParseRef(cRef, out col, out rr);
                                if (rr > 0) curRow = rr;
                            } else {
                                col = lastCol + 1;
                                cRef = ColLetter(col) + curRow.ToString(CultureInfo.InvariantCulture);
                            }
                            lastCol = col;
                            fSb.Length = 0; vSb.Length = 0; isSb.Length = 0;
                            fType = ""; fSi = ""; fSeen = false;
                            inF = inV = inIs = inIsT = inIsRun = inIsRPr = inRPh = false;
                            isRuns = null; isRunStrike = null;
                            if (!xr.IsEmptyElement) inCell = true;
                        } else if (ln == "sheetData") {
                        }
                        continue;
                    }
                    // セル内部
                    if (ln == "f") {
                        fSeen = true;
                        fType = xr.GetAttribute("t") ?? "";
                        fSi = xr.GetAttribute("si") ?? "";
                        if (!xr.IsEmptyElement) inF = true;
                    } else if (ln == "v") {
                        if (!xr.IsEmptyElement) inV = true;
                    } else if (ln == "is") {
                        if (!xr.IsEmptyElement) inIs = true;
                    } else if (inIs) {
                        if (ln == "rPh") { if (!xr.IsEmptyElement) inRPh = true; }
                        else if (inRPh) { }
                        else if (ln == "r") { inIsRun = !xr.IsEmptyElement; isRunStrike = null; isRunHasRPr = false; runSb.Length = 0; }
                        else if (ln == "rPr") { isRunHasRPr = true; if (!xr.IsEmptyElement) inIsRPr = true; }
                        else if (inIsRPr && ln == "strike") { isRunStrike = IsOn(xr); }
                        else if (ln == "t") { if (!xr.IsEmptyElement) inIsT = true; }
                    }
                } else if (nt == XmlNodeType.Text || nt == XmlNodeType.CDATA || nt == XmlNodeType.SignificantWhitespace || nt == XmlNodeType.Whitespace) {
                    if (inCell) {
                        if (inF) fSb.Append(xr.Value);
                        else if (inV) vSb.Append(xr.Value);
                        else if (inIsT && !inRPh) { isSb.Append(xr.Value); if (inIsRun) runSb.Append(xr.Value); }
                    }
                } else if (nt == XmlNodeType.EndElement) {
                    string ln = xr.LocalName;
                    if (!inSheetData) continue;
                    if (inCell) {
                        if (ln == "f") inF = false;
                        else if (ln == "v") inV = false;
                        else if (ln == "t" && inIsT) inIsT = false;
                        else if (ln == "rPh") inRPh = false;
                        else if (ln == "rPr" && inIs) inIsRPr = false;
                        else if (ln == "r" && inIs) {
                            if (runSb.Length > 0) {
                                if (isRuns == null) isRuns = new List<bool?>();
                                if (isRunHasRPr && !isRunStrike.HasValue) isRunStrike = false;
                                isRuns.Add(isRunStrike);
                            }
                            inIsRun = false;
                        } else if (ln == "is") inIs = false;
                        else if (ln == "c") {
                            inCell = false;
                            int col, row;
                            ParseRef(cRef, out col, out row);
                            if (row <= 0) row = curRow;
                            XfInfo xf = (sIdx >= 0 && sIdx < xfs.Count) ? xfs[sIdx] : null;
                            bool cellStrike = false;
                            if (xf != null && xf.FontId >= 0 && xf.FontId < fontStrike.Count) cellStrike = fontStrike[xf.FontId];

                            string vText = vSb.ToString();
                            string disp = "";
                            List<bool?> runs = null;
                            if (cType == "s") {
                                int idx;
                                if (int.TryParse(vText, out idx) && idx >= 0 && idx < sst.Count) {
                                    disp = sst[idx].Text;
                                    runs = sst[idx].RunStrikes;
                                }
                            } else if (cType == "inlineStr") {
                                disp = isSb.ToString();
                                runs = isRuns;
                            } else if (cType == "b") {
                                disp = (vText == "1" || vText == "true") ? "TRUE" : "FALSE";
                            } else if (cType == "str" || cType == "e") {
                                disp = vText;
                            } else if (cType == "d") {
                                DateTime dt;
                                if (DateTime.TryParse(vText, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)) {
                                    disp = dt.TimeOfDay.TotalSeconds == 0 ? dt.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture) : dt.ToString("yyyy/MM/dd HH:mm:ss", CultureInfo.InvariantCulture);
                                } else disp = vText;
                            } else {
                                disp = FormatNumber(vText, xf, date1904);
                            }

                            string fText = fSb.ToString();
                            bool hasFormula = fSeen;
                            if (string.IsNullOrEmpty(disp.Trim()) && !hasFormula) continue;

                            ExcelCsvLightCell cell = new ExcelCsvLightCell();
                            cell.Row = row;
                            cell.Col = col;
                            cell.Address = ColLetter(col) + row.ToString(CultureInfo.InvariantCulture);
                            cell.Value = disp;
                            cell.Strike = StrikeLabel(cellStrike, runs);
                            RawCell rc = new RawCell();
                            rc.Cell = cell;
                            if (hasFormula) {
                                if (fType == "shared" && !string.IsNullOrEmpty(fSi)) {
                                    rc.SharedSi = fSi;
                                    rc.SharedHasText = fText.Length > 0;
                                    if (fText.Length > 0) {
                                        SharedMaster m = new SharedMaster();
                                        m.Formula = fText; m.Row = row; m.Col = col;
                                        masters[fSi] = m;
                                    }
                                    cell.Formula = fText;
                                } else {
                                    cell.Formula = fText;
                                }
                            }
                            raws.Add(rc);
                        }
                    } else if (ln == "sheetData") {
                        inSheetData = false;
                    }
                }
            }
        }
        foreach (RawCell rc in raws) {
            if (rc.SharedSi != null) {
                SharedMaster m;
                if (masters.TryGetValue(rc.SharedSi, out m)) {
                    string f = rc.SharedHasText ? m.Formula : ShiftFormula(m.Formula, rc.Cell.Row - m.Row, rc.Cell.Col - m.Col);
                    rc.Cell.Formula = f;
                }
            }
            if (rc.Cell.Formula != null && rc.Cell.Formula.Length > 0) {
                rc.Cell.Formula = rc.Cell.Formula.StartsWith("=") ? rc.Cell.Formula : ("=" + rc.Cell.Formula);
            } else if (rc.SharedSi != null || rc.Cell.Formula == "") {
                // 数式セルだが本文が取れない場合も "=" は付けない
            }
            sheet.Cells.Add(rc.Cell);
        }
        sheet.Cells.Sort(delegate(ExcelCsvLightCell a, ExcelCsvLightCell b) {
            int c = a.Row.CompareTo(b.Row);
            if (c != 0) return c;
            return a.Col.CompareTo(b.Col);
        });
    }

    private static bool IsIdentChar(char c) {
        return char.IsLetterOrDigit(c) || c == '_' || c == '.' || c == '\\';
    }

    // 共有数式を相対参照のずれ分だけ移動する
    public static string ShiftFormula(string f, int dRow, int dCol) {
        if (string.IsNullOrEmpty(f) || (dRow == 0 && dCol == 0)) return f;
        StringBuilder sb = new StringBuilder(f.Length + 8);
        int i = 0;
        int n = f.Length;
        while (i < n) {
            char ch = f[i];
            if (ch == '"') {
                int j = i + 1;
                while (j < n) {
                    if (f[j] == '"') {
                        if (j + 1 < n && f[j + 1] == '"') { j += 2; continue; }
                        j++; break;
                    }
                    j++;
                }
                sb.Append(f, i, j - i);
                i = j;
                continue;
            }
            if (ch == '\'') {
                int j = i + 1;
                while (j < n) {
                    if (f[j] == '\'') {
                        if (j + 1 < n && f[j + 1] == '\'') { j += 2; continue; }
                        j++; break;
                    }
                    j++;
                }
                sb.Append(f, i, j - i);
                i = j;
                continue;
            }
            if (ch == '[') {
                int depth = 0;
                int j = i;
                while (j < n) {
                    if (f[j] == '[') depth++;
                    else if (f[j] == ']') { depth--; if (depth == 0) { j++; break; } }
                    j++;
                }
                sb.Append(f, i, j - i);
                i = j;
                continue;
            }
            bool prevOk = (i == 0) || !IsIdentChar(f[i - 1]);
            if (prevOk && (ch == '$' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z'))) {
                int j = i;
                bool colAbs = false;
                if (f[j] == '$') { colAbs = true; j++; }
                int ls = j;
                while (j < n && ((f[j] >= 'A' && f[j] <= 'Z') || (f[j] >= 'a' && f[j] <= 'z'))) j++;
                int letterCount = j - ls;
                bool rowAbs = false;
                if (j < n && f[j] == '$') { rowAbs = true; j++; }
                int ds = j;
                while (j < n && char.IsDigit(f[j])) j++;
                int digitCount = j - ds;
                bool boundaryAfter = (j >= n) || (!IsIdentChar(f[j]) && f[j] != '(' && f[j] != '!' && f[j] != '$');
                if (letterCount >= 1 && letterCount <= 3 && digitCount >= 1 && digitCount <= 7 && boundaryAfter) {
                    string letters = f.Substring(ls, letterCount).ToUpperInvariant();
                    int col = 0;
                    foreach (char lc in letters) col = col * 26 + (lc - 'A' + 1);
                    int row = int.Parse(f.Substring(ds, digitCount), CultureInfo.InvariantCulture);
                    if (col <= 16384 && row >= 1 && row <= 1048576) {
                        int nc = colAbs ? col : col + dCol;
                        int nr = rowAbs ? row : row + dRow;
                        if (nc < 1 || nr < 1 || nc > 16384 || nr > 1048576) {
                            sb.Append("#REF!");
                        } else {
                            if (colAbs) sb.Append('$');
                            sb.Append(ColLetter(nc));
                            if (rowAbs) sb.Append('$');
                            sb.Append(nr.ToString(CultureInfo.InvariantCulture));
                        }
                        i = j;
                        continue;
                    }
                }
            }
            sb.Append(ch);
            i++;
        }
        return sb.ToString();
    }

    public static string CsvField(string s) {
        if (s == null) return "";
        if (s.IndexOf(',') >= 0 || s.IndexOf('"') >= 0 || s.IndexOf('\r') >= 0 || s.IndexOf('\n') >= 0) {
            return "\"" + s.Replace("\"", "\"\"") + "\"";
        }
        return s;
    }

    // 1ブック分のCSV本文（見出し行つき、CRLF）
    public static string BuildCsv(ExcelCsvLightBook book, string fileLabel) {
        StringBuilder sb = new StringBuilder(65536);
        sb.Append("ファイル,シート,シート状態,アドレス,行番号,列番号,表示値,数式,取り消し線\r\n");
        foreach (ExcelCsvLightSheet sh in book.Sheets) {
            foreach (ExcelCsvLightCell c in sh.Cells) {
                sb.Append(CsvField(fileLabel)).Append(',');
                sb.Append(CsvField(sh.Name)).Append(',');
                sb.Append(sh.Hidden ? "非表示" : "").Append(',');
                sb.Append(c.Address).Append(',');
                sb.Append(c.Row.ToString(CultureInfo.InvariantCulture)).Append(',');
                sb.Append(c.Col.ToString(CultureInfo.InvariantCulture)).Append(',');
                sb.Append(CsvField(c.Value)).Append(',');
                sb.Append(CsvField(c.Formula)).Append(',');
                sb.Append(c.Strike).Append("\r\n");
            }
        }
        return sb.ToString();
    }

    public static int CountCells(ExcelCsvLightBook book) {
        int n = 0;
        foreach (ExcelCsvLightSheet sh in book.Sheets) n += sh.Cells.Count;
        return n;
    }
}
"@
Add-Type -TypeDefinition $engineCs -Language CSharp -ReferencedAssemblies @("System.Xml", "System.IO.Compression")

$script:CancelRequested = $false
$script:UiLog = $null
$script:UiProgress = $null
$script:UiStatus = $null
$script:Utf8Bom = New-Object System.Text.UTF8Encoding($true)

function Get-NormalizedFullPath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return "" }
    $full = [System.IO.Path]::GetFullPath($Path.Trim().Trim('"'))
    if ($full.Length -gt 3) { $full = $full.TrimEnd([char]92) }
    return $full
}

function Test-SamePath {
    param([string]$A, [string]$B)
    if ([string]::IsNullOrEmpty($A) -or [string]::IsNullOrEmpty($B)) { return $false }
    return [string]::Equals($A, $B, [System.StringComparison]::OrdinalIgnoreCase)
}

function Test-PathIsInside {
    param([string]$Child, [string]$Parent)
    if ([string]::IsNullOrEmpty($Child) -or [string]::IsNullOrEmpty($Parent)) { return $false }
    if (Test-SamePath -A $Child -B $Parent) { return $true }
    $p = $Parent
    if (-not $p.EndsWith([string][char]92)) { $p = $p + [string][char]92 }
    return $Child.StartsWith($p, [System.StringComparison]::OrdinalIgnoreCase)
}

function Get-RelativePathFromRoot {
    param([string]$Root, [string]$FullPath)
    $rootFull = Get-NormalizedFullPath -Path $Root
    $target = [System.IO.Path]::GetFullPath($FullPath)
    $p = $rootFull
    if (-not $p.EndsWith([string][char]92)) { $p = $p + [string][char]92 }
    if ($target.StartsWith($p, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $target.Substring($p.Length)
    }
    return [System.IO.Path]::GetFileName($target)
}

function Get-SuggestedOutputDir {
    param([string]$InputPath)
    if ([string]::IsNullOrWhiteSpace($InputPath)) { return "" }
    try {
        $full = Get-NormalizedFullPath -Path $InputPath
        $parent = [System.IO.Path]::GetDirectoryName($full)
        $name = [System.IO.Path]::GetFileName($full)
        if ([string]::IsNullOrEmpty($parent) -or [string]::IsNullOrEmpty($name)) { return ($full + "_csv_light") }
        return (Join-Path $parent ($name + "_csv_light"))
    } catch {
        return ""
    }
}

function ConvertTo-SafeFileNamePart {
    param([string]$Name)
    if ([string]::IsNullOrEmpty($Name)) { return "" }
    $res = $Name.Trim()
    $invalid = [System.IO.Path]::GetInvalidFileNameChars()
    foreach ($ch in $invalid) { $res = $res.Replace([string]$ch, '_') }
    return $res
}

function Write-LightLog {
    param([string]$Message)
    if ($null -ne $script:UiLog) {
        $script:UiLog.AppendText($Message + [Environment]::NewLine)
        $script:UiLog.SelectionStart = $script:UiLog.Text.Length
        $script:UiLog.ScrollToCaret()
    }
    if ($Headless) { [Console]::Out.WriteLine($Message) }
}

function Update-LightProgress {
    param([int]$Done, [int]$Total, [string]$Status)
    if ($null -ne $script:UiProgress) {
        $pct = 0
        if ($Total -gt 0) { $pct = [int][Math]::Floor(100.0 * $Done / $Total) }
        if ($pct -gt 100) { $pct = 100 }
        $script:UiProgress.Value = $pct
    }
    if ($null -ne $script:UiStatus) { $script:UiStatus.Text = $Status }
    if ($null -ne $script:UiLog) { [System.Windows.Forms.Application]::DoEvents() }
}

function Test-LightPaths {
    param([string]$InDir, [string]$OutDir)
    $result = [pscustomobject]@{ Ok = $false; Message = ""; InputFull = ""; OutputFull = ""; ExcludeOutputSubtree = $false }
    if ([string]::IsNullOrWhiteSpace($InDir)) { $result.Message = "入力フォルダを指定してください。"; return $result }
    if ([string]::IsNullOrWhiteSpace($OutDir)) { $result.Message = "出力フォルダを指定してください。"; return $result }
    try {
        $inFull = Get-NormalizedFullPath -Path $InDir
        $outFull = Get-NormalizedFullPath -Path $OutDir
    } catch {
        $result.Message = "フォルダのパスを解釈できませんでした: $($_.Exception.Message)"
        return $result
    }
    if (-not (Test-Path -LiteralPath $inFull -PathType Container)) {
        $result.Message = "入力フォルダが見つかりません: $inFull"
        return $result
    }
    if (Test-SamePath -A $inFull -B $outFull) {
        $result.Message = "出力フォルダは入力フォルダとは別のフォルダを指定してください。"
        return $result
    }
    if (Test-Path -LiteralPath $outFull -PathType Leaf) {
        $result.Message = "出力先に同名のファイルがあるため、フォルダとして使えません: $outFull"
        return $result
    }
    $result.Ok = $true
    $result.InputFull = $inFull
    $result.OutputFull = $outFull
    $result.ExcludeOutputSubtree = Test-PathIsInside -Child $outFull -Parent $inFull
    if ($result.ExcludeOutputSubtree) {
        $result.Message = "出力フォルダが入力フォルダの中にあるため、出力フォルダ配下は読み込みません。"
    }
    return $result
}

function Invoke-ExcelCsvLight {
    param(
        [string]$InDir,
        [string]$OutDir,
        [string]$FilePrefix = "",
        [bool]$WithHidden = $false
    )
    $sum = [pscustomobject]@{
        Converted = 0; Errors = 0; XlsSkipped = 0; Cells = 0; HiddenSkipped = 0
        Cancelled = $false; Outputs = (New-Object System.Collections.Generic.List[string])
        Message = ""; ExitCode = 0
    }
    $check = Test-LightPaths -InDir $InDir -OutDir $OutDir
    if (-not $check.Ok) {
        $sum.Message = $check.Message
        $sum.ExitCode = 1
        Write-LightLog $check.Message
        return $sum
    }
    if ($check.ExcludeOutputSubtree) { Write-LightLog $check.Message }
    $inFull = $check.InputFull
    $outFull = $check.OutputFull
    $safePrefix = ConvertTo-SafeFileNamePart -Name $FilePrefix

    $all = @(Get-ChildItem -LiteralPath $inFull -Recurse -File -ErrorAction SilentlyContinue | Where-Object {
        $ext = $_.Extension.ToLowerInvariant()
        ($ext -eq ".xlsx" -or $ext -eq ".xlsm" -or $ext -eq ".xls") -and (-not $_.Name.StartsWith('~$'))
    } | Where-Object {
        if (-not $check.ExcludeOutputSubtree) { return $true }
        $dir = $_.DirectoryName
        return -not (Test-PathIsInside -Child $dir -Parent $outFull)
    } | Sort-Object FullName)

    $xlsFiles = @($all | Where-Object { $_.Extension.ToLowerInvariant() -eq ".xls" })
    foreach ($x in $xlsFiles) {
        $rel = Get-RelativePathFromRoot -Root $inFull -FullPath $x.FullName
        Write-LightLog ("スキップ: {0} は .xls のため対象外です。xls_to_xlsx.ps1 で .xlsx に変換してから実行してください。" -f $rel)
        $sum.XlsSkipped++
    }
    $books = @($all | Where-Object { $_.Extension.ToLowerInvariant() -ne ".xls" })
    if ($books.Count -eq 0) {
        $sum.Message = "対象の .xlsx / .xlsm ファイルが見つかりませんでした。"
        Write-LightLog $sum.Message
        return $sum
    }
    if (-not (Test-Path -LiteralPath $outFull)) { New-Item -ItemType Directory -Path $outFull -Force | Out-Null }

    $total = $books.Count
    $done = 0
    foreach ($b in $books) {
        if ($script:CancelRequested) { $sum.Cancelled = $true; break }
        $rel = Get-RelativePathFromRoot -Root $inFull -FullPath $b.FullName
        Update-LightProgress -Done $done -Total $total -Status ("処理中 ({0}/{1}): {2}" -f ($done + 1), $total, $rel)
        try {
            $book = [ExcelCsvLightEngine]::ReadBook($b.FullName, $WithHidden)
            $csv = [ExcelCsvLightEngine]::BuildCsv($book, $rel)
            $relDir = [System.IO.Path]::GetDirectoryName($rel)
            $destDir = if ([string]::IsNullOrEmpty($relDir)) { $outFull } else { Join-Path $outFull $relDir }
            if (-not (Test-Path -LiteralPath $destDir)) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }
            $base = [System.IO.Path]::GetFileNameWithoutExtension($b.Name)
            $nameParts = New-Object System.Collections.Generic.List[string]
            if (-not [string]::IsNullOrEmpty($safePrefix)) { $nameParts.Add($safePrefix) }
            $nameParts.Add($base)
            $nameParts.Add("light")
            $outName = ($nameParts -join "_") + ".csv"
            # 同じフォルダに同名の .xlsx と .xlsm がある場合は拡張子を付けて区別する
            $sameBase = @($books | Where-Object { $_.DirectoryName -eq $b.DirectoryName -and [System.IO.Path]::GetFileNameWithoutExtension($_.Name) -eq $base })
            if ($sameBase.Count -gt 1) {
                $extTag = $b.Extension.TrimStart('.').ToLowerInvariant()
                $nameParts.Insert($nameParts.Count - 1, $extTag)
                $outName = ($nameParts -join "_") + ".csv"
            }
            $outPath = Join-Path $destDir $outName
            [System.IO.File]::WriteAllText($outPath, $csv, $script:Utf8Bom)
            $cells = [ExcelCsvLightEngine]::CountCells($book)
            $sum.Converted++
            $sum.Cells += $cells
            $sum.HiddenSkipped += $book.HiddenSkipped
            $sum.Outputs.Add($outPath)
            $hiddenNote = ""
            if ($book.HiddenSkipped -gt 0) { $hiddenNote = ("、非表示シート {0} 件を除外" -f $book.HiddenSkipped) }
            Write-LightLog ("完了: {0} -> {1}（シート {2}、セル {3}{4}）" -f $rel, (Get-RelativePathFromRoot -Root $outFull -FullPath $outPath), $book.Sheets.Count, $cells, $hiddenNote)
        } catch {
            $sum.Errors++
            Write-LightLog ("エラー: {0} : {1}" -f $rel, $_.Exception.Message)
        }
        $done++
    }
    Update-LightProgress -Done $done -Total $total -Status "処理終了"
    if ($sum.Cancelled) {
        $sum.Message = "中止しました。"
        $sum.ExitCode = 1
    } elseif ($sum.Errors -gt 0) {
        $sum.Message = "一部のファイルでエラーがありました。"
        $sum.ExitCode = 1
    } else {
        $sum.Message = "完了しました。"
    }
    Write-LightLog ("結果: 変換 {0} / エラー {1} / .xls スキップ {2} / セル {3}" -f $sum.Converted, $sum.Errors, $sum.XlsSkipped, $sum.Cells)
    return $sum
}

function New-LightLabel {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 22)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    $l.Size = New-Object System.Drawing.Size($W, $H)
    $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    return $l
}

function New-LightButton {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 28)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Location = New-Object System.Drawing.Point($X, $Y)
    $b.Size = New-Object System.Drawing.Size($W, $H)
    return $b
}

function New-ExcelCsvLightForm {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Excel 軽量CSV出力（値・数式・取り消し線のみ）"
    $form.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9)
    $form.StartPosition = "CenterScreen"
    $form.FormBorderStyle = "FixedDialog"
    $form.MaximizeBox = $false
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $form.ClientSize = New-Object System.Drawing.Size(740, 600)

    $form.Controls.Add((New-LightLabel -Text "入力フォルダ:" -X 16 -Y 16 -W 110))
    $txtIn = New-Object System.Windows.Forms.TextBox
    $txtIn.Name = "txtIn"
    $txtIn.Location = New-Object System.Drawing.Point(130, 16)
    $txtIn.Size = New-Object System.Drawing.Size(490, 24)
    if (-not [string]::IsNullOrWhiteSpace($InputDir)) { $txtIn.Text = $InputDir }
    $form.Controls.Add($txtIn)
    $btnIn = New-LightButton -Text "参照..." -X 630 -Y 14 -W 94
    $btnIn.Name = "btnIn"
    $form.Controls.Add($btnIn)

    $form.Controls.Add((New-LightLabel -Text "出力フォルダ:" -X 16 -Y 50 -W 110))
    $txtOut = New-Object System.Windows.Forms.TextBox
    $txtOut.Name = "txtOut"
    $txtOut.Location = New-Object System.Drawing.Point(130, 50)
    $txtOut.Size = New-Object System.Drawing.Size(490, 24)
    if (-not [string]::IsNullOrWhiteSpace($OutputDir)) {
        $txtOut.Text = $OutputDir
    } elseif (-not [string]::IsNullOrWhiteSpace($txtIn.Text)) {
        $txtOut.Text = Get-SuggestedOutputDir -InputPath $txtIn.Text
    }
    $form.Controls.Add($txtOut)
    $btnOut = New-LightButton -Text "参照..." -X 630 -Y 48 -W 94
    $btnOut.Name = "btnOut"
    $form.Controls.Add($btnOut)

    $form.Controls.Add((New-LightLabel -Text "頭文字 (任意):" -X 16 -Y 84 -W 110))
    $txtPrefix = New-Object System.Windows.Forms.TextBox
    $txtPrefix.Name = "txtPrefix"
    $txtPrefix.Location = New-Object System.Drawing.Point(130, 84)
    $txtPrefix.Size = New-Object System.Drawing.Size(200, 24)
    if (-not [string]::IsNullOrEmpty($Prefix)) { $txtPrefix.Text = $Prefix }
    $form.Controls.Add($txtPrefix)

    $chkHidden = New-Object System.Windows.Forms.CheckBox
    $chkHidden.Name = "chkHidden"
    $chkHidden.Text = "非表示シートも含める"
    $chkHidden.Location = New-Object System.Drawing.Point(130, 116)
    $chkHidden.Size = New-Object System.Drawing.Size(300, 24)
    $chkHidden.Checked = [bool]$IncludeHiddenSheets
    $form.Controls.Add($chkHidden)

    $lblNote = New-Object System.Windows.Forms.Label
    $lblNote.Name = "lblNote"
    $lblNote.Text = "※ デザイン・罫線・色・条件付き書式・図形/画像は除外し、値・数式・取り消し線の有無のみを軽量出力します（Excel不要・高速）。" + [Environment]::NewLine + "　 出力はブックごとに <頭文字>_<ブック名>_light.csv（入力のフォルダ構成を保って保存）。.xls は xls_to_xlsx.ps1 で変換してください。"
    $lblNote.Location = New-Object System.Drawing.Point(16, 146)
    $lblNote.Size = New-Object System.Drawing.Size(708, 44)
    $form.Controls.Add($lblNote)

    $btnStart = New-LightButton -Text "変換開始" -X 16 -Y 198 -W 120 -H 32
    $btnStart.Name = "btnStart"
    $btnCancel = New-LightButton -Text "中止" -X 146 -Y 198 -W 100 -H 32
    $btnCancel.Name = "btnCancel"
    $btnCancel.Enabled = $false
    $btnOpen = New-LightButton -Text "出力フォルダを開く" -X 256 -Y 198 -W 160 -H 32
    $btnOpen.Name = "btnOpen"
    $form.Controls.Add($btnStart)
    $form.Controls.Add($btnCancel)
    $form.Controls.Add($btnOpen)

    $progress = New-Object System.Windows.Forms.ProgressBar
    $progress.Name = "progress"
    $progress.Location = New-Object System.Drawing.Point(16, 242)
    $progress.Size = New-Object System.Drawing.Size(708, 22)
    $progress.Minimum = 0
    $progress.Maximum = 100
    $form.Controls.Add($progress)

    $lblStatus = New-LightLabel -Text "待機中" -X 16 -Y 270 -W 708 -H 22
    $lblStatus.Name = "lblStatus"
    $form.Controls.Add($lblStatus)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Name = "txtLog"
    $txtLog.Location = New-Object System.Drawing.Point(16, 298)
    $txtLog.Size = New-Object System.Drawing.Size(708, 284)
    $txtLog.Multiline = $true
    $txtLog.ScrollBars = "Vertical"
    $txtLog.ReadOnly = $true
    $txtLog.BackColor = [System.Drawing.Color]::White
    $form.Controls.Add($txtLog)

    $btnIn.Add_Click({
        $selected = [ModernFolderPickerCsvLight]::ShowDialog("入力フォルダを選択してください", $txtIn.Text.Trim())
        if ($selected) {
            $txtIn.Text = $selected
            if ([string]::IsNullOrWhiteSpace($txtOut.Text)) {
                $txtOut.Text = Get-SuggestedOutputDir -InputPath $selected
            }
        }
    }.GetNewClosure())

    $btnOut.Add_Click({
        $initial = $txtOut.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($initial)) { $initial = $txtIn.Text.Trim() }
        $selected = [ModernFolderPickerCsvLight]::ShowDialog("出力フォルダを選択してください", $initial)
        if ($selected) { $txtOut.Text = $selected }
    }.GetNewClosure())

    $txtIn.Add_Leave({
        if (-not [string]::IsNullOrWhiteSpace($txtIn.Text) -and [string]::IsNullOrWhiteSpace($txtOut.Text)) {
            $txtOut.Text = Get-SuggestedOutputDir -InputPath $txtIn.Text
        }
    }.GetNewClosure())

    $btnOpen.Add_Click({
        $p = $txtOut.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($p) -or -not (Test-Path -LiteralPath $p -PathType Container)) {
            [void][System.Windows.Forms.MessageBox]::Show("出力フォルダがまだありません。", "Excel 軽量CSV出力", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            return
        }
        Start-Process -FilePath "explorer.exe" -ArgumentList @($p)
    }.GetNewClosure())

    $btnCancel.Add_Click({
        $script:CancelRequested = $true
        $lblStatus.Text = "中止を受け付けました。現在のファイルの処理が終わると止まります。"
    }.GetNewClosure())

    $btnStart.Add_Click({
        $inPath = $txtIn.Text.Trim()
        $outPath = $txtOut.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($outPath) -and -not [string]::IsNullOrWhiteSpace($inPath)) {
            $outPath = Get-SuggestedOutputDir -InputPath $inPath
            $txtOut.Text = $outPath
        }
        $check = Test-LightPaths -InDir $inPath -OutDir $outPath
        if (-not $check.Ok) {
            [void][System.Windows.Forms.MessageBox]::Show($check.Message, "Excel 軽量CSV出力", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }
        $txtLog.Clear()
        $progress.Value = 0
        $btnStart.Enabled = $false
        $btnCancel.Enabled = $true
        $script:CancelRequested = $false
        $script:UiLog = $txtLog
        $script:UiProgress = $progress
        $script:UiStatus = $lblStatus
        try {
            $sum = Invoke-ExcelCsvLight -InDir $inPath -OutDir $outPath -FilePrefix $txtPrefix.Text.Trim() -WithHidden ([bool]$chkHidden.Checked)
            $lblStatus.Text = ("{0}  変換 {1} / エラー {2} / .xls スキップ {3}" -f $sum.Message, $sum.Converted, $sum.Errors, $sum.XlsSkipped)
            if ($sum.ExitCode -eq 0) { $progress.Value = 100 }
        } catch {
            $lblStatus.Text = "エラー: $($_.Exception.Message)"
            $txtLog.AppendText($lblStatus.Text + [Environment]::NewLine)
        } finally {
            $btnStart.Enabled = $true
            $btnCancel.Enabled = $false
            $script:UiLog = $null
        }
    }.GetNewClosure())

    $form.Add_FormClosing({ $script:CancelRequested = $true })
    return $form
}

if ($Headless) {
    $outArg = $OutputDir
    if ([string]::IsNullOrWhiteSpace($outArg) -and -not [string]::IsNullOrWhiteSpace($InputDir)) {
        $outArg = Get-SuggestedOutputDir -InputPath $InputDir
    }
    $sum = Invoke-ExcelCsvLight -InDir $InputDir -OutDir $outArg -FilePrefix $Prefix -WithHidden ([bool]$IncludeHiddenSheets)
    Write-Output ("終了コード: {0}" -f $sum.ExitCode)
    exit $sum.ExitCode
}

$form = New-ExcelCsvLightForm
[void]$form.ShowDialog()
